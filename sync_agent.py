"""
Factory Access DB -> Odoo Sync Agent
=====================================
Reads new rows from a password-protected MS Access (.accdb) table and
pushes them to an Odoo 15 JSON endpoint.

Designed to run as a standalone .exe (built with PyInstaller) on a
factory PC that has no Python installed. Just copy sync_agent.exe and
config.json into the same folder and run the exe.

Crash safety
------------
This script is wrapped so that NOTHING can fail silently:
  - If imports fail (e.g. a missing bundled DLL), it writes the error
    to "startup_error.log" next to the exe AND keeps the console window
    open until you press Enter.
  - If config.json is missing/broken, same thing.
  - Any other uncaught error during the run also gets written there.
If you ever see an empty-looking window that closes fast, check for a
"startup_error.log" file in the same folder as the exe - it will now
always be created when something goes wrong this early.

How new rows are detected
--------------------------
MS Access has no built-in "row was just inserted" event you can listen
to from outside the application that owns the file. This agent polls
by ID instead: remembers the highest row ID already sent
(sync_state.json), checks for higher IDs every poll_interval_seconds,
sends only the new ones, and only advances the checkpoint after Odoo
confirms success. Crash-safe, network-failure-safe, never duplicates.

Author: Growise Tech
"""

import sys
import os
import traceback


# ---------------------------------------------------------------------------
# Paths - figured out before anything else, frozen-exe-safe
# ---------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CRASH_LOG_PATH = os.path.join(BASE_DIR, "startup_error.log")


def emergency_log(message):
    """Last-resort logging that works even if normal logging was never
    set up yet. Never raises, even if the disk write itself fails."""
    try:
        with open(CRASH_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(message + "\n" + ("-" * 60) + "\n")
    except Exception:
        pass


def fail_loudly(context, exc_text):
    """Save the error to disk and, if a console is attached, print it and
    keep the window open so it can be read. In a background (no-console)
    build there is no stdin/stdout, so those steps are skipped - the error
    still lands in startup_error.log."""
    full_message = "%s\n%s" % (context, exc_text)
    emergency_log(full_message)
    try:
        print(full_message)
    except Exception:
        pass
    try:
        input("\nSomething went wrong - see startup_error.log. Press Enter to close...")
    except Exception:
        pass
    sys.exit(1)


# ---------------------------------------------------------------------------
# Imports that might fail if PyInstaller didn't bundle something right
# ---------------------------------------------------------------------------
try:
    import json
    import logging
    import logging.handlers
    import signal
    import time
    from datetime import datetime, date

    import pyodbc
    import requests
    import ssl
    from requests.adapters import HTTPAdapter
    from urllib3.util.ssl_ import create_urllib3_context
except Exception:
    fail_loudly("STARTUP FAILED while importing required libraries:", traceback.format_exc())


class TLS12Adapter(HTTPAdapter):
    """
    Forces TLS 1.2+ for outgoing HTTPS requests.

    Some older Windows machines default to TLS 1.0/1.1 at the OS level,
    which modern hosts like Odoo.sh reject outright - this shows up as
    a confusing "EOF occurred in violation of protocol" error rather
    than a clear "TLS version not supported" message. This adapter
    sidesteps the OS default entirely.
    """
    def init_poolmanager(self, *args, **kwargs):
        ctx = create_urllib3_context()
        ctx.minimum_version = ssl.TLSVersion.TLSv1_2
        kwargs["ssl_context"] = ctx
        return super().init_poolmanager(*args, **kwargs)


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")


def load_config():
    if not os.path.exists(CONFIG_PATH):
        raise FileNotFoundError(
            "config.json not found next to the executable.\nExpected at: %s\n"
            "Make sure config.json sits in the SAME folder as sync_agent.exe."
            % CONFIG_PATH
        )
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        try:
            return json.load(f)
        except json.JSONDecodeError as e:
            raise ValueError(
                "config.json exists but is not valid JSON (check for a missing "
                "comma or quote). Details: %s" % e
            )


try:
    CONFIG = load_config()
except Exception:
    fail_loudly("STARTUP FAILED while loading config.json:", traceback.format_exc())

STATE_PATH = os.path.join(BASE_DIR, CONFIG.get("state_file", "sync_state.json"))
LOG_PATH = os.path.join(BASE_DIR, CONFIG.get("log_file", "sync_agent.log"))


# ---------------------------------------------------------------------------
# Logging - rotates at 5MB, keeps 5 backups. Also prints to console.
# ---------------------------------------------------------------------------
try:
    logger = logging.getLogger("sync_agent")
    logger.setLevel(logging.INFO)

    file_handler = logging.handlers.RotatingFileHandler(
        LOG_PATH, maxBytes=5 * 1024 * 1024, backupCount=5, encoding="utf-8"
    )
    file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logger.addHandler(file_handler)

    # Only attach a console handler when a real console stream exists.
    # In a background (no-console) build sys.stdout/stderr are None, and a
    # StreamHandler would then fail on every log call.
    if sys.stdout is not None:
        console_handler = logging.StreamHandler()
        console_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(console_handler)
except Exception:
    fail_loudly("STARTUP FAILED while setting up logging (check folder write permissions):",
                traceback.format_exc())


# ---------------------------------------------------------------------------
# Which tables to watch
# ---------------------------------------------------------------------------
def get_primary_table():
    """The main table that drives the sync. New rows here (by ID, plus
    the optional start_date cutoff) are what create Odoo records.

    Falls back to the legacy "table_names"/"table_name" keys so an
    out-of-date config.json next to the exe keeps working.
    """
    name = CONFIG.get("primary_table")
    if not name:
        legacy = CONFIG.get("table_names") or CONFIG.get("table_name")
        if isinstance(legacy, str):
            name = legacy
        elif isinstance(legacy, (list, tuple)) and legacy:
            name = legacy[0]
    if not name:
        raise KeyError(
            'config.json is missing "primary_table". Add it, e.g. '
            '"primary_table": "full_data". Make sure you are editing the '
            "config.json that sits in the SAME folder as sync_agent.exe."
        )
    return str(name).strip()


def get_secondary_tables():
    """Extra tables whose matching row is merged into each primary row.

    Falls back to everything after the first entry of the legacy
    "table_names" list.
    """
    sec = CONFIG.get("secondary_tables")
    if sec is None:
        legacy = CONFIG.get("table_names")
        if isinstance(legacy, (list, tuple)) and len(legacy) > 1:
            sec = list(legacy[1:])
        else:
            sec = []
    if isinstance(sec, str):
        sec = [sec]
    return [str(s).strip() for s in sec if str(s).strip()]


def get_link_column():
    """Column present in BOTH the primary and secondary tables, used to
    match a secondary row to its primary row (e.g. "Order_no")."""
    return str(CONFIG.get("link_column", "") or "").strip()


def get_sync_mode():
    """How rows are sent to Odoo.

    immediate (default, dry station):
        Push each new primary row as soon as its ID passes the checkpoint.
        Re-check endtime_1 on the last pushed row for updates.

    ready_gate (wet station):
        Hold rows in a pending queue until batch_status (or another
        configured column) reaches the required value AND the secondary
        query/table has a matching row. Never pushes half-finished batches.
    """
    mode = str(CONFIG.get("sync_mode", "immediate") or "immediate").strip().lower()
    if mode not in ("immediate", "ready_gate"):
        raise ValueError(
            'config.json "sync_mode" must be "immediate" or "ready_gate", got %r'
            % mode
        )
    return mode


def _normalize_link_key(value):
    """Normalize Order_no (etc.) so 36542, 36542.0 and "36542" match."""
    if value is None:
        return None
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _status_matches(row, column, required_value):
    if not column:
        return True
    actual = str(row.get(column) or "").strip()
    return actual.lower() == str(required_value or "").strip().lower()


# ---------------------------------------------------------------------------
# State (remembers the last synced row so we never resend old data)
# ---------------------------------------------------------------------------
def load_state():
    if os.path.exists(STATE_PATH):
        with open(STATE_PATH, "r", encoding="utf-8") as f:
            state = json.load(f)
        if isinstance(state.get("last_id"), int):
            # Upgrading from a single-table state file: keep the old
            # checkpoint under the primary table so it doesn't get resent.
            primary_table = get_primary_table()
            state["last_id"] = {primary_table: state["last_id"]} if primary_table else {}
        # Track the endtime of each primary table's last synced row so we
        # can detect in-place changes to a still-in-progress last row.
        state.setdefault("last_endtime", {})
        # ready_gate mode: rows seen but not yet pushed, keyed by primary
        # table then row ID string -> ISO first_seen timestamp.
        state.setdefault("pending", {})
        state.setdefault("skipped", {})
        state.setdefault("last_scanned_id", {})
        return state
    return {
        "last_id": {},
        "last_endtime": {},
        "pending": {},
        "skipped": {},
        "last_scanned_id": {},
    }


def save_state(state):
    tmp_path = STATE_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(state, f)
    os.replace(tmp_path, STATE_PATH)


# ---------------------------------------------------------------------------
# Access DB connection
# ---------------------------------------------------------------------------
def get_connection():
    db_path = CONFIG["access_db_path"]
    password = CONFIG.get("access_db_password", "")
    conn_str = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
        f"PWD={password};"
    )
    return pyodbc.connect(conn_str, autocommit=True, readonly=True)


def json_safe(value):
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    return value


def _rows_from_cursor(cursor):
    columns = [col[0] for col in cursor.description]
    return [
        {col: json_safe(val) for col, val in zip(columns, row)}
        for row in cursor.fetchall()
    ]


def fetch_new_primary_rows(cursor, table_name, last_id):
    """New rows from the PRIMARY table: ID greater than the saved
    checkpoint, optionally filtered by the start_date cutoff.
    start_date only applies here, never to secondary tables."""
    id_column = CONFIG.get("id_column", "ID")
    # Optional cutoff: only sync rows on/after this date. Leave the
    # config value empty ("") to sync everything regardless of date.
    start_date = CONFIG.get("start_date", "").strip()
    date_column = CONFIG.get("date_column", "").strip()

    where_clauses = [f"[{id_column}] > ?"]
    params = [last_id]

    if start_date and date_column:
        # Access uses #...# as date literals, but passing the value
        # as a bound parameter is safer and handles formatting for us.
        where_clauses.append(f"[{date_column}] >= ?")
        params.append(start_date)

    where_sql = " AND ".join(where_clauses)
    query = (
        f"SELECT * FROM [{table_name}] "
        f"WHERE {where_sql} ORDER BY [{id_column}] ASC"
    )
    cursor.execute(query, *params)
    return _rows_from_cursor(cursor)


def fetch_row_by_id(cursor, table_name, id_column, row_id):
    """Re-read a single primary row by its ID, regardless of the
    start_date cutoff. Used to re-check the last synced row for a changed
    endtime. Returns the row dict or None if it no longer exists."""
    query = f"SELECT TOP 1 * FROM [{table_name}] WHERE [{id_column}] = ?"
    cursor.execute(query, row_id)
    rows = _rows_from_cursor(cursor)
    return rows[0] if rows else None


# Per-cycle cache for secondary objects that must be read by a full scan
# instead of a parameterized lookup - e.g. Access saved queries (which
# behave like views) that reject a "TOP 1 ... WHERE ... = ?" form. Maps
# object name -> { link_value: row }. Cleared at the start of each cycle.
_SECONDARY_SCAN_CACHE = {}
# Secondary objects that failed to read this cycle (e.g. Access "too many
# fields" on SELECT *). Logged once, then skipped for remaining rows.
_SECONDARY_UNAVAILABLE = set()


def get_secondary_columns(table_name):
    """Optional explicit column list for a secondary table/query.

    Access saved queries with very wide output can exceed the ODBC driver's
    column limit on SELECT *. Listing only the columns you need avoids
    the "Too many fields defined" error, e.g. in config.json:

        "secondary_columns": {
            "agg": ["Order_no", "finish_qty", "setqty_1"]
        }
    """
    raw = CONFIG.get("secondary_columns")
    if not isinstance(raw, dict):
        return None
    cols = raw.get(table_name)
    if not cols:
        return None
    if isinstance(cols, str):
        cols = [cols]
    return [str(c).strip() for c in cols if str(c).strip()] or None


def _secondary_select_list(table_name, link_column):
    """Build the SELECT column list for a secondary object."""
    cols = get_secondary_columns(table_name)
    if not cols:
        return "*"
    seen = set()
    ordered = []
    if link_column:
        ordered.append(link_column)
        seen.add(link_column)
    for col in cols:
        if col not in seen:
            ordered.append(col)
            seen.add(col)
    return ", ".join(f"[{col}]" for col in ordered)


def _build_secondary_index(cursor, table_name, link_column):
    """Read an entire secondary table/query once and index it by the link
    column (first row wins, matching the TOP 1 semantics). Used as a
    fallback for Access saved queries that don't support parameterized
    direct lookups."""
    select_list = _secondary_select_list(table_name, link_column)
    cursor.execute(f"SELECT {select_list} FROM [{table_name}]")
    index = {}
    for row in _rows_from_cursor(cursor):
        key = _normalize_link_key(row.get(link_column))
        if key is not None and key not in index:
            index[key] = row
    return index


def _mark_secondary_unavailable(table_name, reason, exc=None):
    """Remember that this secondary object cannot be read this cycle."""
    if table_name in _SECONDARY_UNAVAILABLE:
        return
    _SECONDARY_UNAVAILABLE.add(table_name)
    _SECONDARY_SCAN_CACHE[table_name] = {}
    if exc is not None:
        logger.error(
            "Secondary '%s' unavailable for this cycle (%s). "
            "Rows will sync without it. If this is an Access query with "
            "many columns, add a 'secondary_columns' list in config.json "
            "with only the fields you need.",
            table_name, reason, exc_info=exc,
        )
    else:
        logger.error(
            "Secondary '%s' unavailable for this cycle (%s). "
            "Rows will sync without it.",
            table_name, reason,
        )


def fetch_secondary_row(cursor, table_name, link_column, link_value):
    """Return the single secondary row whose link column matches the
    primary row's value, or None if there is no match. The start_date
    cutoff is intentionally NOT applied - secondary rows are joined
    purely by the link column.

    The secondary object may be a real table OR an Access saved query
    (which the driver exposes like a view). A direct parameterized lookup
    is tried first (fast, and identical to the original behaviour for real
    tables); if that object rejects it - as some saved queries do - we
    fall back to scanning the object once per cycle and matching the link
    value in memory."""
    if table_name in _SECONDARY_UNAVAILABLE:
        return None

    # Already switched to scan mode for this object this cycle.
    if table_name in _SECONDARY_SCAN_CACHE:
        return _SECONDARY_SCAN_CACHE[table_name].get(
            _normalize_link_key(link_value),
        )

    select_list = _secondary_select_list(table_name, link_column)
    query = (
        f"SELECT TOP 1 {select_list} FROM [{table_name}] "
        f"WHERE [{link_column}] = ?"
    )
    try:
        cursor.execute(query, link_value)
        rows = _rows_from_cursor(cursor)
        if rows:
            return rows[0]
    except Exception:
        logger.warning(
            "Direct lookup on secondary '%s' failed - falling back to a "
            "full scan indexed by '%s' for this cycle.",
            table_name, link_column,
        )
    else:
        logger.debug(
            "Direct lookup on secondary '%s' returned no row for %s=%r - "
            "trying full scan for this cycle.",
            table_name, link_column, link_value,
        )

    if table_name in _SECONDARY_SCAN_CACHE:
        return _SECONDARY_SCAN_CACHE[table_name].get(
            _normalize_link_key(link_value),
        )
    try:
        index = _build_secondary_index(cursor, table_name, link_column)
        _SECONDARY_SCAN_CACHE[table_name] = index
        return index.get(_normalize_link_key(link_value))
    except Exception as scan_err:
        _mark_secondary_unavailable(table_name, str(scan_err), scan_err)
        return None


def merge_secondary_into_primary(primary_row, secondary_rows):
    """Flat-merge secondary row columns into the primary row. The primary
    always wins on any column-name collision (e.g. the ID or link
    column), so its identity fields stay authoritative."""
    merged = dict(primary_row)
    for sec_row in secondary_rows:
        if not sec_row:
            continue
        for key, value in sec_row.items():
            if key not in merged:
                merged[key] = value
    return merged


# ---------------------------------------------------------------------------
# Push to Odoo
# ---------------------------------------------------------------------------
def push_batch_to_odoo(payload):
    """Send a single batch to Odoo and return the parsed response.
    `payload` is keyed by the primary table name, with each primary
    record already enriched with its matched secondary columns:
        {"full_data": {"id_column": "ID", "records": [ {merged row}, ...]}}
    """
    url = CONFIG["odoo_url"]
    api_key = CONFIG.get("odoo_api_key", "")
    headers = {
        # NOT "application/json" - Odoo routes on this header and would
        # try to treat it as internal JSON-RPC. The controller parses
        # the raw body manually, so text/plain is correct here.
        "Content-Type": "text/plain",
        "X-API-KEY": api_key,
    }

    session = requests.Session()
    session.mount("https://", TLS12Adapter())
    response = session.post(url, headers=headers, data=json.dumps(payload), timeout=60)
    response.raise_for_status()
    return response.json()


# ---------------------------------------------------------------------------
# Main loop
# ---------------------------------------------------------------------------
RUNNING = True


def handle_stop(signum, frame):
    global RUNNING
    logger.info("Stop signal received - shutting down after current cycle.")
    RUNNING = False


signal.signal(signal.SIGINT, handle_stop)
signal.signal(signal.SIGTERM, handle_stop)


def chunked(items, size):
    for i in range(0, len(items), size):
        yield items[i:i + size]


def try_enrich_row(cursor, primary_row, secondary_tables, link_column,
                   log_secondary_miss=True):
    """Merge secondary rows into a primary row.

    Returns (merged_row, all_secondary_matched) where all_secondary_matched
    is True only when every configured secondary table returned a row."""
    secondary_rows = []
    link_value = primary_row.get(link_column) if link_column else None
    all_matched = True

    if link_column and secondary_tables and link_value not in (None, ""):
        for sec_table in secondary_tables:
            sec_row = fetch_secondary_row(
                cursor, sec_table, link_column, link_value,
            )
            if sec_row is None:
                all_matched = False
                if (
                    log_secondary_miss
                    and sec_table not in _SECONDARY_UNAVAILABLE
                ):
                    logger.warning(
                        "No row in secondary '%s' for %s=%r.",
                        sec_table, link_column, link_value,
                    )
            secondary_rows.append(sec_row)
    elif secondary_tables:
        all_matched = False

    merged = merge_secondary_into_primary(primary_row, secondary_rows)
    return merged, all_matched


def enrich_primary_rows(cursor, primary_rows, secondary_tables, link_column):
    """For each primary row, look up the matching row in every secondary
    table (by link_column) and flat-merge it in. Returns a new list of
    enriched rows."""
    enriched = []
    for row in primary_rows:
        merged, _matched = try_enrich_row(
            cursor, row, secondary_tables, link_column,
            log_secondary_miss=True,
        )
        enriched.append(merged)
    return enriched


def _push_records(primary_table, id_column, records):
    """Push a list of enriched records to Odoo under the primary table
    key. Returns True only on a confirmed-OK response (already logged on
    failure)."""
    payload = {primary_table: {"id_column": id_column, "records": records}}
    try:
        result = push_batch_to_odoo(payload)
    except Exception:
        logger.exception("Failed to push %d record(s) to Odoo.", len(records))
        return False
    if result.get("status") != "ok":
        logger.error(
            "Odoo response did not confirm success (response: %s).", result,
        )
        return False
    return True


def _revalidate_last_row(cursor, primary_table, id_column, endtime_column,
                         secondary_tables, link_column, last_id,
                         stored_endtime, last_ids, last_endtimes):
    """Re-read the previously-synced last row and, if its endtime changed,
    push it to Odoo as an update. Runs before processing new rows so a
    still-in-progress last row gets finalised even when a newer row
    appears in the same cycle. Returns True to continue the cycle, False
    to abort (so a failed update is retried next cycle before the
    checkpoint moves on)."""
    if not last_id:
        return True

    last_row = fetch_row_by_id(cursor, primary_table, id_column, last_id)
    if last_row is None:
        logger.warning(
            "Last synced row ID %s no longer exists in '%s' - skipping "
            "revalidation.", last_id, primary_table,
        )
        return True

    if endtime_column and endtime_column not in last_row:
        logger.warning(
            "endtime column '%s' not found in table '%s' - cannot detect "
            "changes to the last row.", endtime_column, primary_table,
        )
        return True

    current_endtime = last_row.get(endtime_column) if endtime_column else None
    # Full datetime (isoformat) comparison, so a same-date/different-time
    # change is still detected.
    if current_endtime == stored_endtime:
        return True

    logger.info(
        "Last row ID %s endtime changed (%r -> %r) - updating in Odoo.",
        last_id, stored_endtime, current_endtime,
    )
    enriched = enrich_primary_rows(
        cursor, [last_row], secondary_tables, link_column,
    )
    if not _push_records(primary_table, id_column, enriched):
        logger.error(
            "Update of last row ID %s failed - will retry next cycle.",
            last_id,
        )
        return False

    last_endtimes[primary_table] = current_endtime
    save_state({"last_id": last_ids, "last_endtime": last_endtimes})
    logger.info("Last row ID %s updated in Odoo.", last_id)
    return True


def run_cycle_ready_gate():
    """Wet-station cycle: only push when batch_status (etc.) is Finished
    AND the secondary query has a matching row. Rows stay pending until
    ready; abandoned rows can be skipped after skip_pending_after_days."""
    _SECONDARY_SCAN_CACHE.clear()
    _SECONDARY_UNAVAILABLE.clear()

    state = load_state()
    last_ids = state.setdefault("last_id", {})
    last_scanned_map = state.setdefault("last_scanned_id", {})
    pending_map = state.setdefault("pending", {})
    skipped_map = state.setdefault("skipped", {})

    id_column = CONFIG.get("id_column", "ID")
    primary_table = get_primary_table()
    secondary_tables = get_secondary_tables()
    link_column = get_link_column()

    status_column = str(
        CONFIG.get("require_status_column", "batch_status") or ""
    ).strip()
    status_value = str(
        CONFIG.get("require_status_value", "Finished") or "Finished"
    ).strip()
    require_secondary = bool(CONFIG.get("require_secondary_match", True))
    skip_after_days = int(CONFIG.get("skip_pending_after_days", 0) or 0)

    if secondary_tables and not link_column:
        logger.error(
            "secondary_tables %s are configured but 'link_column' is empty "
            "in config.json - cannot match secondary rows. Skipping cycle.",
            secondary_tables,
        )
        return

    if not status_column:
        logger.error(
            'ready_gate mode requires "require_status_column" in config.json.'
        )
        return

    last_scanned = last_scanned_map.get(primary_table, 0)
    pending = dict(pending_map.get(primary_table, {}))
    skipped = {str(x) for x in skipped_map.get(primary_table, [])}
    now = datetime.now()

    conn = get_connection()
    try:
        cursor = conn.cursor()

        new_rows = fetch_new_primary_rows(cursor, primary_table, last_scanned)
        if new_rows:
            last_scanned = max(r[id_column] for r in new_rows)

        rows_by_id = {}
        for row in new_rows:
            rid_str = str(row[id_column])
            if rid_str in skipped:
                continue
            rows_by_id[row[id_column]] = row
            pending.setdefault(rid_str, now.isoformat())

        for rid_str in list(pending.keys()):
            if rid_str in skipped:
                continue
            rid = int(rid_str)
            if rid in rows_by_id:
                continue
            row = fetch_row_by_id(cursor, primary_table, id_column, rid)
            if row is None:
                pending.pop(rid_str, None)
                logger.warning(
                    "Pending row ID %s no longer exists in '%s' - removed.",
                    rid, primary_table,
                )
                continue
            rows_by_id[rid] = row

        ready_records = []
        ready_ids = []

        for rid in sorted(rows_by_id.keys()):
            row = rows_by_id[rid]
            rid_str = str(rid)

            if rid_str in skipped:
                continue

            if not _status_matches(row, status_column, status_value):
                if skip_after_days > 0 and rid_str in pending:
                    try:
                        first_seen = datetime.fromisoformat(pending[rid_str])
                    except (ValueError, TypeError):
                        first_seen = now
                    age_days = (now - first_seen).days
                    if age_days >= skip_after_days:
                        skipped.add(rid_str)
                        pending.pop(rid_str, None)
                        logger.info(
                            "Skipping ID %s (%s=%r) - never reached '%s' "
                            "after %d day(s).",
                            rid, status_column, row.get(status_column),
                            status_value, age_days,
                        )
                continue

            merged, all_matched = try_enrich_row(
                cursor, row, secondary_tables, link_column,
                log_secondary_miss=False,
            )
            if require_secondary and not all_matched:
                logger.debug(
                    "ID %s is '%s' but secondary data not ready yet - pending.",
                    rid, status_value,
                )
                continue

            ready_records.append(merged)
            ready_ids.append(rid_str)
            logger.info(
                "ID %s ready (%s='%s', secondary matched) - queued for Odoo.",
                rid, status_column, status_value,
            )

    finally:
        conn.close()

    # Persist scan progress and pending/skipped even if nothing to push.
    last_scanned_map[primary_table] = last_scanned
    pending_map[primary_table] = pending
    skipped_map[primary_table] = sorted(skipped, key=int)
    save_state({
        "last_id": last_ids,
        "last_scanned_id": last_scanned_map,
        "pending": pending_map,
        "skipped": skipped_map,
        "last_endtime": state.get("last_endtime", {}),
    })

    if not ready_records:
        pending_count = len(pending_map.get(primary_table, {}))
        logger.info(
            "ready_gate: no rows ready to push (%d pending, %d skipped). "
            "Scanned through ID %s.",
            pending_count, len(skipped_map.get(primary_table, [])),
            last_scanned,
        )
        return

    batch_size = CONFIG.get("batch_size", 250)
    logger.info(
        "ready_gate: pushing %d ready row(s) from '%s' in batches of %d...",
        len(ready_records), primary_table, batch_size,
    )

    sent_count = 0
    for batch in chunked(ready_records, batch_size):
        if not _push_records(primary_table, id_column, batch):
            logger.error(
                "Stopping after %d ready row(s) sent - will retry next cycle.",
                sent_count,
            )
            return

        for rec in batch:
            rid_str = str(rec[id_column])
            pending.pop(rid_str, None)
            last_ids[primary_table] = max(
                last_ids.get(primary_table, 0), rec[id_column],
            )

        pending_map[primary_table] = pending
        save_state({
            "last_id": last_ids,
            "last_scanned_id": last_scanned_map,
            "pending": pending_map,
            "skipped": skipped_map,
            "last_endtime": state.get("last_endtime", {}),
        })

        sent_count += len(batch)
        logger.info(
            "ready_gate batch OK - %d/%d row(s) sent. Checkpoint at ID %s.",
            sent_count, len(ready_records), last_ids.get(primary_table),
        )

    logger.info(
        "ready_gate cycle complete - %d row(s) pushed, %d still pending.",
        sent_count, len(pending_map.get(primary_table, {})),
    )


def run_cycle():
    if get_sync_mode() == "ready_gate":
        return run_cycle_ready_gate()

    # --- immediate mode (dry station) ---
    # Fresh scan cache each cycle so secondary-query data is re-read.
    _SECONDARY_SCAN_CACHE.clear()
    _SECONDARY_UNAVAILABLE.clear()

    state = load_state()
    last_ids = state.setdefault("last_id", {})
    last_endtimes = state.setdefault("last_endtime", {})
    id_column = CONFIG.get("id_column", "ID")
    endtime_column = str(CONFIG.get("endtime_column", "endtime_1") or "").strip()
    primary_table = get_primary_table()
    secondary_tables = get_secondary_tables()
    link_column = get_link_column()

    if secondary_tables and not link_column:
        logger.error(
            "secondary_tables %s are configured but 'link_column' is empty "
            "in config.json - cannot match secondary rows. Skipping cycle.",
            secondary_tables,
        )
        return

    last_id = last_ids.get(primary_table, 0)
    stored_endtime = last_endtimes.get(primary_table)

    conn = get_connection()
    try:
        cursor = conn.cursor()

        # Step 1: re-validate the previously-synced last row (endtime).
        if not _revalidate_last_row(
            cursor, primary_table, id_column, endtime_column,
            secondary_tables, link_column, last_id, stored_endtime,
            last_ids, last_endtimes,
        ):
            return

        # Step 2: fetch genuinely new rows (ID beyond the checkpoint).
        primary_rows = fetch_new_primary_rows(cursor, primary_table, last_id)
        if not primary_rows:
            logger.info("No new rows in '%s' since ID %s.", primary_table, last_id)
            return
        records = enrich_primary_rows(
            cursor, primary_rows, secondary_tables, link_column,
        )
    finally:
        conn.close()

    total_rows = len(records)
    batch_size = CONFIG.get("batch_size", 250)
    logger.info(
        "Found %d new row(s) in '%s' (enriched from %s). Sending to Odoo in "
        "batches of %d...",
        total_rows, primary_table, secondary_tables or "no secondary tables",
        batch_size,
    )

    sent_count = 0
    for batch in chunked(records, batch_size):
        if not _push_records(primary_table, id_column, batch):
            logger.error(
                "Stopping after %d row(s) sent this cycle - will retry the "
                "remaining rows next cycle.", sent_count,
            )
            return

        # Rows are ordered by ID ascending, so the last row in the batch
        # carries the highest ID and the endtime to watch next.
        batch_last_row = batch[-1]
        last_ids[primary_table] = batch_last_row[id_column]
        last_endtimes[primary_table] = (
            batch_last_row.get(endtime_column) if endtime_column else None
        )
        save_state({"last_id": last_ids, "last_endtime": last_endtimes})

        sent_count += len(batch)
        logger.info(
            "Batch OK - %d/%d rows sent so far this cycle. Checkpoint '%s' now "
            "at ID %s (endtime %r).",
            sent_count, total_rows, primary_table,
            last_ids[primary_table], last_endtimes[primary_table],
        )

    logger.info("Cycle complete - all %d row(s) processed.", total_rows)


def main():
    interval = CONFIG.get("poll_interval_seconds", 60)
    logger.info("Sync agent started. Polling every %s seconds.", interval)
    logger.info(
        "Mode '%s' | primary '%s', secondary %s, linked by '%s' in %s",
        get_sync_mode(), get_primary_table(),
        get_secondary_tables() or "(none)",
        get_link_column() or "(none)", CONFIG.get("access_db_path"),
    )
    while RUNNING:
        try:
            run_cycle()
        except Exception:
            logger.exception("Unexpected error in sync cycle.")
        time.sleep(interval)
    logger.info("Sync agent stopped.")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        fail_loudly("UNCAUGHT ERROR WHILE RUNNING:", traceback.format_exc())
