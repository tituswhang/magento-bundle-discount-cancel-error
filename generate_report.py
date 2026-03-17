"""
generate_report.py
Appends Magento 'Skipping Item CANCEL/REFUND due to bundle discount' errors
from MySQL to the output Excel file.

Usage:
    python generate_report.py              # interactive
    python generate_report.py --scheduled  # non-interactive (Task Scheduler)

Reads DB connection settings from config.ini and the password from Windows
Credential Manager (keyring). Opens the output file via Excel COM, appends
new rows to all three sheets, and saves in place.
"""

import configparser
import datetime
import decimal
import re
import sys
from pathlib import Path

import socket
import threading

import keyring
import paramiko
import pymysql
import pywintypes
import time
import win32com.client

SCHEDULED = "--scheduled" in sys.argv

BASE_DIR    = Path(__file__).parent
CONFIG_FILE = BASE_DIR / "config.ini"
SQL_DIR     = BASE_DIR / "00_SQL Scripts" / "00_SQL Queries" / "00_Magento"

ADMIN_SQL    = SQL_DIR / "Admin.sql"
CUSTOMER_SQL = SQL_DIR / "Customer.sql"

ADMIN_SHEET    = "Admin Cancel"
CUSTOMER_SHEET = "Customer Cancel"

SUMMARY_FILE = BASE_DIR.parent / "run_summary.txt"
LOG_DIR      = BASE_DIR / "logs"

XL_UP = -4162  # xlUp constant

# Matches GROUP_CONCAT ids output: two or more comma-separated integers
_IDS_PATTERN = re.compile(r'^\d+(,\d+)+$')


# ---------------------------------------------------------------------------
# SSH tunnel
# ---------------------------------------------------------------------------

class _SSHTunnel:
    """Minimal SSH port-forward tunnel using paramiko directly."""

    def __init__(self, ssh_host, ssh_port, ssh_username, ssh_pkey_path, remote_host, remote_port):
        self._remote = (remote_host, remote_port)
        self._client = paramiko.SSHClient()
        self._client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        self._client.connect(
            ssh_host, port=ssh_port, username=ssh_username,
            pkey=self._load_key(ssh_pkey_path),
        )
        self._srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self._srv.bind(("127.0.0.1", 0))
        self.local_bind_port = self._srv.getsockname()[1]
        self._srv.listen(1)
        threading.Thread(target=self._serve, daemon=True).start()

    @staticmethod
    def _load_key(path):
        for cls in (paramiko.RSAKey, paramiko.Ed25519Key, paramiko.ECDSAKey):
            try:
                return cls.from_private_key_file(path)
            except (paramiko.SSHException, ValueError):
                continue
        raise ValueError(f"Could not load private key: {path}")

    def _serve(self):
        try:
            conn, _ = self._srv.accept()
            chan = self._client.get_transport().open_channel(
                "direct-tcpip", self._remote, ("127.0.0.1", self.local_bind_port)
            )
            def fwd(src, dst):
                try:
                    while chunk := src.recv(4096):
                        dst.sendall(chunk)
                except Exception:
                    pass
            threading.Thread(target=fwd, args=(conn, chan), daemon=True).start()
            threading.Thread(target=fwd, args=(chan, conn), daemon=True).start()
        except Exception:
            pass

    def stop(self):
        self._srv.close()
        self._client.close()


# ---------------------------------------------------------------------------
# Bootstrap
# ---------------------------------------------------------------------------

def ensure_config():
    if not CONFIG_FILE.exists():
        print("ERROR: config.ini not found.")
        print("       Run store_credentials.py first to set up connection details.")
        sys.exit(1)


# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

def read_config():
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(CONFIG_FILE)
    return cfg


def db_connect(cfg, host=None, port=None):
    section = "magento_db"
    user = cfg[section]["user"]
    password = keyring.get_password(section, user)
    if password is None:
        print(f"ERROR: No password in Credential Manager for [{section}] / {user}.")
        print("       Run store_credentials.py first.")
        sys.exit(1)
    return pymysql.connect(
        host=host or cfg[section]["host"],
        port=port or int(cfg[section].get("port", "3306")),
        database=cfg[section]["database"],
        user=user,
        password=password,
        cursorclass=pymysql.cursors.Cursor,
    )


def run_sql(conn, sql_path):
    """Execute a SQL file and return all rows."""
    sql = sql_path.read_text(encoding="utf-8")
    with conn.cursor() as cur:
        cur.execute(sql)
        rows = cur.fetchall()
    return rows


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

def last_data_row(ws, id_col):
    """Return the last row that has a value in id_col (1-indexed Excel column)."""
    return ws.Cells(ws.Rows.Count, id_col).End(XL_UP).Row


def _write_cell(cell, val):
    """Write a value with the appropriate NumberFormat to avoid type-coercion issues."""
    if isinstance(val, str) and _IDS_PATTERN.match(val):
        # GROUP_CONCAT ids: force text so Excel doesn't strip commas
        cell.NumberFormat = "@"
        cell.Value = val
    elif isinstance(val, datetime.datetime):
        # Let Excel auto-apply its date format
        cell.Value = val
    elif isinstance(val, decimal.Decimal):
        # Convert to float: win32com maps Decimal → VT_CY (currency variant)
        # which would override NumberFormat; float maps to VT_R8 instead
        cell.NumberFormat = "General"
        cell.Value = float(val)
    else:
        # int, float, str, None — clear any inherited column format
        cell.NumberFormat = "General"
        cell.Value = val


def _str_item_id(val):
    """Normalize an item_id to string, stripping float suffix if needed."""
    s = str(val)
    return s[:-2] if s.endswith(".0") else s


def existing_item_ids(ws, item_id_col):
    """Return the set of item_ids already in the sheet (as strings)."""
    last = last_data_row(ws, item_id_col)
    if last < 2:
        return set()
    id_range = ws.Range(ws.Cells(2, item_id_col), ws.Cells(last, item_id_col)).Value
    if id_range is None:
        return set()
    if not isinstance(id_range, tuple):
        id_range = ((id_range,),)
    result = set()
    for v in id_range:
        val = v[0] if isinstance(v, tuple) else v
        if val is not None:
            result.add(_str_item_id(val))
    return result


def append_rows(ws, rows, col_offset):
    """Append SQL result rows after the last data row.

    col_offset: number of manual columns before SQL data starts (3 for both sheets).
    Uses the first SQL column (increment_id, col D) to find the last occupied row.
    """
    first_sql_col = col_offset + 1  # col C
    start = last_data_row(ws, first_sql_col) + 1
    for i, row in enumerate(rows):
        r = start + i
        for j, val in enumerate(row):
            _write_cell(ws.Cells(r, col_offset + 1 + j), val)


# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

class _Tee:
    """Mirror writes to both the original stream and a log file."""
    def __init__(self, stream, log_file):
        self._stream = stream
        self._log = log_file
    def write(self, data):
        self._stream.write(data)
        self._log.write(data)
    def flush(self):
        self._stream.flush()
        self._log.flush()
    def fileno(self):
        return self._stream.fileno()
    def isatty(self):
        return self._stream.isatty()


# ---------------------------------------------------------------------------
# Summary logging
# ---------------------------------------------------------------------------

def _write_summary(project_name, entries):
    """Append a run summary to the shared daily summary file.

    Each entry is (sheet, count) or (sheet, count, detail_str).
    """
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [f"\n=== {now} | {project_name} ===\n"]
    for entry in entries:
        sheet, count = entry[0], entry[1]
        detail = entry[2] if len(entry) > 2 else ""
        suffix = f" ({detail})" if detail else ""
        lines.append(f"  {sheet:<45}: {count} row(s) inserted{suffix}\n")
    with open(SUMMARY_FILE, "a", encoding="utf-8") as f:
        f.writelines(lines)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ensure_config()
    cfg = read_config()

    # --- Run SQL queries ---
    print("Connecting to Magento DB ...")
    tunnel = None
    if cfg.has_section("ssh_tunnel"):
        ssh = cfg["ssh_tunnel"]
        tunnel = _SSHTunnel(
            ssh_host=ssh["host"],
            ssh_port=int(ssh.get("port", "22")),
            ssh_username=ssh["username"],
            ssh_pkey_path=ssh["private_key"],
            remote_host=cfg["magento_db"]["host"],
            remote_port=int(cfg["magento_db"].get("port", "3306")),
        )
        conn = db_connect(cfg, host="127.0.0.1", port=tunnel.local_bind_port)
    else:
        conn = db_connect(cfg)
    try:
        print(f"  Running {ADMIN_SQL.name} ...", end=" ", flush=True)
        admin_rows = run_sql(conn, ADMIN_SQL)
        print(f"{len(admin_rows)} rows")

        print(f"  Running {CUSTOMER_SQL.name} ...", end=" ", flush=True)
        customer_rows = run_sql(conn, CUSTOMER_SQL)
        print(f"{len(customer_rows)} rows")
    finally:
        conn.close()
        if tunnel:
            tunnel.stop()

    if not admin_rows and not customer_rows:
        print("\nNo new errors found. Nothing to write.")
        _write_summary("Magento Cancel Error Bundle Discount Auto", [(ADMIN_SHEET, 0), (CUSTOMER_SHEET, 0)])
        return

    # --- Confirm in interactive mode ---
    if not SCHEDULED:
        print(f"\n  {len(admin_rows)} admin cancel error(s)")
        print(f"  {len(customer_rows)} customer cancel error(s)")
        answer = input("\nAppend to output file? [y/N]: ").strip().lower()
        if answer != "y":
            print("Aborted.")
            return

    # --- Open file via Excel COM and append ---
    file_url = cfg["sharepoint"]["file_url"]

    _EXCEL_RETRIES = 5
    _EXCEL_RETRY_DELAY = 10  # seconds between retries

    for _attempt in range(_EXCEL_RETRIES):
        print("\nOpening output file via Excel ...")
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        _retry = False
        try:
            wb = excel.Workbooks.Open(file_url)

            sheet_names = [wb.Sheets(i+1).Name for i in range(wb.Sheets.Count)]
            print(f"  Sheets found: {sheet_names}")

            ws_admin = wb.Sheets(ADMIN_SHEET)
            ws_cust  = wb.Sheets(CUSTOMER_SHEET)

            # Both sheets have 3 manual cols before SQL data starts at col D
            ANNOTATED_OFFSET = 3
            ITEM_ID_SQL_IDX  = 2  # item_id is the 3rd SQL column (0-based)
            item_id_col = ANNOTATED_OFFSET + 1 + ITEM_ID_SQL_IDX  # col F

            admin_new = [r for r in admin_rows
                         if _str_item_id(r[ITEM_ID_SQL_IDX]) not in existing_item_ids(ws_admin, item_id_col)]
            cust_new  = [r for r in customer_rows
                         if _str_item_id(r[ITEM_ID_SQL_IDX]) not in existing_item_ids(ws_cust, item_id_col)]

            admin_skipped = len(admin_rows) - len(admin_new)
            cust_skipped  = len(customer_rows) - len(cust_new)
            if admin_skipped + cust_skipped:
                print(f"  Skipped {admin_skipped + cust_skipped} duplicate row(s) already in the sheet.")

            if not admin_new and not cust_new:
                print("All rows already present. Nothing to write.")
                _write_summary("Magento Cancel Error Bundle Discount Auto", [(ADMIN_SHEET, 0), (CUSTOMER_SHEET, 0)])
                wb.Close(False)
                return

            if admin_new:
                append_rows(ws_admin, admin_new, ANNOTATED_OFFSET)
                print(f"  Appended {len(admin_new)} row(s) to '{ADMIN_SHEET}'.")

            if cust_new:
                append_rows(ws_cust, cust_new, ANNOTATED_OFFSET)
                print(f"  Appended {len(cust_new)} row(s) to '{CUSTOMER_SHEET}'.")

            wb.Save()
            wb.Close(False)
            print("\nSaved successfully.")
            _write_summary("Magento Cancel Error Bundle Discount Auto",
                           [(ADMIN_SHEET, len(admin_new), f"{admin_skipped} skipped" if admin_skipped else ""),
                            (CUSTOMER_SHEET, len(cust_new), f"{cust_skipped} skipped" if cust_skipped else "")])

        except pywintypes.com_error as e:
            hresult = getattr(e, "args", [None])[0]
            is_excel_busy = hresult == -2147418111
            is_excel_general_retryable = hresult == -2147352567
            if (is_excel_busy or is_excel_general_retryable) and _attempt < _EXCEL_RETRIES - 1:
                print(f"\nExcel busy or not ready, retrying in {_EXCEL_RETRY_DELAY}s (attempt {_attempt + 1}/{_EXCEL_RETRIES}) ...")
                _retry = True
            else:
                print(f"\nERROR writing to Excel: {e}")
                raise
        except Exception as e:
            print(f"\nERROR writing to Excel: {e}")
            raise
        finally:
            try:
                excel.Quit()
            except Exception:
                pass
        if _retry:
            time.sleep(_EXCEL_RETRY_DELAY)
            continue
        break


if __name__ == "__main__":
    LOG_DIR.mkdir(exist_ok=True)
    _log_path = LOG_DIR / f"{datetime.date.today().strftime('%Y%m%d')}.log"
    _orig_out, _orig_err = sys.stdout, sys.stderr
    with open(_log_path, "a", encoding="utf-8") as _lf:
        _lf.write(f"\n{'='*60}\n{datetime.datetime.now():%Y-%m-%d %H:%M:%S} START\n{'='*60}\n")
        sys.stdout = _Tee(_orig_out, _lf)
        sys.stderr = _Tee(_orig_err, _lf)
        try:
            main()
            sys.stdout.write(f"\n{datetime.datetime.now():%Y-%m-%d %H:%M:%S} DONE\n")
        except Exception:
            import traceback
            traceback.print_exc()
            raise
        finally:
            sys.stdout = _orig_out
            sys.stderr = _orig_err
