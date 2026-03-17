"""
generate_report.py
Automates ESP HANDY REWARD Transaction spreadsheet generation.

Usage:
    python generate_report.py              # interactive
    python generate_report.py --scheduled  # non-interactive (Task Scheduler)

Reads non-sensitive config from config.ini and passwords from Windows
Credential Manager (keyring), executes 6 SQL scripts across two MySQL
databases, and writes a date-stamped .xlsx file to the project root.
"""

import configparser
import sys
from datetime import date
from pathlib import Path

SCHEDULED = "--scheduled" in sys.argv

import keyring
import pymysql
import openpyxl
import pywintypes
import time
import win32com.client

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).parent
CONFIG_FILE = BASE_DIR / "config.ini"
RECIPIENTS_FILE = BASE_DIR / "recipients.ini"
SQL_DIR = BASE_DIR / "00_SQL Scripts"

AUDIT_TRAIL_SCRIPTS = [
    (SQL_DIR / "00_audit-trail" / "ESP Summary.sql",     "ESP Summary"),
    (SQL_DIR / "00_audit-trail" / "ESP Transaction.sql", "ESP Transaction"),
    (SQL_DIR / "00_audit-trail" / "HANDY Summary.sql",   "HANDY Summary"),
    (SQL_DIR / "00_audit-trail" / "HANDY Transaction.sql","HANDY Transaction"),
]

REWARD_SCRIPTS = [
    (SQL_DIR / "01_reward" / "REWARD Summary.sql",     "REWARD Summary"),
    (SQL_DIR / "01_reward" / "REWARD Transaction.sql", "REWARD Transaction"),
]


OUTPUT_DIR = BASE_DIR / "01_Outputs"


# ---------------------------------------------------------------------------
# Bootstrap
# ---------------------------------------------------------------------------
def ensure_config():
    if not CONFIG_FILE.exists():
        print("ERROR: config.ini not found.")
        print("       Run store_credentials.py first to set up connection details.")
        sys.exit(1)


def ensure_output_dir():
    OUTPUT_DIR.mkdir(exist_ok=True)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def read_config():
    cfg = configparser.ConfigParser()
    cfg.read(CONFIG_FILE)
    return cfg


def db_connect(cfg, section):
    user = cfg[section]["user"]
    password = keyring.get_password(section, user)
    if password is None:
        print(f"ERROR: No password found in Windows Credential Manager for [{section}] / {user}.")
        print("       Run store_credentials.py first.")
        sys.exit(1)
    return pymysql.connect(
        host=cfg[section]["host"],
        port=int(cfg[section]["port"]),
        database=cfg[section]["database"],
        user=user,
        password=password,
        cursorclass=pymysql.cursors.Cursor,
    )


def run_script(conn, sql_path):
    """Execute a SQL file and return (column_names, rows)."""
    sql = sql_path.read_text(encoding="utf-8")
    with conn.cursor() as cur:
        cur.execute(sql)
        columns = [desc[0] for desc in cur.description]
        rows = cur.fetchall()
    return columns, rows


def write_sheet(ws, columns, rows):
    ws.append(columns)
    for row in rows:
        ws.append(list(row))


def collect_emails(prompt):
    """Prompt for email addresses one at a time; empty line ends input."""
    emails = []
    print(prompt)
    while True:
        entry = input("  > ").strip()
        if not entry:
            break
        emails.append(entry)
    return emails


def load_recipients_file():
    """Parse recipients.ini into (to_list, cc_list).

    File format:
        [to]
        alice@example.com
        bob@example.com

        [cc]
        manager@example.com
    """
    to_list, cc_list = [], []
    current = None
    for line in RECIPIENTS_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line.startswith("#"):
            continue
        if line == "[to]":
            current = to_list
        elif line == "[cc]":
            current = cc_list
        elif line and current is not None:
            current.append(line)
    return to_list, cc_list


def save_recipients_file(recipients, cc):
    """Write recipients and CC to recipients.ini."""
    lines = ["[to]\n"]
    for email in recipients:
        lines.append(f"{email}\n")
    lines.append("\n[cc]\n")
    for email in cc:
        lines.append(f"{email}\n")
    RECIPIENTS_FILE.write_text("".join(lines), encoding="utf-8")
    print(f"Recipients saved to {RECIPIENTS_FILE.name}.")


def prompt_and_send_email(output_path, today):
    if SCHEDULED:
        # Non-interactive: auto-send from recipients.ini, skip if empty
        recipients, cc = load_recipients_file() if RECIPIENTS_FILE.exists() else ([], [])
        if not recipients:
            print("Scheduled run: no recipients in recipients.ini, skipping email.")
            return
    else:
        answer = input("\nWould you like to send this report via Outlook? [y/N]: ").strip().lower()
        if answer != "y":
            return

        # --- Recipient selection ---
        file_has_recipients = RECIPIENTS_FILE.exists() and bool(load_recipients_file()[0])

        if file_has_recipients:
            use_file = input(f"Load recipients from {RECIPIENTS_FILE.name}? [y/N]: ").strip().lower()
            if use_file == "y":
                recipients, cc = load_recipients_file()
                print(f"  To:  {', '.join(recipients)}")
                print(f"  CC:  {', '.join(cc) if cc else '(none)'}")
            else:
                recipients = collect_emails("Enter recipient emails (one per line, blank line when done):")
                cc = collect_emails("Enter CC emails (one per line, blank line to skip):")
        else:
            recipients = collect_emails("Enter recipient emails (one per line, blank line when done):")
            cc = collect_emails("Enter CC emails (one per line, blank line to skip):")
            if recipients:
                save_recipients_file(recipients, cc)

        if not recipients:
            print("No recipients entered. Skipping email.")
            return

        print()
        print(f"  To:  {', '.join(recipients)}")
        if cc:
            print(f"  CC:  {', '.join(cc)}")
        print(f"  Attachment: {output_path.name}")

        confirm = input("\nSend? [y/N]: ").strip().lower()
        if confirm != "y":
            print("Email cancelled.")
            return

    _OUTLOOK_RETRIES = 5
    _OUTLOOK_RETRY_DELAY = 10  # seconds between retries

    for _attempt in range(_OUTLOOK_RETRIES):
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            sender_email = outlook.Session.Accounts.Item(1).SmtpAddress

            mail = outlook.CreateItem(0)  # 0 = olMailItem
            mail.Subject = f"{today}_ESP HANDY REWARD Transaction"
            mail.To = "; ".join(recipients)
            if cc:
                mail.CC = "; ".join(cc)
            mail.Body = (
                "Please find the attached ESP HANDY REWARD Transaction report.\n\n"
                "This is an automated email.\nIf you notice any issues with the report, "
                f"please reach out to {sender_email}.\n\n"
                "Have a nice day!\n"
            )
            mail.Attachments.Add(str(output_path.resolve()))
            mail.Send()
            print("Email sent.")
            break
        except pywintypes.com_error as e:
            if e.args[0] == -2147418111 and _attempt < _OUTLOOK_RETRIES - 1:
                print(f"Outlook busy, retrying in {_OUTLOOK_RETRY_DELAY}s (attempt {_attempt + 1}/{_OUTLOOK_RETRIES}) ...")
                time.sleep(_OUTLOOK_RETRY_DELAY)
                continue
            print(f"ERROR sending email: {e}")
            raise


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    ensure_config()
    ensure_output_dir()
    cfg = read_config()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    # --- audit-trail DB (4 scripts) ---
    print("Connecting to audit_trail_db ...")
    conn_at = db_connect(cfg, "audit_trail_db")
    try:
        for sql_path, sheet_name in AUDIT_TRAIL_SCRIPTS:
            print(f"  Running {sql_path.name} -> sheet '{sheet_name}' ...", end=" ")
            columns, rows = run_script(conn_at, sql_path)
            ws = wb.create_sheet(title=sheet_name)
            write_sheet(ws, columns, rows)
            print(f"{len(rows)} rows")
    finally:
        conn_at.close()

    # --- reward DB (2 scripts) ---
    print("Connecting to reward_db ...")
    conn_rw = db_connect(cfg, "reward_db")
    try:
        for sql_path, sheet_name in REWARD_SCRIPTS:
            print(f"  Running {sql_path.name} -> sheet '{sheet_name}' ...", end=" ")
            columns, rows = run_script(conn_rw, sql_path)
            ws = wb.create_sheet(title=sheet_name)
            write_sheet(ws, columns, rows)
            print(f"{len(rows)} rows")
    finally:
        conn_rw.close()

    # --- Save ---
    today = date.today().strftime("%y%m%d")
    output_name = f"{today}_ESP HANDY REWARD Transaction.xlsx"
    output_path = OUTPUT_DIR / output_name
    wb.save(output_path)
    print(f"\nSaved: {output_path}")

    prompt_and_send_email(output_path, today)


if __name__ == "__main__":
    main()
