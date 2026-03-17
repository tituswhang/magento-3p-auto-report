# 3P Auto — ESP HANDY REWARD Transaction Report

Automates the monthly ESP / HANDY / REWARD transaction spreadsheet.
Runs 6 SQL scripts across 2 MySQL databases, outputs a date-stamped `.xlsx` file,
and optionally emails it via Outlook.

---

## Output

```
01_Outputs/YYMMDD_ESP HANDY REWARD Transaction.xlsx
```

| Sheet | Source DB | SQL File |
|---|---|---|
| ESP Summary | audit_trail | `00_SQL Scripts/00_audit-trail/ESP Summary.sql` |
| ESP Transaction | audit_trail | `00_SQL Scripts/00_audit-trail/ESP Transaction.sql` |
| HANDY Summary | audit_trail | `00_SQL Scripts/00_audit-trail/HANDY Summary.sql` |
| HANDY Transaction | audit_trail | `00_SQL Scripts/00_audit-trail/HANDY Transaction.sql` |
| REWARD Summary | scss_db | `00_SQL Scripts/01_reward/REWARD Summary.sql` |
| REWARD Transaction | scss_db | `00_SQL Scripts/01_reward/REWARD Transaction.sql` |

---

## Project Structure

```
00_3P Auto/
├── 00_SQL Scripts/
│   ├── 00_audit-trail/
│   │   ├── ESP Summary.sql
│   │   ├── ESP Transaction.sql
│   │   ├── HANDY Summary.sql
│   │   └── HANDY Transaction.sql
│   └── 01_reward/
│       ├── REWARD Summary.sql
│       └── REWARD Transaction.sql
├── 01_Outputs/              # Generated spreadsheets (git-ignored)
├── config.ini               # DB connection settings (git-ignored, auto-generated)
├── recipients.ini           # Email recipients (git-ignored, auto-generated)
├── generate_report.py       # Main script
├── store_credentials.py     # One-time DB connection + credential setup
├── schedule_task.py         # Registers the Windows Scheduled Task
└── README.md
```

---

## Setup (first time)

### 1. Install dependencies

```bash
pip install pymysql openpyxl keyring pywin32
```

### 2. Configure connection details and store passwords

`config.ini` is git-ignored and not included in the repository.
Run the setup script — it will prompt for all connection details and passwords:

```bash
python store_credentials.py
```

- **Host, database, user** are saved to `config.ini`
- **Passwords** are saved to **Windows Credential Manager** (encrypted, tied to
  your Windows login, never written to disk)
- Already-filled values are detected and skipped automatically

`config.ini` structure (no passwords):
```ini
[audit_trail_db]
host     = ...
port     = 3306
database = ...
user     = ...

[reward_db]
host     = ...
port     = 3306
database = ...
user     = ...
```

---

## Usage

### Run manually

```bash
python generate_report.py
```

The script will:
1. Auto-create `01_Outputs/` if missing
2. Read connection settings from `config.ini`
3. Retrieve passwords from Windows Credential Manager
4. Execute all 6 SQL scripts
5. Save `YYMMDD_ESP HANDY REWARD Transaction.xlsx` in `01_Outputs/`
6. Prompt whether to send the file via Outlook

### Schedule (every Thursday at 09:00)

Run once to register the task in Windows Task Scheduler:

```bash
python schedule_task.py
```

This registers a task that runs every Thursday at 09:00:
```
python generate_report.py --scheduled
```

In scheduled mode all prompts are skipped — the report is generated and the
freshly created file is emailed automatically using `recipients.ini`.
If `recipients.ini` has no recipients, the email step is silently skipped.

---

## Email

When sending via Outlook, the script always attaches the spreadsheet generated
in that same run. The sender address is pulled automatically from your logged-in
Outlook account.

Recipients are stored in `recipients.ini` (git-ignored). The file is created
automatically the first time you enter recipients manually. Format:

```
[to]
alice@example.com
bob@example.com

[cc]
manager@example.com
```

**Interactive mode** — if `recipients.ini` has recipients you'll be asked whether
to load from file or enter manually. If the file is empty, manual entry is
prompted and the result is saved to `recipients.ini` for next time.

**Scheduled mode** — recipients are loaded from `recipients.ini` automatically,
no prompts.

### Email body

```
Please find attached the ESP HANDY REWARD Transaction report.

This is an automated email.
If you notice any issues with the report, please reach out to <sender>.

Have a nice day!
```

---

## Updating passwords

If a DB password changes, re-run the setup script — it overwrites the stored value:

```bash
python store_credentials.py
```
