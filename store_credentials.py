"""
store_credentials.py
Setup: creates config.ini if needed, prompts for any missing connection
details, and saves passwords to Windows Credential Manager.

Run this once per machine (or whenever connection details change).
Already-filled values are detected and skipped automatically.

Usage:
    python store_credentials.py
"""

import configparser
import getpass
import keyring
from pathlib import Path

CONFIG_FILE = Path(__file__).parent / "config.ini"

SECTIONS = ["audit_trail_db", "reward_db"]

# Load existing config, or start fresh
cfg = configparser.ConfigParser()
if CONFIG_FILE.exists():
    cfg.read(CONFIG_FILE)

# Ensure all sections exist with a default port
for section in SECTIONS:
    if not cfg.has_section(section):
        cfg.add_section(section)
    if not cfg.get(section, "port", fallback="").strip():
        cfg.set(section, "port", "3306")

print("DB connection setup — existing values are skipped automatically.\n")

config_changed = False

for section in SECTIONS:
    print(f"[{section}]")

    for field in ("host", "database", "user"):
        current = cfg.get(section, field, fallback="").strip()
        if current:
            print(f"  {field}: {current}  (already set, skipping)")
        else:
            value = input(f"  {field}: ").strip()
            if value:
                cfg.set(section, field, value)
                config_changed = True

    # Password — checked against keyring, not config.ini
    user = cfg.get(section, "user", fallback="").strip()
    existing_pw = keyring.get_password(section, user) if user else None
    if existing_pw:
        print(f"  password: already stored in Credential Manager, skipping")
    else:
        pw = getpass.getpass(f"  password: ")
        if pw and user:
            keyring.set_password(section, user, pw)
            print(f"  password: saved to Windows Credential Manager")

    print()

# Write non-sensitive values back to config.ini
with open(CONFIG_FILE, "w") as f:
    cfg.write(f)

if config_changed:
    print("config.ini updated.")

print("Done. You can now run generate_report.py.")
