"""
store_credentials.py
One-time setup: creates config.ini if needed, prompts for any missing
DB connection details, saves the password to Windows Credential Manager,
and stores the output file path in config.ini.

Run once per machine (or whenever connection details change).
Already-filled values are detected and skipped automatically.

Usage:
    python store_credentials.py
"""

import configparser
import getpass
import keyring
from pathlib import Path

CONFIG_FILE = Path(__file__).parent / "config.ini"

cfg = configparser.ConfigParser(interpolation=None)
if CONFIG_FILE.exists():
    cfg.read(CONFIG_FILE)

for section in ("magento_db", "sharepoint", "ssh_tunnel"):
    if not cfg.has_section(section):
        cfg.add_section(section)

if not cfg.get("magento_db", "port", fallback="").strip():
    cfg.set("magento_db", "port", "3306")

if not cfg.get("ssh_tunnel", "port", fallback="").strip():
    cfg.set("ssh_tunnel", "port", "22")

print("Setup — existing values are skipped automatically.\n")

config_changed = False

# ---------------------------------------------------------------------------
# Magento DB connection
# ---------------------------------------------------------------------------
print("[magento_db]")

for field in ("host", "database", "user"):
    current = cfg.get("magento_db", field, fallback="").strip()
    if current:
        print(f"  {field}: {current}  (already set, skipping)")
    else:
        value = input(f"  {field}: ").strip()
        if value:
            cfg.set("magento_db", field, value)
            config_changed = True

user = cfg.get("magento_db", "user", fallback="").strip()
existing_pw = keyring.get_password("magento_db", user) if user else None
if existing_pw:
    print("  password: already stored in Credential Manager, skipping")
else:
    pw = getpass.getpass("  password: ")
    if pw and user:
        keyring.set_password("magento_db", user, pw)
        print("  password: saved to Windows Credential Manager")

print()

# ---------------------------------------------------------------------------
# SSH tunnel
# ---------------------------------------------------------------------------
print("[ssh_tunnel]")

for field in ("host", "username", "private_key"):
    current = cfg.get("ssh_tunnel", field, fallback="").strip()
    if current:
        print(f"  {field}: {current}  (already set, skipping)")
    else:
        value = input(f"  {field}: ").strip()
        if value:
            cfg.set("ssh_tunnel", field, value)
            config_changed = True

print()

# ---------------------------------------------------------------------------
# Output file path
# ---------------------------------------------------------------------------
print("[sharepoint]")

current_url = cfg.get("sharepoint", "file_url", fallback="").strip()
if current_url:
    print(f"  file_url: {current_url}  (already set, skipping)")
else:
    url = input("  Output file path or SharePoint URL: ").strip()
    if url:
        cfg.set("sharepoint", "file_url", url)
        config_changed = True

print()

# ---------------------------------------------------------------------------
# Save config.ini
# ---------------------------------------------------------------------------
with open(CONFIG_FILE, "w") as f:
    cfg.write(f)

if config_changed:
    print("config.ini updated.")

print("Done. You can now run generate_report.py.")
