# Magento Cancel Error (Bundle Discount) Auto

Appends Magento cancellation errors caused by bundle discounts from MariaDB
to the output Excel file.

Tracks orders where cancellation failed with:
`"Skipping Item CANCEL/REFUND due to bundle discount"`

---

## Output

Rows are appended to two active sheets in the output file:

| Sheet | SQL File | Manual cols | SQL starts |
|---|---|---|---|
| `Admin Cancel` | `Admin.sql` | A = empty, B = Dispute, C = Refund status | Col D |
| `Customer Cancel` | `Customer.sql` | A = empty, B = Dispute, C = Grace Memo | Col D |

A third sheet `Customer Cancel raw` exists for reference only and is not written by the script.

SQL columns (12 total, in order):
`increment_id | created_at | item_id | sku | qty_invoiced | qty_refunded | qty_canceled | item_ids | main_created_at | comments | sub_created_at | sub_comments`

---

## Project Structure

```
05_Magento Cancel Error Skipping Item CANCEL REFUND due to bundle discount Auto/
├── 00_SQL Scripts/
│   └── 00_SQL Queries/
│       └── 00_Magento/
│           ├── Admin.sql
│           └── Customer.sql
├── 01_Outputs/              # Output Excel file (git-ignored)
├── config.ini               # DB connection settings (git-ignored, auto-generated)
├── generate_report.py       # Main script
├── store_credentials.py     # One-time DB connection + credential setup
├── schedule_task.py         # Registers the Windows Scheduled Task
└── README.md
```

---

## Setup (first time)

### 1. Install dependencies

```bash
pip install pymysql keyring pywin32 paramiko
```

### 2. Configure connection details and store password

`config.ini` is git-ignored and not included in the repository.
Run the setup script -- it prompts for all connection details:

```bash
python store_credentials.py
```

- **host, database, user** are saved to `config.ini`
- **password** is saved to **Windows Credential Manager** (encrypted, never written to disk)
- **SSH tunnel host, username, private key path** are saved to `config.ini`
- **Output file path** is saved to `config.ini` under `[sharepoint] file_url`
- Already-filled values are detected and skipped automatically

`config.ini` structure:
```ini
[magento_db]
host     = ...
port     = 3306
database = ...
user     = ...

[ssh_tunnel]
host        = ...
port        = 22
username    = ...
private_key = C:\Users\...\keyfile

[sharepoint]
file_url = C:\Users\...\output.xlsx
```

> **Note:** The MariaDB server is not directly reachable from outside the corporate
> network. `generate_report.py` automatically opens an SSH tunnel through the bastion
> host configured in `[ssh_tunnel]` before connecting. Make sure you are on VPN and
> that your private key file is accessible.

> **Tip:** The DB credentials (`[magento_db]` and `[ssh_tunnel]`) are identical to
> the `01_Daily PG Capture & Refund error Auto` project. You can copy `config.ini`
> from that project and only update `[sharepoint] file_url`.

---

## Usage

### Run manually

```bash
python generate_report.py
```

The script will:
1. Connect to the Magento DB via SSH tunnel and run both SQL scripts
2. Report how many admin and customer cancel errors were found
3. Ask for confirmation before writing
4. Open the output file via Excel COM
5. Append new rows to `Admin Cancel` and `Customer Cancel`
6. Save and close

### Schedule (every weekday at 08:30)

Run once to register the task in Windows Task Scheduler:

```bash
python schedule_task.py
```

This registers a task that runs:
```
python generate_report.py --scheduled
```

In scheduled mode all prompts are skipped -- rows are appended automatically.
If both queries return 0 rows, the Excel file is not opened.

---

## Deduplication

Before appending, the script checks existing `item_id` values in column F of
each sheet. Rows whose `item_id` is already present are skipped, preventing
re-insertion on re-runs (since the SQL always returns all unresolved errors).

When a customer cancel error is resolved, add its `item_id` to the
`soi.item_id NOT IN (...)` exclusion list in `Customer.sql` to keep the query clean.

---

## Run Summary

After each run, a timestamped entry is appended to the shared summary file
`../run_summary.txt`:

```
=== YYYY-MM-DD HH:MM:SS | Magento Cancel Error Bundle Discount Auto ===
  Admin Cancel                             : N row(s) inserted (M skipped)
  Customer Cancel                          : N row(s) inserted
```

The `(M skipped)` detail only appears when duplicates were found.
Written at every exit path, including when there is nothing to insert (0 rows).

---

## Updating passwords

If the DB password changes, re-run the setup script -- it overwrites the stored value:

```bash
python store_credentials.py
```
