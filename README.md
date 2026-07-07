# Multi-Bank Complaint Management System

Automated complaint management system that monitors Outlook inbox, logs complaints to Excel workbooks, dispatches to zonal managers, processes closures, and sends TAT breach reminders.

## Features

- **Auto Complaint Logging** — Reads incoming emails, extracts bank name, SOL ID, fault details, and logs to quarterly Excel workbooks
- **Smart Dispatch** — Routes complaints to the correct zonal manager via email with proper CC list
- **Closure Processing** — Detects closure emails and marks complaints as closed in Excel
- **Duplicate Detection** — Identifies repeat complaints for the same branch and sends reminder instead of re-logging
- **TAT Breach Reminders** — Daily scan sends reminders for overdue complaints (configurable cooldown and daily cap)
- **Wrong Format Auto-Reply** — Automatically replies when complaint email lacks required SOL ID
- **Quotation Handling** — Detects quotation emails and closes associated complaints
- **Quarterly Auto-Rollover** — Creates new quarter workbook automatically when quarter changes

## Supported Banks

SBI, ICICI, Bank of Maharashtra, IndusInd, AU Small Finance, DCB, Kotak Mahindra, HDFC, Mahindra & Mahindra Financial, IIFL, Jana Small Finance, Unity Small Finance, Suroday Small Finance, Equitas Small Finance, Indian Bank, UCO Bank, IDFC First, Shivalik Small Finance, and more.

## Requirements

- **Windows** with Microsoft Outlook (desktop client)
- **Microsoft Excel** (for workbook operations)
- **Python 3.10+** with dependencies:
  ```
  pip install pywin32
  ```
- **SQLite** (included with Python)

## Setup

1. Clone the repository:
   ```
   git clone https://github.com/ujjwalchaudhary/complaint-management-system-public.git
   ```

2. Install dependencies:
   ```
   pip install pywin32
   ```

3. Ensure these Excel files are in the working directory:
   - `COMPLAINTSQ1.xlsm` (and Q2/Q3/Q4 as needed)
   - `MASTERDATA.xlsx` (branch/SOL lookup data)

4. Update `config.py` with your email and routing details.

## Usage

Run the main polling loop:
```
python main.py
```

The system will:
1. Scan inbox for unprocessed emails (last 48 hours)
2. Process new complaints and dispatch to managers
3. Run daily reminder scan at 9 AM for TAT breaches

## Configuration

Edit `config.py` to customize:

| Setting | Description |
|---------|-------------|
| `MY_EMAIL` | Your Outlook email address |
| `BACKLOG_HOURS` | Hours to scan on startup (default: 48) |
| `REMINDER_DAILY_CAP` | Max reminders per day (default: 30) |
| `REMINDER_MIN_DAYS_OVERDUE` | Days past TAT before reminding (default: 3) |
| `REMINDER_COOLDOWN_DAYS` | Days between reminders for same complaint (default: 5) |
| `ROUTING_MAP` | Manager name → email routing |
| `BANK_CC_MAP` | Bank-specific CC recipients |

## Database

SQLite database stores all complaint data, audit logs, and processed email IDs. Run `schema.sql` to recreate:

```
sqlite3 complaints.db < schema.sql
```

## File Structure

```
├── main.py                 # Main orchestrator and polling loop
├── config.py               # All constants, maps, and settings
├── excel_ops.py            # Excel workbook operations
├── db_ops.py               # SQLite database operations
├── parsers.py              # Email parsing (bank, SOL, fault extraction)
├── llm_client.py           # LLM-based closure info extraction
├── utils.py                # Utility functions
├── schema.sql              # SQLite database schema
├── dashboard.py            # Complaint dashboard
├── web_terminal.py         # Web-based terminal interface
└── README.md
```

## Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                     Outlook Inbox                           │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│                   Email Parser                              │
│  • Extract bank name, SOL ID, fault details                 │
│  • Detect closure/quotation emails                          │
│  • Filter replies and forwards                              │
└─────────────────────────┬───────────────────────────────────┘
                          │
          ┌───────────────┼───────────────┐
          │               │               │
          ▼               ▼               ▼
┌─────────────┐  ┌─────────────┐  ┌─────────────┐
│   New       │  │  Closure    │  │  Duplicate  │
│  Complaint  │  │   Email     │  │   Email     │
└──────┬──────┘  └──────┬──────┘  └──────┬──────┘
       │                │                │
       ▼                ▼                ▼
┌─────────────────────────────────────────────────────────────┐
│                    Excel Workbook                           │
│  • Log new complaint                                        │
│  • Mark as closed                                           │
│  • Send reminder for existing                               │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│              Dispatch Email to Manager                       │
│  • Route based on manager assignment                        │
│  • Add bank-specific CC recipients                          │
└─────────────────────────────────────────────────────────────┘
```

## Logs

| File | Purpose |
|------|---------|
| `sent_emails_audit.txt` | All dispatched emails |
| `skipped_emails.txt` | Skipped emails with reasons |
| `closure_audit.txt` | Closure processing log |
| `reminder_audit.txt` | Reminder dispatch log |
| `default_email_log.txt` | Complaints sent to default routing |

## License

MIT License - feel free to use and modify for your projects.
