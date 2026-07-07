-- ══════════════════════════════════════════════════════════════════════════════
-- ANG Complaint System — SQL Schema (SQLite)
-- Replaces Excel-based COMPLAINTSQ*.xlsm and MASTERDATA.xlsx
-- ══════════════════════════════════════════════════════════════════════════════

-- ── 1. MASTERDATA ─────────────────────────────────────────────────────────────
-- Source: MASTERDATA.xlsx → Sheet1
-- One row per SOL/branch. Used for SOL→Bank lookup and complaint enrichment.
CREATE TABLE IF NOT EXISTS masterdata (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    sol_id          TEXT    NOT NULL,           -- Col A: SOL ID / Branch Code / ATM ID
    state           TEXT,                       -- Col B: State
    city            TEXT,                       -- Col C: City
    address         TEXT,                       -- Col D: Address / Branch Name
    bank_name       TEXT    NOT NULL,           -- Col E: Bank canonical name
    zonal_manager   TEXT,                       -- Col F: Zonal Manager name
    atm_id          TEXT,                       -- Col G: ATM ID (SBI-specific)
    amc_type        TEXT                        -- Col I: Type of AMC (CAMC/RENTAL/CMS etc.)
);

CREATE INDEX IF NOT EXISTS idx_masterdata_sol    ON masterdata(sol_id);
CREATE INDEX IF NOT EXISTS idx_masterdata_bank   ON masterdata(bank_name);
CREATE INDEX IF NOT EXISTS idx_masterdata_sol_bank ON masterdata(sol_id, bank_name);

-- ── 2. COMPLAINTS ─────────────────────────────────────────────────────────────
-- Source: COMPLAINTSQ*.xlsm → all bank sheets (SBI, ICICI, BOM, etc.)
-- One row per complaint. Replaces ALL per-bank sheets.
CREATE TABLE IF NOT EXISTS complaints (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    complaint_no    TEXT    NOT NULL UNIQUE,    -- Col A: e.g. ICICI-042717767-CAMC
    bank_name       TEXT    NOT NULL,           -- Col B: Bank canonical name
    sol_id          TEXT    NOT NULL,           -- Col C: SOL ID
    state           TEXT,                       -- Col D: State
    city            TEXT,                       -- Col E: City
    address         TEXT,                       -- Col F: Address
    zonal_manager   TEXT,                       -- Col G: Zonal Manager
    received_date   TEXT,                       -- Col H: Call received date (ISO string)
    nature_fault    TEXT,                       -- Col I: Nature of Fault
    tentative_date  TEXT,                       -- Col J: Tentative resolution date
    engineer_visit  TEXT,                       -- Col K: Engineer visit date
    close_date      TEXT,                       -- Col N: Closure date
    status          TEXT    DEFAULT 'OPEN',     -- Col O: OPEN / CLOSED
    close_remark    TEXT,                       -- Col P: Closure remark
    sol_id_backup   TEXT,                       -- Col R: SOL backup (SBI uses ATM ID in Col C)
    email_source    TEXT,                       -- Col S: 'EMAIL' if SOL came from email, NULL if from MasterData
    quarter         TEXT    NOT NULL,           -- Q1/Q2/Q3/Q4 — which quarter workbook
    created_at      TEXT    DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_comp_complaint_no ON complaints(complaint_no);
CREATE INDEX IF NOT EXISTS idx_comp_sol          ON complaints(sol_id);
CREATE INDEX IF NOT EXISTS idx_comp_sol_backup   ON complaints(sol_id_backup);
CREATE INDEX IF NOT EXISTS idx_comp_bank         ON complaints(bank_name);
CREATE INDEX IF NOT EXISTS idx_comp_status       ON complaints(status);
CREATE INDEX IF NOT EXISTS idx_comp_received     ON complaints(received_date);
CREATE INDEX IF NOT EXISTS idx_comp_quarter      ON complaints(quarter);
CREATE INDEX IF NOT EXISTS idx_comp_sol_status   ON complaints(sol_id, status);

-- ── 3. PROCESSED_IDS ──────────────────────────────────────────────────────────
-- Source: processed_ids.txt
-- Tracks which email EntryIDs have been processed (prevents re-processing).
CREATE TABLE IF NOT EXISTS processed_ids (
    entry_id    TEXT PRIMARY KEY,
    processed_at TEXT DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_pid_date ON processed_ids(processed_at);

-- ── 4. MISSING_SOL_LOG ────────────────────────────────────────────────────────
-- Source: MissingSOLs sheet in Excel / skipped_emails.txt
-- Emails where SOL was not found in MasterData.
CREATE TABLE IF NOT EXISTS missing_sol_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    sol_id          TEXT,
    bank_name       TEXT,
    subject         TEXT,
    received_date   TEXT,
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 5. DUPLICATE_LOG ──────────────────────────────────────────────────────────
-- Source: DuplicatesLog sheet in Excel
-- Complaints skipped because they were already logged (same SOL + date + fault).
CREATE TABLE IF NOT EXISTS duplicate_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    sol_id          TEXT,
    bank_name       TEXT,
    sheet_name      TEXT,
    nature_fault    TEXT,
    received_date   TEXT,
    subject         TEXT,
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 6. AUDIT_LOG (sent emails) ────────────────────────────────────────────────
-- Source: sent_emails_audit.txt
-- Every complaint logged and every dispatch email sent.
CREATE TABLE IF NOT EXISTS audit_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    entry_type      TEXT    NOT NULL,           -- 'LOGGED', 'SENT', 'MASTERDATA_MISS'
    complaint_no    TEXT,
    sol_id          TEXT,
    bank_name       TEXT,
    subject         TEXT,
    details         TEXT,                       -- To/CC recipients, error messages
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 7. SKIP_LOG ───────────────────────────────────────────────────────────────
-- Source: skipped_emails.txt
-- Every email skipped and reason why.
CREATE TABLE IF NOT EXISTS skip_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    reason          TEXT    NOT NULL,
    details         TEXT,
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 8. CLOSURE_LOG ────────────────────────────────────────────────────────────
-- Source: closure_audit.txt
-- All closure attempts (success, already closed, skip).
CREATE TABLE IF NOT EXISTS closure_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    action          TEXT    NOT NULL,
    details         TEXT,
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 9. REMINDER_LOG ───────────────────────────────────────────────────────────
-- Source: reminder_audit.txt
-- Reminder dispatch attempts and results.
CREATE TABLE IF NOT EXISTS reminder_log (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    action          TEXT    NOT NULL,
    details         TEXT,
    logged_at       TEXT DEFAULT (datetime('now'))
);

-- ── 10. REMINDERS_SENT ────────────────────────────────────────────────────────
-- Source: reminders_sent.txt
-- Tracks when reminders were last sent per complaint (cooldown logic).
CREATE TABLE IF NOT EXISTS reminders_sent (
    complaint_no    TEXT PRIMARY KEY,
    last_sent_date  TEXT NOT NULL               -- YYYY-MM-DD
);

-- ── 11. REMINDER_LAST_RUN ─────────────────────────────────────────────────────
-- Source: reminder_last_run.txt
-- Single-row table: when reminders were last run.
CREATE TABLE IF NOT EXISTS reminder_last_run (
    id              INTEGER PRIMARY KEY CHECK (id = 1),
    last_run_date   TEXT
);

-- ── 12. PENDING_DISPATCH ──────────────────────────────────────────────────────
-- In-memory only in current code (pending_dispatch dict).
-- Persisted here so restarts don't lose pending dispatches.
CREATE TABLE IF NOT EXISTS pending_dispatch (
    entry_id        TEXT PRIMARY KEY,
    bank_prefix     TEXT    NOT NULL,
    sol_id          TEXT    NOT NULL,
    attempts        INTEGER DEFAULT 0,
    created_at      TEXT DEFAULT (datetime('now'))
);
