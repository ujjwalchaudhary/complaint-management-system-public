import win32com.client
import re
import time
import os
from datetime import datetime, timedelta

# ── CONFIGURATION ─────────────────────────────────────────────────────────────
WORKBOOK_IMAINTAIN   = "I-MAINTAIN CALL APR TO JUNE-2026.xlsx"
WORKBOOK_OTHER       = "CALL LOGGED DETAIL APR-MAY-JUNE-26.xlsx"

CLOSURE_LOG          = "imaintain_closure_audit.txt"
SKIP_LOG             = "imaintain_skipped.txt"
PROCESSED_IDS_FILE   = "imaintain_processed_ids.txt"

BACKLOG_HOURS        = 24
CLEANUP_DAYS         = 30

# ── BANK CONFIGURATION ────────────────────────────────────────────────────────
# Each bank maps prefix → {workbook, sheet, suffixes, complaint_col,
#                          close_date_col, status_col, close_remark_col, engineer_visit_col}
#
# Two layout types:
#   Standard:  complaint=B(2),  engineer_visit=O(15), close_date=P(16), status=Q(17), remark=R(18)
#   Extended:  complaint=C(3),  engineer_visit=P(16), close_date=Q(17), status=R(18), remark=S(19)

BANK_CONFIG = {
    "HDFC": {
        "workbook": WORKBOOK_OTHER, "sheet": "HDFC",
        "suffixes": ["CAMC"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "ICICI": {
        "workbook": WORKBOOK_OTHER, "sheet": "ICICI",
        "suffixes": ["CAMC"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "IND": {
        "workbook": WORKBOOK_OTHER, "sheet": "INDUS",
        "suffixes": ["CAMC", "CMS"],
        "complaint_col": 3, "engineer_visit_col": 16, "close_date_col": 17, "status_col": 18, "close_remark_col": 19,
        "sheet_by_suffix": {"CAMC": "INDUS", "CMS": "INDUS CMS"},
    },
    "MF": {
        "workbook": WORKBOOK_OTHER, "sheet": "MFL",
        "suffixes": ["RENTAL"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "JANA": {
        "workbook": WORKBOOK_OTHER, "sheet": "JANA",
        "suffixes": ["CAMC", "CMS"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "IIFL": {
        "workbook": WORKBOOK_OTHER, "sheet": "GENTECH",
        "suffixes": ["CMS"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "KOT": {
        "workbook": WORKBOOK_OTHER, "sheet": "KOTAK",
        "suffixes": ["RENTAL"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "UJJIV": {
        "workbook": WORKBOOK_OTHER, "sheet": "UJJIVAN",
        "suffixes": ["CAMC"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "SBI": {
        "workbook": WORKBOOK_OTHER, "sheet": "STATE BANK OF INDIA",
        "suffixes": ["CMS"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "BOM": {
        "workbook": WORKBOOK_OTHER, "sheet": "BANK OF MAHARASHTRA",
        "suffixes": ["RENTAL"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "AU": {
        "workbook": WORKBOOK_OTHER, "sheet": "AU",
        "suffixes": ["CAMC"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "SSFB": {
        "workbook": WORKBOOK_OTHER, "sheet": "SSFB",
        "suffixes": ["CAMC"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "ESFB": {
        "workbook": WORKBOOK_OTHER, "sheet": "Pvt",
        "suffixes": ["CMS"],
        "complaint_col": 2, "engineer_visit_col": 15, "close_date_col": 16, "status_col": 17, "close_remark_col": 18,
    },
    "DCB": {
        "workbook": WORKBOOK_OTHER, "sheet": "DCB",
        "suffixes": ["CMS"],
        "complaint_col": 3, "engineer_visit_col": 16, "close_date_col": 17, "status_col": 18, "close_remark_col": 19,
    },
}

ALL_PREFIXES_REGEX = "|".join(sorted(BANK_CONFIG.keys(), key=len, reverse=True))

ALL_SUFFIXES = set()
for cfg in BANK_CONFIG.values():
    ALL_SUFFIXES.update(cfg["suffixes"])
ALL_SUFFIXES_REGEX = "|".join(sorted(ALL_SUFFIXES, key=len, reverse=True))

# ── SKIP PREFIXES ─────────────────────────────────────────────────────────────
CLOSURE_SKIP_PREFIXES = ["UJJI", "UTK"]

# ── CLOSURE KEYWORDS ─────────────────────────────────────────────────────────
# High-confidence multi-word phrases (strong signal of closure)
CLOSURE_PHRASES = [
    "kindly close", "please close", "call may be closed", "issue fixed",
    "engineer has visited", "site issue resolved", "call is resolved",
    "attended by engineer", "visit completed", "visit done",
    "device replaced", "fault rectified", "replacement done",
    "problem solved", "request to close", "call closed", "work done",
    "complaint closed", "complaint resolved", "site is ok",
    "issue has been resolved", "problem has been resolved",
    "kindly confirm and close", "confirm and close",
    "issue resolved", "engineer visited",
    "close the complaint", "close the call", "please close this",
    "kindly close this", "resolved and closed",
]

# Single/double-word keywords (need context check, weaker signal)
CLOSURE_KEYWORDS_WEAK = [
    "resolved", "closed", "close",
]

# Keywords that indicate the email is NOT a closure (negative signals)
NON_CLOSURE_KEYWORDS = [
    "not resolved", "not closed", "not yet resolved", "still pending",
    "pending closure", "yet to close", "awaiting closure", "closure pending",
    "not able to close", "cannot close", "can't close", "unable to close",
    "issue is open", "complaint is open", "still open", "reopen",
    "reopened", "re-open", "escalat", "follow up", "follow-up",
    "reminder", "reminder for", "pending from", "status update",
    "no update", "no response", "no reply",
]

# Signature-like phrases that should NOT count as closure context
SIGNATURE_PHRASES = [
    "visit completed", "engineer visited", "attended by",
    "coordinator", "desk of", "regards,", "best regards",
    "thank you,", "thanks and regards", "warm regards",
    "from the desk of", "phone:", "mobile:", "email:",
    "confidential", "this email and any attachments",
    "disclaimer", "this is a system generated",
]


# ── HELPERS ───────────────────────────────────────────────────────────────────

def write_to_log(filepath, message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(filepath, "a", encoding="utf-8") as f:
            f.write(f"[{timestamp}] {message}\n")
    except:
        pass


# ── MAIN CLASS ────────────────────────────────────────────────────────────────

class IMaintainClosureHandler:

    def __init__(self):
        self.processed_entry_ids = self._load_processed_ids()
        print(f"  Loaded {len(self.processed_entry_ids)} already-processed IDs from disk.")

    # ── PERSISTENT ID STORAGE ─────────────────────────────────────────────────

    def _load_processed_ids(self):
        ids = set()
        if not os.path.exists(PROCESSED_IDS_FILE):
            return ids

        cutoff_date = (datetime.now() - timedelta(days=CLEANUP_DAYS)).date()
        kept_lines  = []

        try:
            with open(PROCESSED_IDS_FILE, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    parts = line.split("|")
                    if len(parts) == 2:
                        entry_id, date_str = parts
                        try:
                            entry_date = datetime.strptime(date_str, "%Y-%m-%d").date()
                            if entry_date >= cutoff_date:
                                ids.add(entry_id)
                                kept_lines.append(line)
                        except ValueError:
                            ids.add(entry_id)
                            kept_lines.append(line)
                    else:
                        ids.add(line)
                        kept_lines.append(line)

            with open(PROCESSED_IDS_FILE, "w", encoding="utf-8") as f:
                for line in kept_lines:
                    f.write(line + "\n")

        except Exception as e:
            print(f"  Warning: Could not load processed IDs: {e}")

        return ids

    def _mark_done(self, entry_id):
        self.processed_entry_ids.add(entry_id)
        today = datetime.now().strftime("%Y-%m-%d")
        try:
            with open(PROCESSED_IDS_FILE, "a", encoding="utf-8") as f:
                f.write(f"{entry_id}|{today}\n")
        except Exception as e:
            print(f"  Warning: Could not save processed ID: {e}")

    # ── BANK LOOKUP ───────────────────────────────────────────────────────────

    def _lookup_bank(self, prefix, suffix=None):
        cfg = BANK_CONFIG.get(prefix.upper())
        if not cfg:
            return None
        if suffix and "sheet_by_suffix" in cfg:
            resolved = dict(cfg)
            resolved["sheet"] = cfg["sheet_by_suffix"].get(suffix.upper(), cfg["sheet"])
            return resolved
        return dict(cfg)

    # ── COMPLAINT NUMBER EXTRACTION ───────────────────────────────────────────

    def extract_complaint_number(self, subject, body):
        """
        Extract complaint number with suffix for precise matching.

        Formats tried (in order):
          1. PREFIX-DIGITS-SUFFIX  (e.g. HDFC-062517071-CAMC)  -> full match
          2. PREFIX-DIGITS         (e.g. ICICI-0602161586)      -> prefix+digits only

        Returns (comp_no, suffix) tuple or (None, None).
        """
        # Pattern 1: full format with suffix
        pattern_full = (
            r'\b(' + ALL_PREFIXES_REGEX + r')-'
            r'(\d{7,12})-'
            r'(' + ALL_SUFFIXES_REGEX + r')\b'
        )
        match = re.search(pattern_full, subject, re.IGNORECASE)
        if not match:
            match = re.search(pattern_full, body, re.IGNORECASE)
        if match:
            prefix = match.group(1).upper()
            digits = match.group(2)
            suffix = match.group(3).upper()
            return f"{prefix}-{digits}-{suffix}", prefix, suffix

        # Pattern 2: prefix + digits only (no suffix)
        pattern_partial = r'\b(' + ALL_PREFIXES_REGEX + r')-(\d{7,12})\b'
        match = re.search(pattern_partial, subject, re.IGNORECASE)
        if not match:
            match = re.search(pattern_partial, body, re.IGNORECASE)
        if match:
            prefix = match.group(1).upper()
            digits = match.group(2)
            return f"{prefix}-{digits}", prefix, None

        return None, None, None

    # ── QUOTED CONTENT STRIPPING ──────────────────────────────────────────────

    def _strip_quoted_content(self, body):
        """Remove forwarded/quoted sections, return only the NEW message content."""
        text = body

        # Cut at common forwarded/quoted message boundaries
        cut_markers = [
            "\n-----forwarded message-----",
            "\n-----original message-----",
            "\n---------- forward message ----------",
            "\n---------- original message ----------",
            "\n_____forwarded message_____",
            "\n_____original message_____",
            "\nsubject: forwarded message",
            "\nsent from my",
            "\n____________________________",
            "\n________________________________",
            "\nfrom:.*sent:",
            "\nfrom:.*on behalf of",
            "\n>.*original message",
            "\n>.*forwarded message",
            "\n>.*wrote:",
            "\n>.*on.*wrote:",
        ]

        text_lower = text.lower()
        earliest_cut = len(text)

        for marker in cut_markers:
            pos = text_lower.find(marker.lower())
            if pos > 0 and pos < earliest_cut:
                earliest_cut = pos

        # Also check for "On <date>, <name> wrote:" pattern (common Outlook reply)
        on_pattern = re.search(r'\bon\s+\w+\s+\d{1,2},?\s+\d{4},?\s+at\s+\d{1,2}:\d{2}', text_lower)
        if on_pattern and on_pattern.start() < earliest_cut:
            earliest_cut = on_pattern.start()

        if earliest_cut < len(text):
            text = text[:earliest_cut]

        # Cut at "From:", "Sent:", "To:" block (email header in body)
        header_pattern = re.search(r'\n\s*from:\s*\S+@\S+', text_lower)
        if header_pattern and header_pattern.start() > 0:
            text = text[:header_pattern.start()]

        return text

    def _is_in_signature_block(self, text, keyword_pos):
        """Check if a keyword match at keyword_pos falls inside a signature block."""
        # Look backwards from keyword_pos to find signature start markers
        before = text[:keyword_pos]
        lines = before.split('\n')

        # Check if any of the last 5 lines before the keyword are signature-like
        check_lines = lines[-min(5, len(lines)):]
        for line in check_lines:
            line_lower = line.lower().strip()
            if not line_lower:
                continue
            for sig_phrase in SIGNATURE_PHRASES:
                if sig_phrase in line_lower:
                    return True
            # Lines that are mostly separators (dashes, equals, underscores)
            stripped = line.strip().replace('-', '').replace('=', '').replace('_', '').replace(' ', '')
            if not stripped and len(line.strip()) > 3:
                return True

        return False

    # ── CLOSURE DETECTION ────────────────────────────────────────────────────

    def is_closure_email(self, subject, body):
        """
        Detect if an email is a genuine complaint closure.

        Logic:
        1. Strip quoted/forwarded content from body
        2. Check for non-closure keywords (negative signals)
        3. Check subject for closure phrases (strong signal)
        4. Check new body content for closure phrases (strong signal)
        5. For weak single-word keywords, require context check
        """
        subject_lower = subject.lower().strip()
        new_body = self._strip_quoted_content(body)
        new_body_lower = new_body.lower()

        # Step 1: Check for negative keywords — these override any closure signal
        for neg_kw in NON_CLOSURE_KEYWORDS:
            if neg_kw in subject_lower:
                return False
            if neg_kw in new_body_lower:
                # Only reject if the negative keyword is in the NEW content, not quoted
                return False

        # Step 2: Check subject for strong closure phrases (highest confidence)
        for phrase in CLOSURE_PHRASES:
            if phrase in subject_lower:
                return True

        # Step 3: Check subject for weak keywords with context
        for kw in CLOSURE_KEYWORDS_WEAK:
            if kw in subject_lower:
                # "close" in subject is strong if followed by relevant words
                if kw == "close":
                    if re.search(r'\bclose\s+(the\s+)?(call|complaint|ticket|issue)\b', subject_lower):
                        return True
                elif kw in ("resolved", "closed"):
                    return True

        # Step 4: Check new body content for strong closure phrases
        for phrase in CLOSURE_PHRASES:
            pos = new_body_lower.find(phrase)
            if pos >= 0:
                # Ensure it's not inside a signature block
                if not self._is_in_signature_block(new_body, pos):
                    return True

        # Step 5: Check new body for weak keywords — require stronger context
        for kw in CLOSURE_KEYWORDS_WEAK:
            pos = new_body_lower.find(kw)
            while pos >= 0:
                # Get surrounding context (100 chars before and after)
                start = max(0, pos - 80)
                end = min(len(new_body_lower), pos + len(kw) + 80)
                context = new_body_lower[start:end]

                # Skip if in signature
                if self._is_in_signature_block(new_body, pos):
                    pos = new_body_lower.find(kw, pos + len(kw))
                    continue

                if kw == "close":
                    # "close" needs to be near "call", "complaint", "ticket", or "issue"
                    if re.search(r'\bclose\w*\s+(the\s+)?(call|complaint|ticket|issue)\b', context):
                        return True
                    if re.search(r'(call|complaint|ticket|issue)\w*\s+(is\s+|has\s+|can\s+|may\s+|should\s+)?close\w*', context):
                        return True
                elif kw == "resolved":
                    # "resolved" needs subject/object context
                    if re.search(r'(issue|complaint|problem|call|ticket|fault|device)\w*\s+(is\s+|has\s+|was\s+|been\s+|already\s+)?resolved', context):
                        return True
                    if re.search(r'resolved\s+(and\s+)?(closed|completed|done)', context):
                        return True
                    if re.search(r'(has\s+been|is\s+now|already)\s+resolved', context):
                        return True
                elif kw == "closed":
                    # "closed" needs to refer to a complaint/call
                    if re.search(r'(call|complaint|ticket|issue)\w*\s+(is\s+|has\s+|been\s+|already\s+)?closed', context):
                        return True
                    if re.search(r'(has\s+been|is\s+now|already)\s+closed', context):
                        return True

                pos = new_body_lower.find(kw, pos + len(kw))

        return False

    # ── CLEAN CLOSURE REMARK ─────────────────────────────────────────────────

    def extract_closure_remark(self, body):
        text = self._strip_quoted_content(body)

        cut_markers = [
            "\nfrom:", "\r\nfrom:",
            "\nsent:", "\r\nsent:",
            "\nto:", "\r\nto:",
        ]
        for marker in cut_markers:
            pos = text.lower().find(marker)
            if pos > 0:
                text = text[:pos]

        on_match = re.search(r'\nOn\s+\w+\s+\d{1,2},?\s+\d{4},?\s+at\s+\d{1,2}:\d{2}', text, re.IGNORECASE)
        if on_match and on_match.start() > 0:
            text = text[:on_match.start()]

        text = re.sub(r'https?://\S+', '', text)
        text = re.sub(r'<https?://[^>]+>', '', text)

        for phrase in ["this email and any attachments",
                       "confidential and intended",
                       "from the desk of",
                       "this is a system generated",
                       "disclaimer",
                       "classification:"]:
            pos = text.lower().find(phrase)
            if pos > 0:
                text = text[:pos]

        # Remove signatures using regex (after all other cleaning)
        sig_patterns = [
            r',?\s*(thanks\s*&?\s*regards|regards|thank you|best regards|warm regards|'
            r'dhanyavaad|jai hind|please close.*|kindly close.*|please do the needful)'
            r'[\s,.\w]*$',
            r'\.\s*\w+\s*\w*\s*$',  # trailing name like ". Sanjit Sahoo."
        ]
        for pat in sig_patterns:
            text = re.sub(pat, '', text, flags=re.IGNORECASE).strip()

        # Remove greetings at start
        text = re.sub(r'^(dear\s+\w+(\s+\w+)?\s*,?\s*)', '', text, flags=re.IGNORECASE).strip()
        text = re.sub(r'^(hi\s+\w+\s*,?\s*)', '', text, flags=re.IGNORECASE).strip()
        text = re.sub(r'^(hello\s+\w+\s*,?\s*)', '', text, flags=re.IGNORECASE).strip()
        text = re.sub(r'^/m[a\'a]+m\s*,?\s*', '', text, flags=re.IGNORECASE).strip()

        # Remove leading punctuation
        text = text.lstrip(',./;:').strip()

        text = re.sub(r'\s+', ' ', text).strip()
        while text and text[-1] in '.,;:':
            text = text[:-1].strip()
        if text and not text.endswith('.'):
            text = text + '.'
        if text:
            text = text[0].upper() + text[1:]

        return text if text else "Closure confirmed."

    # ── FIND COMPLAINT IN SHEET ──────────────────────────────────────────────

    def _find_complaint_row(self, ws, comp_no, prefix, bank_cfg):
        """
        Search the complaint column for a matching row.

        If comp_no has suffix (e.g. HDFC-062517071-CAMC), do exact match.
        If comp_no has no suffix (e.g. ICICI-0602161586), match prefix-digits
        part against cell value (ignoring the suffix in the cell).
        """
        complaint_col = bank_cfg["complaint_col"]
        last_row = ws.Cells(ws.Rows.Count, complaint_col).End(-4162).Row
        has_suffix = "-" in comp_no and comp_no.count("-") >= 2

        for r in range(2, last_row + 1):
            cell_val = str(ws.Cells(r, complaint_col).Value).strip()
            if not cell_val:
                continue

            cell_upper = cell_val.upper()
            comp_upper = comp_no.upper()

            if has_suffix:
                if cell_upper == comp_upper:
                    return r
            else:
                if cell_upper.startswith(comp_upper + "-") or cell_upper == comp_upper:
                    return r

        return 0

    # ── UPDATE EXCEL ──────────────────────────────────────────────────────────

    def process_closure(self, mail_item):
        subj = str(mail_item.Subject).strip()
        body = str(mail_item.Body).strip()
        recv = mail_item.ReceivedTime

        print(f"  [iMAINTAIN] Processing: {subj[:80]}")

        # Step 1: Must have closure keyword
        if not self.is_closure_email(subj, body):
            print(f"  [iMAINTAIN] No closure keyword found - skipping")
            write_to_log(SKIP_LOG, f"SKIP (no closure keyword): subj={subj[:80]}")
            return False

        # Step 2: Extract complaint number (with optional suffix)
        comp_no, prefix, suffix = self.extract_complaint_number(subj, body)
        if not comp_no:
            print(f"  [iMAINTAIN] No complaint number found - skipping")
            write_to_log(SKIP_LOG, f"SKIP (no comp no): subj={subj[:80]}")
            return False

        print(f"  [iMAINTAIN] Complaint number: {comp_no}")

        # Step 3: Skip internal/test complaint numbers
        for skip_prefix in CLOSURE_SKIP_PREFIXES:
            if prefix.startswith(skip_prefix.upper()):
                print(f"  [iMAINTAIN] Skipping internal prefix: {comp_no}")
                return False

        # Step 4: Look up bank config by prefix + suffix
        bank_cfg = self._lookup_bank(prefix, suffix)
        if not bank_cfg:
            print(f"  [iMAINTAIN] Unknown bank prefix '{prefix}' - skipping")
            write_to_log(SKIP_LOG, f"SKIP (unknown prefix): comp={comp_no} prefix={prefix}")
            return False

        sheet_name = bank_cfg["sheet"]
        print(f"  [iMAINTAIN] Bank: {prefix} -> Sheet: {sheet_name}")

        # Step 5: Find in Excel
        workbook_name = bank_cfg["workbook"]
        try:
            excel = win32com.client.GetActiveObject("Excel.Application")

            wb = None
            for w in excel.Workbooks:
                if workbook_name.lower() in w.Name.lower():
                    wb = w
                    break

            if wb is None:
                print(f"  [iMAINTAIN] Workbook '{workbook_name}' not open - skipping")
                return False

            ws = None
            for sheet in wb.Worksheets:
                if sheet.Name == sheet_name:
                    ws = sheet
                    break

            if ws is None:
                print(f"  [iMAINTAIN] Sheet '{sheet_name}' not found - skipping")
                write_to_log(SKIP_LOG, f"SKIP (sheet not found): comp={comp_no} sheet={sheet_name}")
                return False

            matched_row = self._find_complaint_row(ws, comp_no, prefix, bank_cfg)

            if matched_row == 0:
                print(f"  [iMAINTAIN] {comp_no} not found in '{sheet_name}' - skipping")
                write_to_log(SKIP_LOG, f"SKIP (not matched): comp={comp_no} sheet={sheet_name}")
                return False

            existing_status = str(ws.Cells(matched_row, bank_cfg["status_col"]).Value).strip().upper()
            if existing_status == "CLOSED":
                print(f"  [iMAINTAIN] {comp_no} already CLOSED - skipping")
                write_to_log(CLOSURE_LOG, f"ALREADY CLOSED: comp={comp_no} row={matched_row} sheet={sheet_name}")
                return False

            remark = self.extract_closure_remark(body)

            close_date = recv
            if hasattr(close_date, 'tzinfo') and close_date.tzinfo is not None:
                close_date = close_date.replace(tzinfo=None)

            ws.Cells(matched_row, bank_cfg["close_date_col"]).Value   = close_date
            ws.Cells(matched_row, bank_cfg["engineer_visit_col"]).Value = close_date
            ws.Cells(matched_row, bank_cfg["status_col"]).Value       = "CLOSED"
            ws.Cells(matched_row, bank_cfg["close_remark_col"]).Value = remark

            ws.Cells(matched_row, bank_cfg["close_date_col"]).NumberFormat = "dd-mmm-yyyy"
            ws.Cells(matched_row, bank_cfg["engineer_visit_col"]).NumberFormat = "dd-mmm-yyyy"

            wb.Save()

            try:
                mail_item.UnRead = False
            except:
                pass

            write_to_log(CLOSURE_LOG,
                f"CLOSED: comp={comp_no} | sheet={sheet_name} | row={matched_row} | "
                f"remark={remark[:80]}")
            print(f"  [iMAINTAIN] Closed {comp_no} in '{sheet_name}' row {matched_row}")
            return True

        except Exception as e:
            print(f"  [iMAINTAIN] Error: {e}")
            write_to_log(SKIP_LOG, f"ERROR: comp={comp_no} error={str(e)}")
            return False

    # ── MAIN LOOP ─────────────────────────────────────────────────────────────

    def run(self):
        bank_list = ", ".join(
            f"{p}({cfg['sheet']})" for p, cfg in sorted(BANK_CONFIG.items())
        )
        print("=" * 60)
        print("  iMaintain Closure Handler Started (Multi-Bank)")
        print("=" * 60)
        print(f"  Workbook (iMaintain) : {WORKBOOK_IMAINTAIN}")
        print(f"  Workbook (Other)     : {WORKBOOK_OTHER}")
        print(f"  Banks      : {len(BANK_CONFIG)} configured")
        print(f"  Backlog    : last {BACKLOG_HOURS} hours")
        print(f"  ID file    : {PROCESSED_IDS_FILE}")
        print(f"  Skip prefix: {CLOSURE_SKIP_PREFIXES}")
        print(f"  Polling every 15 seconds...")
        print("=" * 60 + "\n")

        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
            ns      = outlook.GetNamespace("MAPI")
            inbox   = ns.GetDefaultFolder(6)
        except Exception as e:
            print(f"  ERROR: Outlook not open. ({e})")
            return

        search_pattern = (
            r'\b(' + ALL_PREFIXES_REGEX + r')-'
            r'\d{7,12}(?:-(' + ALL_SUFFIXES_REGEX + r'))?\b'
        )

        while True:
            try:
                cutoff = datetime.now() - timedelta(hours=BACKLOG_HOURS)

                items = inbox.Items
                items.Sort("[ReceivedTime]", True)

                for i in range(1, 101):
                    try:
                        m = items.Item(i)
                    except:
                        break

                    if m.EntryID in self.processed_entry_ids:
                        continue

                    try:
                        received = m.ReceivedTime
                        if hasattr(received, 'tzinfo') and received.tzinfo is not None:
                            received = received.replace(tzinfo=None)
                        if received < cutoff:
                            self._mark_done(m.EntryID)
                            continue
                    except:
                        pass

                    subj = str(m.Subject).replace('\n', ' ').replace('\r', ' ')
                    body = str(m.Body) if hasattr(m, 'Body') else ""

                    # Only search subject for complaint number
                    has_comp_no = re.search(search_pattern, subj, re.IGNORECASE)

                    if has_comp_no:
                        print(f"Found bank email: {subj[:80]}")
                        self._mark_done(m.EntryID)
                        self.process_closure(m)
                    else:
                        self._mark_done(m.EntryID)

                time.sleep(15)

            except Exception as e:
                print(f"  Loop Error: {e}")
                time.sleep(5)


# ── ENTRY POINT ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    handler = IMaintainClosureHandler()
    handler.run()
