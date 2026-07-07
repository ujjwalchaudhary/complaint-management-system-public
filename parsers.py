# ══════════════════════════════════════════════════════════════════════════════
# parsers.py — Email parsing: bank, SOL, fault, closure extraction
# ══════════════════════════════════════════════════════════════════════════════
import re

from config import (
    ALL_BANK_PREFIXES, BANK_PREFIX_MAP, FAULT_KEYWORDS,
    CLOSURE_KEYWORDS, ALL_COMP_SUFFIXES, JUNK_TOKENS
)
from utils import norm_bank, norm_sol, clean_token


# ── BANK EXTRACTION ───────────────────────────────────────────────────────────
def extract_bank(text: str) -> str:
    # Strip to top portion only — avoid extracting bank from quoted chain below
    top = text
    for marker in ["\nFrom:", "\r\nFrom:", "\nFrom :", "\r\nFrom :"]:
        pos = top.find(marker)
        if pos > 0:
            top = top[:pos]
            break

    up = top.upper()
    pat = r'\b(' + '|'.join(re.escape(p) for p in ALL_BANK_PREFIXES) + r')[_\-\s]+_?([A-Z0-9]+)'
    m = re.search(pat, up)
    if m:
        bank = BANK_PREFIX_MAP.get(m.group(1))
        if bank:
            return norm_bank(bank)

    if "YES BANK" in up or "YESBANK" in up:                                  return "YES BANK"
    if "MAHINDRA FINANCE" in up or "MAHINDRA & MAHINDRA" in up or "MAHINDRA BANK" in up:
        return "MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED"
    if "STATE BANK OF INDIA" in up or " SBI " in up:                         return "STATE BANK OF INDIA"
    if "KOTAK" in up:                                                         return "KOTAK MAHINDRA BANK"
    if "ICICI" in up:                                                         return "ICICI BANK LTD."
    if "UJJIVAN" in up:                                                       return "UJJIVAN SMALL FINANCE BANK LIMITED"
    if "INDIAN BANK" in up or " IB " in up or "IB_" in up:                   return "INDIAN BANK."
    if "INDUSIND" in up:                                                      return "INDUSIND BANK LTD."
    if ("IND" in up and "INDIA" not in up and "MAHINDRA" not in up and "INDIAN" not in up):
        return "INDUSIND BANK LTD."
    if "ITI GOLD" in up or "ITI_" in up:                                      return "ITI GOLD LOANS LTD"
    if "JCCB" in up:                                                          return "THE JAMMU CENTRAL CO-OP BANK LTD."
    if "USFB" in up or "UNITY SMALL" in up:                                   return "UNITY SMALL FINANCE BANK LTD."
    if "BANK OF MAHARASHTRA" in up or " BOM " in up:                          return "BANK OF MAHARASHTRA"
    if "EQUITAS" in up or "ESFB" in up:                                       return "EQUITAS SMALL FINANCE BANK LIMITED"
    if "AU SMALL" in up or "AU FINANCE" in up:                                return "AU SMALL FINANCE BANK LTD"
    if "IIFL" in up:                                                          return "IIFL FINANCE LIMITED"
    if "DCB" in up:                                                           return "DCB BANK"
    if "SURYODAY" in up or "SSFB" in up:                                      return "SURYODAY SMALL FINANCE BANK LIMITED"
    if "JANA" in up:                                                          return "JANA SMALL FINANCE BANK"
    if "HDFC" in up:                                                          return "HDFC BANK LTD"
    if "UCO BANK" in up or " UCO " in up:                                     return "UCO BANK"
    return ""


# ── SOL EXTRACTION ────────────────────────────────────────────────────────────
def extract_sol(text: str) -> str:
    up = text.upper()

    m = re.search(r'SOL[\s\-_]*ID\s*[\r\n]+\s*([A-Z0-9][A-Z0-9_\-]{1,15})', up)
    if m:
        parts = re.split(r'[_\-]', m.group(1))
        cleaned = clean_token(parts[-1] if len(parts) > 1 else m.group(1))
        if len(cleaned) >= 2 and cleaned not in JUNK_TOKENS:
            return norm_sol(cleaned)

    m = re.search(r'\bSOL[\s\-_]*ID[\s:]*\(*([A-Z0-9]{2,10})\)*', up)
    if m:
        c = clean_token(m.group(1))
        if len(c) >= 2 and c not in JUNK_TOKENS:
            return norm_sol(c)

    m = re.search(r'\bSOL[\s\-_:]*\(*([A-Z0-9]{2,10})\)*', up)
    if m:
        c = clean_token(m.group(1))
        if len(c) >= 2 and c not in JUNK_TOKENS:
            return norm_sol(c)

    pat = r'\b(' + '|'.join(re.escape(p) for p in ALL_BANK_PREFIXES) + r')[_\-\s]([A-Z0-9]{2,10})(?=[_\-\s]|$)'
    m = re.search(pat, up)
    if m:
        c = clean_token(m.group(2))
        # If token is a sub-type label (MFIG/MFIB/ASSET etc.), look for next numeric SOL
        # e.g. AU_MFIG_4129 → skip MFIG, return 4129
        sub_type_labels = {"MFIG", "MFIB", "ASSET", "BRANCH", "BR", "ATM", "HO", "RO", "ZO"}
        if c.upper() in sub_type_labels:
            rest = up[m.end():]
            nm = re.search(r'[_\-\s](\d{3,6})(?=[_\-\s]|$)', rest)
            if nm:
                return norm_sol(nm.group(1))
        elif len(c) >= 2 and c not in JUNK_TOKENS:
            return norm_sol(c)


    m = re.search(r'\b(\d{3,5})\b', up)
    if m:
        c = clean_token(m.group(1))
        if c not in ("2024", "2025", "2026"):
            return norm_sol(c)

    # BM-prefix format used by IIFL: BM9702, BM5999 etc.
    m = re.search(r'\b(BM\d{4,6})\b', up)
    if m:
        return norm_sol(m.group(1))

    return ""


# ── FAULT EXTRACTION ──────────────────────────────────────────────────────────
def extract_fault(text: str) -> str:
    up = text.upper()
    for pat in FAULT_KEYWORDS:
        pos = up.find(pat.upper())
        if pos < 0:
            continue
        start = 0
        walk = pos - 1
        while walk >= 1:
            c = up[walk]
            if c in '.?!\r\n':
                next_nonspace = up[walk + 1:walk + 3].strip()
                if c == '.' and next_nonspace[:1].isdigit():
                    walk -= 1
                    continue
                start = walk + 1
                break
            if walk > 1 and up[walk - 1:walk + 1] in [': ', '- ']:
                start = walk + 1
                break
            walk -= 1
        if pos - start > 80:
            start = pos - 20
        if start < 0:
            start = 0
        snippet = text[start: pos + len(pat) + 60]
        snippet = ' '.join(snippet.replace('\r\n', ' ').replace('\n', ' ').split())
        dot = snippet.find('.')
        while dot > 5:
            after = snippet[dot + 1:dot + 3].strip()
            if after[:1].isdigit():
                next_dot = snippet.find('.', dot + 1)
                if next_dot == -1:
                    break
                dot = next_dot
                continue
            snippet = snippet[:dot]
            break
        snippet = re.sub(r'\[\s*[A-Z0-9]+_[A-Z0-9_\s,]+\]', '', snippet)
        snippet = re.sub(r'\[\s*[A-Z0-9]+_[A-Z0-9_]+\s+', '', snippet)
        snippet = re.sub(r'^[A-Z]{2,6}[_\-][A-Z0-9\-]+\s+', '', snippet, flags=re.IGNORECASE)
        snippet = ' '.join(snippet.split()).strip()
        if len(snippet) > 3:
            return snippet
    return ""


# ── EMAIL CLASSIFICATION HELPERS ──────────────────────────────────────────────
def is_reply_or_forward(subj: str) -> bool:
    s = subj.lower().strip()
    return s.startswith(("re:", "fw:", "fwd:")) or "closure" in s or "closed" in s


def contains_complaint_number(text: str) -> bool:
    return bool(re.search(
        r'\b[A-Z0-9&]{2,6}-\d{6,12}-' + ALL_COMP_SUFFIXES + r'\b',
        text, re.IGNORECASE
    ))


def is_likely_complaint(text: str) -> bool:
    """Check if email is likely a complaint.

    Only checks the TOP portion (before quoted chain) to avoid false positives
    from 'complaint' or 'not working' appearing in quoted replies below.
    """
    # Strip to top portion only — stop at "From:" which marks quoted chain
    top = text
    for marker in ["\nFrom:", "\r\nFrom:", "\nFrom :", "\r\nFrom :"]:
        pos = top.find(marker)
        if pos > 0:
            top = top[:pos]
            break

    tl = top.lower()
    return any(kw in tl for kw in [
        "arrange engineer", "kindly arrange", "arrange an engineer", "please arrange",
        "arrange for an engineer", "kindly arrange for an engineer",
        "arrange on priority", "engineer on priority",
        "router offline", "panel offline", "camera offline", "internet down", "link down",
        "atm down", "hdd not working", "two way not working", "false alert",
        "panic false alert", "seismic", "vd false", "hooter", "panic", "engineer",
        "log the complaint", "complaint", "site offline", "site is offline", "not working",
        "zone open", "zone open issue", "offline issue", "cameras not open",
        "physical inspection", "site issue", "panel issue", "dvr not", "nvr not"
    ])


def is_closure_email(subj: str, body: str) -> bool:
    combined = (subj + " " + body).lower()
    return any(kw in combined for kw in CLOSURE_KEYWORDS)


def extract_complaint_number(subj: str, body: str):
    suf = r'CMS|CAMC|AMC|RENTAL|SERVICE|INS|MIS|IDFC'
    pattern = r'\b([A-Z0-9&]{1,6})-(\d{6,12})-(' + suf + r')(?:/(' + suf + r'))?\b'
    for text in [subj, body]:
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            prefix = m.group(1).upper()
            digits = m.group(2)
            suffix = m.group(3).upper()
            slash  = m.group(4)
            comp   = f"{prefix}-{digits}-{suffix}"
            if slash:
                comp += f"/{slash.upper()}"
            return comp
    return None


def strip_quoted_and_disclaimer(text: str) -> str:
    """Return only the top portion of email body, before any quoted chain or disclaimer."""
    if not text:
        return text
    cut_patterns = [
        r'\r?\nFrom:\s', r'\r?\n-{2,}\s*Original Message\s*-{2,}',
        r'\r?\nSent:\s', r'\r?\nOn .{0,80} wrote:',
    ]
    earliest = len(text)
    for pat in cut_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m and m.start() < earliest:
            earliest = m.start()
    top = text[:earliest]

    disclaimer_pat = re.compile(
        r'(this (e-?mail|message)[^.\r\n]{0,200}(confidential|intended)[^.\r\n]*\.?)'
        r'|(if you (have )?received this[^.\r\n]{0,200}\.?)'
        r'|(disclaimer[^.\r\n]{0,200}\.?)',
        re.IGNORECASE
    )
    top = disclaimer_pat.sub('', top)
    return top


def extract_closure_remark(body: str) -> str:
    text = body
    for marker in ["\nfrom:", "\r\nfrom:", "-----original message-----", "\nsent:",
                   "\r\nsent:", "________________________________"]:
        pos = text.lower().find(marker)
        if pos > 0:
            text = text[:pos]

    max_pos = 0
    for phrase in ["please close the call", "kindly close the call", "call may be closed",
                   "request to close", "close the call", "kindly close", "please close",
                   "close the ticket"]:
        pos = text.lower().find(phrase)
        if pos > 0:
            end = pos + len(phrase) + 5
            if end > max_pos:
                max_pos = end
    if max_pos > 0:
        text = text[:max_pos]

    text = re.sub(r'https?://\S+', '', text)
    for phrase in ["this email and any attachments", "confidential and intended", "from the desk of"]:
        pos = text.lower().find(phrase)
        if pos > 0:
            text = text[:pos]

    lines = text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    clean = []
    for line in lines:
        line = line.strip()
        if not line or "@" in line or "http" in line.lower():
            continue
        if "+91" in line or "mobile:" in line.lower():
            continue
        if sum(1 for c in line if c.isdigit()) >= 10:
            continue
        lower = line.lower()
        if len(line) < 40 and any(w in lower for w in ["manager", "engineer", "coordinator", "desk of", "office"]):
            if "issue" not in lower and "resolved" not in lower:
                continue
        clean.append(line)

    text = " ".join(clean).strip()
    for g in ["dear sir,", "dear sir", "dear team,", "dear team"]:
        if text.lower().startswith(g):
            text = text[len(g):].strip()
            break
    text = re.sub(r'\s+', ' ', text).strip()
    while text and text[-1] in '.,':
        text = text[:-1].strip()
    if text and not text.endswith('.'):
        text += '.'
    if text:
        text = text[0].upper() + text[1:]
    return text or "Closure confirmed."



# ── TABLE FORMAT SOL EXTRACTION ───────────────────────────────────────────────
def extract_sol_from_table(body: str) -> str:
    """Extract SOL/Panel ID from table-format complaint emails.

    Handles emails like Ashish Yadav SBI format where data is in a table:
        Panel ID   | 2379
        ATM 1 ID   | S1BW000096012
        SOL ID     | B-1632

    Priority: SOL ID > Panel ID
    """
    if not body:
        return ""

    lines = body.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    sol_val   = ""
    panel_val = ""

    for i, line in enumerate(lines):
        stripped = line.strip()
        upper    = stripped.upper()

        # Inline table: "SOL ID | 1632" or "SOL ID : 1632"
        m = re.match(r'SOL\s*(?:ID)?\s*[|:]\s*(.+)', upper)
        if m:
            val = norm_sol(re.sub(r'^[B\-]+', '', m.group(1).strip()))
            if val and len(val) <= 10 and val not in JUNK_TOKENS:
                sol_val = val
                continue

        m = re.match(r'PANEL\s*ID\s*[|:]\s*(.+)', upper)
        if m:
            val = norm_sol(m.group(1).strip())
            if val and val.isdigit() and len(val) <= 6:
                panel_val = val
                continue

        # Two-line table: label on one line, value on next line
        if upper in ("SOL ID", "SOL", "PANEL ID"):
            if i + 1 < len(lines):
                next_val = lines[i + 1].strip()
                next_val = re.sub(r'^[B\-]+', '', next_val).strip()
                nv = norm_sol(next_val)
                if nv and len(nv) <= 10 and nv not in JUNK_TOKENS:
                    if upper == "PANEL ID":
                        panel_val = nv
                    else:
                        sol_val = nv

    return sol_val or panel_val


# ── STATE CODE → FULL STATE NAME ─────────────────────────────────────────────
STATE_CODE_MAP = {
    "MH": "MAHARASHTRA",   "GJ": "GUJARAT",       "RJ": "RAJASTHAN",
    "UP": "UTTAR PRADESH", "MP": "MADHYA PRADESH", "DL": "DELHI",
    "KA": "KARNATAKA",     "TN": "TAMIL NADU",     "KL": "KERALA",
    "WB": "WEST BENGAL",   "HR": "HARYANA",        "PB": "PUNJAB",
    "BR": "BIHAR",         "JH": "JHARKHAND",      "OR": "ODISHA",
    "AS": "ASSAM",         "HP": "HIMACHAL PRADESH","UK": "UTTARAKHAND",
    "JK": "JAMMU & KASHMIR","CH": "CHANDIGARH",    "GA": "GOA",
    "CG": "CHHATTISGARH",  "AP": "ANDHRA PRADESH", "TS": "TELANGANA",
    "NL": "NAGALAND",      "MN": "MANIPUR",        "TR": "TRIPURA",
    "SK": "SIKKIM",        "MZ": "MIZORAM",        "AR": "ARUNACHAL PRADESH",
    "ML": "MEGHALAYA",
    "KTK": "KARNATAKA",   # alternate code used in branch names
    "TG":  "TELANGANA",
    "TL":  "TELANGANA",
    "CH":  "CHANDIGARH",
    "CHHATISGARH": "CHHATTISGARH",
}

def _decode_state_from_branch(branch_name: str) -> str:
    """Extract state from branch name suffix e.g. ESFB_9027_DAUND_MH → MAHARASHTRA."""
    if not branch_name:
        return ""
    parts = branch_name.strip().upper().split("_")
    # Last part is usually state code: ESFB_9027_DAUND_MH → MH
    for part in reversed(parts):
        p = part.strip()
        if p in STATE_CODE_MAP:
            return STATE_CODE_MAP[p]
    return ""

def _decode_city_from_branch(branch_name: str) -> str:
    """Extract city from branch name.

    Handles formats:
      ESFB_9027_DAUND_MH              → DAUND
      KOTAK_8002_427_BANASHANKARI_KTK → BANASHANKARI  (skip numeric tokens)
      SBI_60096_GRAIN_MARKET_GJ       → GRAIN MARKET
    """
    if not branch_name:
        return ""
    parts = branch_name.strip().split("_")
    if len(parts) < 3:
        return ""

    last = parts[-1].strip().upper()
    # Remove bank prefix (parts[0]), numeric SOL (parts[1] if digit),
    # any extra numeric tokens (e.g. 427), and state suffix
    start = 1
    if parts[1].isdigit():
        start = 2

    if last in STATE_CODE_MAP:
        # Filter out pure numeric parts between start and -1
        city_parts = [p for p in parts[start:-1] if not p.isdigit()]
        city = " ".join(city_parts).strip()
        if city:
            return city
    return ""



_KNOWN_STATES = {
    "MAHARASHTRA", "GUJARAT", "RAJASTHAN", "UTTAR PRADESH", "MADHYA PRADESH",
    "DELHI", "KARNATAKA", "TAMIL NADU", "KERALA", "WEST BENGAL", "HARYANA",
    "PUNJAB", "BIHAR", "JHARKHAND", "ODISHA", "ASSAM", "HIMACHAL PRADESH",
    "UTTARAKHAND", "JAMMU & KASHMIR", "CHANDIGARH", "GOA", "CHHATTISGARH",
    "ANDHRA PRADESH", "TELANGANA", "NAGALAND", "MANIPUR", "TRIPURA", "SIKKIM",
    "MIZORAM", "ARUNACHAL PRADESH", "MEGHALAYA", "ANDAMAN AND NICOBAR",
    "LAKSHADWEEP", "PUDUCHERRY", "LADAKH", "DADRA AND NAGAR HAVELI",
}

# ── FIELD EXTRACTOR FROM EMAIL BODY TABLE ────────────────────────────────────
def _extract_field_from_body(body: str, field_names: list) -> str:
    """Extract city/state/address from email body.

    Handles:
    1. Labelled inline:  State | GUJARAT
    2. Two-line format:  State\nGUJARAT
    3. Tab-separated unlabelled rows: 9027\tESFB_9027_DAUND_MH\tAddress...
       (format used by many ANG engineers — SOL tab BRANCH_NAME tab ADDRESS)
    """
    if not body:
        return ""

    lines = body.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    is_address = any(f in ["address", "addr"] for f in field_names)
    is_state   = any(f == "state" for f in field_names)
    is_city    = any(f in ["city", "location"] for f in field_names)

    for i, line in enumerate(lines):
        stripped = line.strip()
        lower    = stripped.lower()

        for fn in field_names:
            # Format 1: inline label "State | GUJARAT" or "State: GUJARAT"
            m = re.match(rf'{re.escape(fn)}\s*[|:]\s*(.+)', lower)
            if m:
                val = stripped.split('|' if '|' in stripped else ':', 1)[-1].strip()
                if val and len(val) < 150:
                    return val

            # Format 2: two-line "State\nGUJARAT"
            if lower.strip() in (fn.lower(), fn.lower() + ':'):
                if i + 1 < len(lines):
                    val = lines[i + 1].strip()
                    if val and len(val) < 150 and val.lower() not in field_names:
                        return val

        # Format 3: tab-separated unlabelled row
        # Pattern: SOL_ID\tBRANCH_NAME\tADDRESS  (2+ tabs = data row)
        if "\t" in stripped:
            parts = [p.strip() for p in stripped.split("\t") if p.strip()]
            if len(parts) >= 2:
                # Identify which part is branch name (contains underscore pattern)
                branch_part = ""
                address_part = ""
                for p in parts:
                    if re.match(r"[A-Z]{2,6}_\d+_", p.upper()):
                        branch_part = p
                    elif len(p) > 20 and not p.isdigit():
                        address_part = p

                if is_address and address_part:
                    return address_part
                if is_state:
                    # Try direct state column value first (clean it up)
                    for p in parts:
                        p_clean = re.sub(r'[^A-Z\s]', '', p.upper()).strip()
                        p_clean = re.sub(r'H$', '', p_clean).strip()  # fix KARNATAKAH→KARNATAKA
                        if p_clean in _KNOWN_STATES:
                            return p_clean.title()
                    # Fallback: decode from branch name
                    if branch_part:
                        state = _decode_state_from_branch(branch_part)
                        if state:
                            return state
                if is_city and branch_part:
                    city = _decode_city_from_branch(branch_part)
                    if city:
                        return city

    return ""
