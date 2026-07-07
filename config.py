# ══════════════════════════════════════════════════════════════════════════════
# config.py — All constants, maps, column indexes, and keyword lists
# ══════════════════════════════════════════════════════════════════════════════
from datetime import date

# ── FILE / LOG PATHS ──────────────────────────────────────────────────────────
COMPLAINTS_WB        = "COMPLAINTSQ1.xlsm"
MASTERDATA_WB        = "MASTERDATA.xlsx"
PROCESSED_IDS_FILE   = "processed_ids.txt"
AUDIT_LOG            = "sent_emails_audit.txt"
SKIP_LOG             = "skipped_emails.txt"
CLOSURE_LOG          = "closure_audit.txt"
REMINDER_LOG         = "reminder_audit.txt"
REMINDER_SENT_FILE   = "reminders_sent.txt"
REMINDER_LAST_RUN_FILE = "reminder_last_run.txt"
DEFAULT_EMAIL_LOG    = "default_email_log.txt"

# ── RUNTIME SETTINGS ─────────────────────────────────────────────────────────
BACKLOG_HOURS        = 48
CLEANUP_DAYS         = 30
MAX_RETRIES          = 5
MY_EMAIL             = "ujjwal@angindia.in"

# ── CRITICAL SENDERS — emails from these senders are NEVER processed as complaints ─
CRITICAL_SENDERS = [
    "admin@angindia.in",
    "pulkit.punj@angindia.in",
    "kpsingh@angindia.in",
    "gopal@angindia.in",
]

# ── COLUMN MAPPING (1-based, matches Excel columns) ───────────────────────────
COL_COMPLAINT_NO     = 1    # Col A
COL_BANK_NAME        = 2    # Col B
COL_SOL_ID           = 3    # Col C
COL_STATE            = 4    # Col D
COL_CITY             = 5    # Col E
COL_ADDRESS          = 6    # Col F
COL_ZONAL_MANAGER    = 7    # Col G
COL_RECEIVED_DATE    = 8    # Col H
COL_NATURE_FAULT     = 9    # Col I
COL_TENTATIVE_DATE   = 10   # Col J
COL_ENGINEER_VISIT   = 11   # Col K
COL_CLOSE_DATE       = 14   # Col N
COL_STATUS           = 15   # Col O
COL_CLOSE_REMARK     = 16   # Col P
COL_SBI_SOL_BACKUP   = 18   # Col R
COL_EMAIL_SOURCE     = 19   # Col S — flag: "EMAIL" if SOL came from email not MasterData

# ── QUARTERLY FILE SETTINGS ───────────────────────────────────────────────────
import calendar

def get_quarter_wb_name() -> str:
    """Return the correct complaints workbook name for current quarter."""
    from datetime import datetime
    month = datetime.now().month
    if 4 <= month <= 6:   return "COMPLAINTSQ1.xlsm"
    if 7 <= month <= 9:   return "COMPLAINTSQ2.xlsm"
    if 10 <= month <= 12: return "COMPLAINTSQ3.xlsm"
    return "COMPLAINTSQ4.xlsm"  # Jan-Mar

QUARTER_WB_NAMES = ["COMPLAINTSQ1.xlsm", "COMPLAINTSQ2.xlsm",
                    "COMPLAINTSQ3.xlsm", "COMPLAINTSQ4.xlsm"]

# ── QUOTATION KEYWORDS ────────────────────────────────────────────────────────
QUOTATION_KEYWORDS = [
    "quotation", "quote", "boq", "rate list", "price list",
    "rates", "pricing", "cost estimate", "material cost"
]

# ── WRONG FORMAT REPLY TEMPLATE ───────────────────────────────────────────────
WRONG_FORMAT_REPLY = """Dear Sir/Ma'am,

Thank you for reaching out. We were unable to process your complaint as it does not contain the required details.

Kindly re-send the complaint with the following mandatory information:

  1. Bank Name
  2. SOL ID / Branch Code / ATM ID
  3. Branch Name
  4. State
  5. City / Address
  6. Nature of Fault / Current Issue

Without these details, we are unable to log and dispatch the complaint to the concerned service manager.

Please reply with the complete details at the earliest so we can take immediate action.

Thanks & Regards
Ujjwal Chaudhary
ANG India Ltd
6395900373"""

# ── ALL BANK PREFIXES ─────────────────────────────────────────────────────────
ALL_BANK_PREFIXES = [
    "IND", "SBI", "BOM", "ICICI", "IIFL", "DCB", "AU", "SSFB", "ESFB",
    "ITI", "JANA", "UCO", "HDFC", "KOTAK", "YES", "M&M", "IB", "USFB",
    "SHIVALIK", "SHIV", "IDFC", "SBM", "JCCB", "KFPL", "BBB", "UJJIVAN",
    "MF", "RUPEEK", "H&M", "ABS", "OXYZO", "LFPL", "AFPL", "MDFC", "BFPL"
]

# ── BANK PREFIX → CANONICAL NAME ─────────────────────────────────────────────
BANK_PREFIX_MAP = {
    "SBI":     "STATE BANK OF INDIA",
    "BOM":     "BANK OF MAHARASHTRA",
    "ICICI":   "ICICI BANK LTD.",
    "IIFL":    "IIFL FINANCE LIMITED",
    "DCB":     "DCB BANK",
    "KOTAK":   "KOTAK MAHINDRA BANK",
    "AU":      "AU SMALL FINANCE BANK LTD",
    "SSFB":    "SURYODAY SMALL FINANCE BANK LIMITED",
    "JANA":    "JANA SMALL FINANCE BANK",
    "UCO":     "UCO BANK",
    "HDFC":    "HDFC BANK LTD",
    "YES":     "YES BANK",
    "IND":     "INDUSIND BANK LTD.",
    "M&M":     "MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED",
    "IB":      "INDIAN BANK.",
    "ESFB":    "EQUITAS SMALL FINANCE BANK LIMITED",
    "ITI":     "ITI GOLD LOANS LTD",
    "UJJIVAN": "UJJIVAN SMALL FINANCE BANK LIMITED",
    "USFB":    "UNITY SMALL FINANCE BANK LTD.",
    "JCCB":    "THE JAMMU CENTRAL CO-OP BANK LTD.",
    "SHIVALIK": "SHIVALIK SMALL FINANCE BANK LTD.",
    "SHIV":    "KOTAK MAHINDRA BANK",
    "IDFC":    "IDFC FIRST BANK LIMITED (BRANCH)",
    "SBM":     "STATE BANK of MAURITIUS",
    "KFPL":    "KFPL",
    "BBB":     "BBB",
    "MF":      "MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED",
    "RUPEEK":  "RUPEEK FINTECH PVT LTD",
    "H&M":     "H&M JEWELLERS",
    "ABS":     "ABS",
    "OXYZO":   "OXYZO FINANCIAL SERVICES",
    "LFPL":    "LFPL",
    "AFPL":    "AFPL",
    "MDFC":    "MDFC",
    "BFPL":    "BAJAJ FINANCE PVT LTD",
}

# ── BANK CANONICAL → SHEET NAME ───────────────────────────────────────────────
BANK_SHEET_MAP = {
    "MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED": "M&M",
    "ICICI BANK LTD.":                               "ICICI",
    "KOTAK MAHINDRA BANK":                           "KOTAK & SHIV",
    "STATE BANK OF INDIA":                           "STATE BANK OF INDIA",
    "BANK OF MAHARASHTRA":                           "BANK OF MAHARASHTRA",
    "AU SMALL FINANCE BANK LTD":                     "AU",
    "DCB BANK":                                      "DCB",
    "IIFL FINANCE LIMITED":                          "IIFL",
    "SURYODAY SMALL FINANCE BANK LIMITED":           "SSFB",
    "JANA SMALL FINANCE BANK":                       "JANA",
    "UJJIVAN SMALL FINANCE BANK LIMITED":            "UJJIVAN",
    "INDUSIND BANK LTD.":                            "IND",
    "IDFC FIRST BANK (BRANCH)":                     "IDFC",
    "SHIVALIK SMALL FINANCE BANK LTD.":             "Pvt",
}

# ── CLOSURE PREFIX → SHEET MAP ────────────────────────────────────────────────
CLOSURE_PREFIX_SHEET_MAP = {
    "ICICI":   "ICICI",   "SBI":   "STATE BANK OF INDIA",
    "BOM":     "BANK OF MAHARASHTRA", "IND": "IND",
    "MF":      "M&M",     "SSFB":  "SSFB",
    "DCB":     "DCB",     "KOTAK": "KOTAK & SHIV",
    "SHIVALIK":"KOTAK & SHIV",
    "SHIVALIK":"KOTAK & SHIV",
    "SHIV":    "KOTAK & SHIV", "JANA": "JANA",
    "AU":      "AU",      "IIFL":  "IIFL",
    "UJJIV":   "UJJIVAN", "UJJIVAN": "UJJIVAN",
    "KOT":     "KOTAK & SHIV",
    "IB":      "Pvt",     "IDFC":  "IDFC",
    "USFB":    "Pvt",     "JCCB":  "Pvt",
    "ITI":     "Pvt",     "BBB":   "Pvt",
    "HDFC":    "Pvt",     "UCO":   "Pvt",
    "KFPL":    "Pvt",     "ESFB":  "Pvt",
    "PVT":     "Pvt",     "IDBI":  "Pvt",
    "BFPL":    "Pvt",     "BAJAJ": "Pvt",
    "YES":     "Pvt",     "SBM":   "Pvt",
    "RUPEEK":  "Pvt",     "OXYZO": "Pvt",
    "M&M":     "M&M",     "KOTAK & SHIV": "KOTAK & SHIV",
}

CLOSURE_SKIP_PREFIXES = ["UJJI", "UTK"]

# ── DISPATCH SHEET MAP ────────────────────────────────────────────────────────
DISPATCH_SHEET_MAP = {
    "SBI":     "STATE BANK OF INDIA",
    "ICICI":   "ICICI",
    "IND":     "IND",
    "BOM":     "BANK OF MAHARASHTRA",
    "M&M":     "M&M",
    "SSFB":    "SSFB",
    "IIFL":    "IIFL",
    "DCB":     "DCB",
    "JANA":    "JANA",
    "AU":      "AU",
    "HDFC":    "Pvt",
    "KOTAK":   "KOTAK & SHIV",
    "SHIVALIK":"KOTAK & SHIV",
    "SHIV":    "KOTAK & SHIV",
    "YES":     "Pvt",
    "UCO":     "Pvt",
    "ESFB":    "Pvt",
    "ITI":     "Pvt",
    "JCCB":    "Pvt",
    "USFB":    "Pvt",
    "KFPL":    "Pvt",
    "BBB":     "Pvt",
    "IB":      "Pvt",
    "SBM":     "Pvt",
    "MF":      "M&M",
    "RUPEEK":  "Pvt",
    "H&M":     "Pvt",
    "ABS":     "Pvt",
    "OXYZO":   "Pvt",
    "LFPL":    "Pvt",
    "AFPL":    "Pvt",
    "MDFC":    "Pvt",
    "BFPL":    "Pvt",
}

# ── ROUTING MAP ───────────────────────────────────────────────────────────────
ROUTING_MAP = {
    "PADAM":            (["padam@angindia.in"],              ["sanjeev.baliyan@ang-india.in"]),
    "SHAHNWAZ SAIFI":   (["shahnwaz.saifi@angindia.in"],     ["ram.saini@ang-india.in"]),
    "BANTI JARYAL":      (["banti.kumar@ang-india.in"],       ["sandeep.kumar@ang-india.in"]),
    "AJAY KUMAR VERMA": (["ajay.verma@ang-india.in"],        ["kolkata@angindia.in"]),
    "DHANVEER SINGH":   (["dhanveer.singh@ang-india.in"],    ["kolkata@angindia.in"]),
    "AKHILESH TIWARI":  (["kerala@ang-india.in"],            ["sandeep.kumar@ang-india.in"]),
    "ASHISH MALIK":     (["ashish.malik@ang-india.in"],      ["ram.saini@ang-india.in"]),
    "GAURAV CHAUDHARY": (["gaurav@ang-india.in"],            ["avnish.dwivedi@ang-india.in"]),
    "HARDEEPAN KUMAR":  (["hardeepan.kumar@ang-india.in"],   ["kaushal@ang-india.in"]),
    "JAINIK PANCHAL":   (["jainik.Panchal@ang-india.in"],   ["mumbai@angindia.in"]),
    "MOHD SHOQEEN":     (["south@angindia.in"],              ["sandeep.kumar@ang-india.in"]),
    "RAGHAV JHA":       (["raghav.jha@angindia.in"],         ["kaushal@ang-india.in"]),
    "RAJKUMAR SHARMA":  (["rajkumar@ang-india.in"],          ["avnish.dwivedi@ang-india.in"]),
    "SANDEEP SINGH":    (["singh.sandeep@ang-india.in"],     ["kolkata@angindia.in"]),
    "SATYADEV ARYA":    (["satyadev@ang-india.in"],          ["ram.saini@ang-india.in"]),
    "SHAILESH SINGH":   (["shailesh@angindia.in"],           ["ram.saini@ang-india.in", "ram.kishor@ang-india.in"]),
    "SONU KUMAR":       (["tamilnadu@ang-india.in"],         ["sandeep.kumar@ang-india.in"]),
    "SUNIL KASHYAP":    (["sunil.kashyap@ang-india.in"],     ["murtza.khan@ang-india.in", "shahrukh.angindia@gmail.com"]),
    "SUSHIL KUMAR":     (["sushil.kumar@ang-india.in"],      ["kolkata@angindia.in"]),
    "SWARUP SUR":       (["swarup.sur@ang-india.in"],         ["kolkata@angindia.in"]),
    "DEFAULT":          (["UJJWAL@ANGINDIA.IND"],         ["UJJWAL@ANGINDIA.IND"])
}

BANK_CC_MAP = {
    "STATE BANK OF INDIA":        ["vijay.singhal@ang-india.in"],
    "AU SMALL FINANCE BANK LTD":  ["ausfb.coordination@ang-india.in"],
    "BANK OF MAHARASHTRA":        ["coordinator11@ang-india.in"],
}

# ── KEYWORD LISTS ─────────────────────────────────────────────────────────────
JUNK_TOKENS = {
    "BRANCH","NAME","ID","THE","FOR","AND","NOT","THIS","YOUR","OUR","ANY",
    "ALL","NEW","OLD","ONE","TWO","SIR","KIND","DEAR","BANK","SITE","AREA",
    "DATE","TIME","FROM","WITH","HAVE","BEEN","THAT","WILL","ALSO","ONLY",
    "OVER","INTO","VERY","SUCH","EACH","BOTH","MANY","MORE","SOME","THAN"
}

FAULT_KEYWORDS = [
    "not working","not open","not increasing","offline","false alert",
    "false smoke","false panic","hanging","freezing","freeze","recording",
    "smoke","seismic","panic","pspb","dvr","nvr","hdd","poe","gsm",
    "two way","two-way","firmware","upgrade","cloud","network","internet",
    "link","door","shutter","vault","camera","sensor","pir","vd","zone",
    "hooter","face device","power","ups","battery","adaptor","adapter",
    "reboot","restart","format","down","issue","alert","cut","problem",
    "fault","error","cctv footage","footage","i4c","video req","data req",
    "request for footage","footage req"
]

CLOSURE_KEYWORDS = [
    "resolved","closed","close","issue resolved","engineer visited",
    "kindly close","please close","call may be closed","issue fixed",
    "engineer has visited","site issue resolved","call is resolved",
    "attended by engineer","visit completed","visit done","device replaced",
    "fault rectified","replacement done","problem solved","request to close",
    "call closed","work done","complaint closed","complaint resolved",
    "site is ok","issue has been resolved","problem has been resolved",
    "site is working","working fine","all ok","all okay","working properly",
    "no issue found","engineer checked","rectified","repaired","sorted",
    "fixed","job done","issue sorted","site ok","site normal",
    "kindly confirm and close","confirm and close","close the ticket",
    "please close the ticket","mark as closed","can be closed"
]

# ── BANK HOLIDAYS 2026 ────────────────────────────────────────────────────────
BANK_HOLIDAYS_2026 = {
    date(2026,1,26), date(2026,2,19), date(2026,3,17), date(2026,3,18),
    date(2026,3,30), date(2026,4,2),  date(2026,4,3),  date(2026,4,6),
    date(2026,4,10), date(2026,4,14), date(2026,5,1),  date(2026,5,9),
    date(2026,5,12), date(2026,6,8),  date(2026,7,5),  date(2026,8,15),
    date(2026,9,5),  date(2026,9,14), date(2026,10,2), date(2026,10,20),
    date(2026,10,28),date(2026,10,29),date(2026,11,5), date(2026,11,24),
    date(2026,12,25)
}

# ── COMPLAINT NUMBER SUFFIX PATTERN ──────────────────────────────────────────
ALL_COMP_SUFFIXES = r'(?:CMS|CAMC/CMS|CAMC|AMC|RENTAL|SERVICE|INS|MIS|IDFC)'

# ── MASTERDATA COLUMN: TYPE OF AMC (Col I = 9) ────────────────────────────────
COL_MASTER_AMC_TYPE = 9   # Column I in MasterData Sheet1

# Maps MasterData "TYPE OF AMC" cell value → complaint number suffix
AMC_SUFFIX_MAP = {
    "COMPREHENSIVE":     "CAMC",
    "NON COMPREHENSIVE": "AMC",
    "NON-COMPREHENSIVE": "AMC",
    "CMS/RENTAL":        "CMS",
    "CMS":               "CMS",
    "RENTAL":            "RENTAL",
    "AMC":               "AMC",
    "SERVICE":           "SERVICE",
    "INS":               "INS",
    "INSURANCE":         "INS",
    "MIS":               "MIS",
    "IDFC":              "IDFC",
    "CAMC/CMS":          "CAMC/CMS",
}
