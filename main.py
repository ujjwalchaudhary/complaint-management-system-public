# ══════════════════════════════════════════════════════════════════════════════
# main.py — ANGComplaintSystem: orchestrator class + main polling loop
# RUN THIS FILE:  python main.py
# ══════════════════════════════════════════════════════════════════════════════
import re
import sys
import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
import time
import win32com.client
from datetime import datetime, timedelta, date

from config import (
    COMPLAINTS_WB, PROCESSED_IDS_FILE, AUDIT_LOG, SKIP_LOG,
    CLOSURE_LOG, REMINDER_LOG, REMINDER_SENT_FILE, REMINDER_LAST_RUN_FILE,
    DEFAULT_EMAIL_LOG, QUOTATION_KEYWORDS, WRONG_FORMAT_REPLY, QUARTER_WB_NAMES,
    BACKLOG_HOURS, CLEANUP_DAYS, MAX_RETRIES, MY_EMAIL,
    CRITICAL_SENDERS,
    COL_COMPLAINT_NO, COL_BANK_NAME, COL_SOL_ID, COL_STATE, COL_CITY,
    COL_ADDRESS, COL_ZONAL_MANAGER, COL_RECEIVED_DATE, COL_NATURE_FAULT,
    COL_TENTATIVE_DATE, COL_CLOSE_DATE, COL_STATUS,
    CLOSURE_PREFIX_SHEET_MAP, CLOSURE_SKIP_PREFIXES,
    DISPATCH_SHEET_MAP, BANK_PREFIX_MAP, ALL_BANK_PREFIXES,
    ROUTING_MAP, BANK_CC_MAP,
)
from utils import write_to_log, norm_sol, norm_bank, strip_tz
from parsers import (
    extract_bank, extract_sol, extract_fault, is_reply_or_forward,
    contains_complaint_number, is_likely_complaint,
    strip_quoted_and_disclaimer, extract_complaint_number,
    extract_sol_from_table, _extract_field_from_body
)
from llm_client import extract_closure_info
from excel_ops import (
    get_excel, find_wb, find_sheet, init_master_cache,
    write_complaint, write_complaint_from_email,
    apply_closure, apply_quotation_closure, get_excel_data,
    check_and_create_new_quarter, get_quarter_wb_name,
    find_open_complaint
)
import db_ops as db


class ANGComplaintSystem:

    REMINDER_MIN_DAYS_OVERDUE = 3    # only remind if TAT breached by 3+ days
    REMINDER_DAILY_CAP        = 30   # max reminders sent per day across all banks
    REMINDER_COOLDOWN_DAYS    = 5    # don't re-remind same complaint within 5 days

    def __init__(self):
        self.processed_entry_ids  = self._load_processed_ids()
        self.retry_counts         = {}
        self.closure_retry_counts = {}
        self.pending_dispatch     = {}
        self.dispatched_entry_ids = set()
        self.reminder_last_run    = self._load_reminder_last_run()

        # Master cache state dict (populated by excel_ops.init_master_cache)
        self.cache = {
            "dict_sol_bank":    {},
            "dict_sol_only":    {},
            "dict_sol_to_bank": {},
            "cache_loaded":     False,
            "master_wb_name":   "",
        }
        print(f"  Loaded {len(self.processed_entry_ids)} already-processed IDs.")

    # ── PROCESSED IDS ─────────────────────────────────────────────────────────
    def _load_processed_ids(self):
        ids = set()
        if not __import__('os').path.exists(PROCESSED_IDS_FILE):
            return ids
        cutoff = (datetime.now() - timedelta(days=CLEANUP_DAYS)).date()
        kept = []
        try:
            with open(PROCESSED_IDS_FILE, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    parts = line.split("|")
                    if len(parts) == 2:
                        eid, ds = parts
                        try:
                            if datetime.strptime(ds, "%Y-%m-%d").date() >= cutoff:
                                ids.add(eid)
                                kept.append(line)
                        except:
                            ids.add(eid)
                            kept.append(line)
                    else:
                        ids.add(line)
                        kept.append(line)
            with open(PROCESSED_IDS_FILE, "w", encoding="utf-8") as f:
                f.write("\n".join(kept) + "\n" if kept else "")
        except Exception as e:
            print(f"  Warning loading IDs: {e}")
        return ids

    def _save_id(self, entry_id):
        today = datetime.now().strftime("%Y-%m-%d")
        try:
            with open(PROCESSED_IDS_FILE, "a", encoding="utf-8") as f:
                f.write(f"{entry_id}|{today}\n")
        except:
            pass
        db.mark_processed(entry_id)

    def _mark_done(self, entry_id):
        self.processed_entry_ids.add(entry_id)
        self._save_id(entry_id)
        self.retry_counts.pop(entry_id, None)
        self.closure_retry_counts.pop(entry_id, None)

    def _increment_retry(self, entry_id, subj, bank, sol, reason):
        count = self.retry_counts.get(entry_id, 0) + 1
        self.retry_counts[entry_id] = count
        if count >= MAX_RETRIES:
            print(f"  Max retries ({MAX_RETRIES}) reached. Skipping: {reason}")
            write_to_log(SKIP_LOG, f"MAX RETRIES: bank={bank} sol={sol} reason={reason} subj={subj}")
            self._mark_done(entry_id)
            return False
        print(f"  Retry {count}/{MAX_RETRIES} ({reason})")
        return True

    # ── SMTP HELPER ───────────────────────────────────────────────────────────
    def get_smtp(self, item):
        try:
            smtp = item.SenderEmailAddress
            if smtp and "@" in smtp:
                return smtp
        except:
            pass
        try:
            pa   = item.PropertyAccessor
            smtp = pa.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001E")
            if smtp and "@" in smtp:
                return smtp
        except:
            pass
        return ""



    # ── FUNCTION 3 — Wrong format auto-reply ──────────────────────────────────
    def send_wrong_format_reply(self, mail_item):
        """Reply to sender + CC when complaint has no SOL ID found."""
        try:
            reply = mail_item.ReplyAll()
            reply.Subject = f"RE: {mail_item.Subject} — Please Raise Complaint in Correct Format"
            reply.HTMLBody = f"""
            <div style="font-family:Calibri,sans-serif;font-size:11pt;">
            <p>{WRONG_FORMAT_REPLY.replace(chr(10), '<br>')}</p>
            </div>""" + mail_item.HTMLBody
            reply.Send()
            write_to_log(AUDIT_LOG,
                f"WRONG FORMAT REPLY SENT: subj={mail_item.Subject[:80]}")
            print(f"  [WRONG FORMAT] Auto-reply sent: {mail_item.Subject[:60]}")
            return True
        except Exception as e:
            write_to_log(SKIP_LOG, f"WRONG FORMAT REPLY ERROR: {e} subj={mail_item.Subject[:60]}")
            return False

    # ── FUNCTION 4 — Quotation email processing ───────────────────────────────
    def process_quotation(self, mail_item):
        """Detect quotation email and close matching complaint row."""
        try:
            subj = str(mail_item.Subject).strip()
            body = str(mail_item.Body).strip()
            recv = strip_tz(mail_item.ReceivedTime)

            combined = (subj + " " + body).lower()
            if not any(kw in combined for kw in QUOTATION_KEYWORDS):
                return False

            # Quotation email must have complaint number in subject
            comp_no = extract_complaint_number(subj, "")
            if not comp_no:
                write_to_log(SKIP_LOG,
                    f"QUOTATION SKIP (no comp no in subject): {subj[:80]}")
                return False

            result = apply_quotation_closure(comp_no, recv)
            if result:
                write_to_log(CLOSURE_LOG,
                    f"QUOTATION CLOSED: comp={comp_no} subj={subj[:80]}")
                try: mail_item.UnRead = False
                except: pass
            return result
        except Exception as e:
            write_to_log(SKIP_LOG, f"QUOTATION ERROR: {e}")
            return False

    # ── CLOSURE PROCESSING ────────────────────────────────────────────────────
    def process_closure(self, mail_item, prefetched_comp_no=None, prefetched_remark=None):
        try:
            subj = str(mail_item.Subject).strip()
            body = str(mail_item.Body).strip()
            recv = strip_tz(mail_item.ReceivedTime)
        except:
            return "retry"

        if prefetched_comp_no is not None:
            comp_no = prefetched_comp_no
            remark  = prefetched_remark or "Closure confirmed."
        else:
            _, comp_no, remark = extract_closure_info(subj, body)

        # ── comp=None: closure detected but no complaint number in email ──────
        if not comp_no:
            write_to_log(SKIP_LOG,
                f"CLOSURE SKIP (no comp no in email): subj={subj[:80]}")
            return "no_comp"

        print(f"  [CLOSURE] Processing: {comp_no}")
        prefix = comp_no.split('-')[0].upper()

        for sp in CLOSURE_SKIP_PREFIXES:
            if prefix == sp.upper():
                return "skip"

        sheet_name = CLOSURE_PREFIX_SHEET_MAP.get(prefix)
        if not sheet_name:
            write_to_log(SKIP_LOG,
                f"CLOSURE SKIP (prefix '{prefix}' not in map — add to CLOSURE_PREFIX_SHEET_MAP): comp={comp_no}")
            return "skip"

        try:
            excel    = get_excel()
            if not excel:
                return "retry"

            matched_row = 0
            matched_ws  = None
            matched_wb  = None
            cp_base = comp_no.upper().split('/')[0].strip()

            for qname in QUARTER_WB_NAMES:
                wb_compl = find_wb(excel, qname)
                if not wb_compl:
                    continue
                ws = find_sheet(wb_compl, sheet_name)
                if not ws:
                    continue

                last_row  = ws.Cells(ws.Rows.Count, COL_COMPLAINT_NO).End(-4162).Row
                comp_vals = ws.Range(ws.Cells(1, COL_COMPLAINT_NO), ws.Cells(last_row, COL_COMPLAINT_NO)).Value

                for r in range(1, last_row):
                    cv = str(comp_vals[r][0]).strip()
                    if not cv or cv in ("None", "0", ""):
                        continue
                    cv_base = cv.upper().split('/')[0].strip()
                    if cv.upper() == comp_no.upper() or cv_base == cp_base or cp_base in cv.upper() or cv_base in comp_no.upper():
                        matched_row = r + 1
                        matched_ws = ws
                        matched_wb = wb_compl
                        break

                if matched_row > 0:
                    break

            if matched_row == 0:
                write_to_log(SKIP_LOG,
                    f"CLOSURE SKIP (not matched in any quarter): comp={comp_no}")
                return "skip"

            existing = str(matched_ws.Cells(matched_row, COL_STATUS).Value).strip().upper()
            if existing == "CLOSED":
                write_to_log(CLOSURE_LOG, f"ALREADY CLOSED: comp={comp_no} row={matched_row}")
                return "done"

            apply_closure(matched_ws, matched_row, recv, remark)
            matched_wb.Save()
            write_to_log(CLOSURE_LOG,
                f"CLOSED: comp={comp_no} | sheet={sheet_name} | row={matched_row} | remark={remark[:80]}")
            print(f"  [CLOSURE] Closed {comp_no} in '{sheet_name}' row {matched_row}")
            return "done"

        except Exception as e:
            print(f"  [CLOSURE] operational failure: {e}")
            return "retry"


    # ── DISPATCH EMAIL ────────────────────────────────────────────────────────
    def send_dispatch(self, entry_id, bank_prefix, sol_from_subject):
        if entry_id in self.dispatched_entry_ids:
            return True
        try:
            d = get_excel_data(bank_prefix, sol_from_subject, DISPATCH_SHEET_MAP, BACKLOG_HOURS)
            if not d or not isinstance(d, dict) or d.get("status") == "incomplete":
                return False

            outlook   = win32com.client.GetActiveObject("Outlook.Application")
            ns        = outlook.GetNamespace("MAPI")
            mail_item = ns.GetItemFromID(entry_id)

            mgr      = d['manager']
            to_list, mgr_ccs = ROUTING_MAP.get(mgr, ROUTING_MAP["DEFAULT"])
            bank_ccs = BANK_CC_MAP.get(d['bank'], [])
            if not to_list:
                return False

            reply        = mail_item.ReplyAll()
            sender_email = self.get_smtp(mail_item)

            final_ccs = set(mgr_ccs)
            final_ccs.update(bank_ccs)
            if sender_email:
                final_ccs.add(sender_email)
            for r in mail_item.Recipients:
                try:
                    ae    = r.AddressEntry
                    email = ae.GetExchangeUser().PrimarySmtpAddress if ae.Type == "EX" else ae.Address
                    if email:
                        final_ccs.add(email)
                except:
                    pass
            final_ccs = {x for x in final_ccs if x.lower() != MY_EMAIL.lower()}

            reply.To      = "; ".join(to_list)
            reply.CC      = "; ".join(list(final_ccs))
            reply.Subject = f"{mail_item.Subject}    {d['comp_no']}"

            fmt   = lambda v: v.strftime("%d-%b-%y")  if hasattr(v, 'strftime') else str(v)
            fmt_f = lambda v: v.strftime("%d-%b-%Y") if hasattr(v, 'strftime') else str(v)
            sol_d = str(d['sol']).replace('.0', '')
            st    = mail_item.ReceivedTime.strftime("%d %B %Y %H:%M")

            header = (f"<br><div style='border:none;border-top:solid #B5C4DF 1.0pt;"
                      f"padding:3.0pt 0in 0in 0in'>"
                      f"<p style=\"font-family:'Segoe UI',sans-serif;font-size:10pt;\">"
                      f"<b>From:</b> {mail_item.SenderName} [{sender_email}]<br>"
                      f"<b>Sent:</b> {st}<br><b>To:</b> {mail_item.To}<br>"
                      f"<b>Cc:</b> {mail_item.CC}<br>"
                      f"<b>Subject:</b> {mail_item.Subject}</p></div><br>")

            reply.HTMLBody = f"""
            <div style="font-family:Calibri,sans-serif;font-size:11pt;">
            <p>Dear Sir,</p><p>We have logged a complaint for the below mention problem.</p>
            <p>Your complaint No. is &ndash; <b>{d['comp_no']}</b></p>
            <table border="1" style="border-collapse:collapse;width:100%;text-align:center;border:1px solid #999;">
            <tr style="background-color:#e2efda;font-weight:bold;">
            <td style="padding:5px;">Complaint No.</td><td>Branch</td><td>Sol.Id/ATM ID</td>
            <td>State</td><td>City</td><td>Address</td><td>Manager</td>
            <td>Received Date</td><td>Fault</td><td>Tentative</td></tr>
            <tr><td style="padding:5px;">{d['comp_no']}</td><td>{d['bank']}</td>
            <td>{sol_d}</td><td>{d['state']}</td><td>{d['city']}</td>
            <td>{d['address']}</td><td>{d['manager']}</td>
            <td>{fmt(d['received_date'])}</td><td>{d['fault']}</td>
            <td>{fmt_f(d['tentative'])}</td></tr></table><br>
            <p>Thanks & Regards<br><b>Ujjwal Chaudhary</b><br>6395900373</p>
            </div>""" + header + mail_item.HTMLBody

            # Capture recipients before Send() invalidates COM reference
            final_to = reply.To
            final_cc = reply.CC
            is_default = "complaints@angindia.in" in str(final_to).lower()

            try:
                reply.Send()
            except Exception as se:
                err = str(se)
                if not any(c in err for c in ["-2147221238", "-2147352567", "moved or deleted"]):
                    write_to_log(SKIP_LOG, f"SEND FAULT EXCEPT: {err}")
                    return False

            # Lock dispatch before any further COM access
            self.dispatched_entry_ids.add(entry_id)

            write_to_log(AUDIT_LOG, f"SENT: {d['comp_no']} | To:{final_to} | CC:{final_cc}")
            if is_default:
                write_to_log(DEFAULT_EMAIL_LOG,
                    f"DEFAULT: {d['comp_no']} | Bank:{d['bank']} | SOL:{d['sol']} | Manager:{d['manager']} | To:{final_to}")
            print(f"  ✓ Sent {d.get('comp_no','?')}")
            return True
        except Exception as e:
            write_to_log(SKIP_LOG, f"SEND CONTROL CRITICAL EXCEPTION: {e}")
            print(f"  Send Error: {e}")
            return False

    # ── DUPLICATE REMINDER DISPATCH ───────────────────────────────────────────
    def _send_duplicate_reminder(self, mail_item, existing, entry_id):
        """Send a dispatch using the OLD complaint number when a duplicate email arrives.

        The new complaint is NOT logged in Excel. Instead, we remind the manager
        about the existing open complaint.
        """
        try:
            outlook   = win32com.client.GetActiveObject("Outlook.Application")
            ns        = outlook.GetNamespace("MAPI")

            mgr       = existing['manager'].upper().strip()
            to_list, mgr_ccs = ROUTING_MAP.get(mgr, ROUTING_MAP["DEFAULT"])
            bank_ccs  = BANK_CC_MAP.get(existing['bank'], [])
            if not to_list:
                return False

            reply        = mail_item.ReplyAll()
            sender_email = self.get_smtp(mail_item)

            final_ccs = set(mgr_ccs)
            final_ccs.update(bank_ccs)
            if sender_email:
                final_ccs.add(sender_email)
            for r in mail_item.Recipients:
                try:
                    ae    = r.AddressEntry
                    email = ae.GetExchangeUser().PrimarySmtpAddress if ae.Type == "EX" else ae.Address
                    if email:
                        final_ccs.add(email)
                except:
                    pass
            final_ccs = {x for x in final_ccs if x.lower() != MY_EMAIL.lower()}

            reply.To      = "; ".join(to_list)
            reply.CC      = "; ".join(list(final_ccs))
            reply.Subject = f"{mail_item.Subject}    {existing['comp_no']}"

            fmt   = lambda v: v.strftime("%d-%b-%y")  if hasattr(v, 'strftime') else str(v)
            fmt_f = lambda v: v.strftime("%d-%b-%Y") if hasattr(v, 'strftime') else str(v)
            sol_d = str(existing['sol']).replace('.0', '')
            st    = mail_item.ReceivedTime.strftime("%d %B %Y %H:%M")

            header = (f"<br><div style='border:none;border-top:solid #B5C4DF 1.0pt;"
                      f"padding:3.0pt 0in 0in 0in'>"
                      f"<p style=\"font-family:'Segoe UI',sans-serif;font-size:10pt;\">"
                      f"<b>From:</b> {mail_item.SenderName} [{sender_email}]<br>"
                      f"<b>Sent:</b> {st}<br><b>To:</b> {mail_item.To}<br>"
                      f"<b>Cc:</b> {mail_item.CC}<br>"
                      f"<b>Subject:</b> {mail_item.Subject}</p></div><br>")

            reply.HTMLBody = f"""
            <div style="font-family:Calibri,sans-serif;font-size:11pt;">
            <p>Dear Sir,</p>
            <p style="color:#008000;font-weight:bold;">
            A repeat complaint has been received for the same branch.
            The complaint <b>{existing['comp_no']}</b> is already open.
            Kindly arrange an engineer to resolve the issue.
            </p>
            <table border="1" style="border-collapse:collapse;width:100%;text-align:center;border:1px solid #999;">
            <tr style="background-color:#FCE4D6;font-weight:bold;">
            <td style="padding:5px;">Complaint No.</td><td>Branch</td><td>Sol.Id/ATM ID</td>
            <td>State</td><td>City</td><td>Address</td><td>Manager</td>
            <td>Received Date</td><td>Fault</td><td>Tentative</td></tr>
            <tr><td style="padding:5px;color:#008000;font-weight:bold;">{existing['comp_no']}</td>
            <td>{existing['bank']}</td>
            <td>{sol_d}</td><td>{existing['state']}</td><td>{existing['city']}</td>
            <td>{existing['address']}</td><td>{existing['manager']}</td>
            <td>{fmt(existing['received_date'])}</td><td>{existing['fault']}</td>
            <td>{fmt_f(existing['tentative'])}</td></tr></table><br>
            <p>Thanks & Regards<br><b>Ujjwal Chaudhary</b><br>6395900373</p>
            </div>""" + header + mail_item.HTMLBody

            final_to = reply.To
            final_cc = reply.CC

            try:
                reply.Send()
            except Exception as se:
                err = str(se)
                if not any(c in err for c in ["-2147221238", "-2147352567", "moved or deleted"]):
                    write_to_log(SKIP_LOG, f"DUP REMINDER SEND FAIL: {err}")
                    return False

            self.dispatched_entry_ids.add(entry_id)

            write_to_log(AUDIT_LOG,
                f"DUPLICATE DISPATCH SENT: {existing['comp_no']} | To:{final_to} | CC:{final_cc}")
            print(f"  ✓ Duplicate reminder sent: {existing['comp_no']}")
            return True
        except Exception as e:
            write_to_log(SKIP_LOG, f"DUP REMINDER EXCEPTION: {e}")
            print(f"  Duplicate reminder error: {e}")
            return False

    # ── PROCESS SINGLE EMAIL ──────────────────────────────────────────────────
    def _process_single(self, m):
        subj     = str(m.Subject).strip()
        body     = str(m.Body).strip() if hasattr(m, 'Body') else ""
        entry_id = str(m.EntryID)

        # ── CRITICAL SENDER BLOCK — never process emails from senior management ─
        try:
            sender_email = self.get_smtp(m).lower()
            sender_name  = str(m.SenderName).lower()
            for cs in CRITICAL_SENDERS:
                if cs.lower() in sender_email or cs.lower().split("@")[0] in sender_name:
                    write_to_log(SKIP_LOG, f"SKIP [critical sender]: {sender_email} subj={subj[:60]}")
                    return "skip"
        except:
            pass

        # ── FUNCTION 4: Quotation email check ────────────────────────────────
        if self.process_quotation(m):
            self._mark_done(entry_id)
            return "done"

        _is_cls, _comp_no, _remark = extract_closure_info(subj, body)
        if _is_cls:
            result = self.process_closure(m, prefetched_comp_no=_comp_no, prefetched_remark=_remark)
            if result in ("done", "skip"):
                try: m.UnRead = False
                except: pass
                return result
            elif result == "retry":
                count = self.closure_retry_counts.get(entry_id, 0) + 1
                self.closure_retry_counts[entry_id] = count
                if count >= 3:
                    write_to_log(SKIP_LOG, f"CLOSURE MAX RETRIES: subj={subj[:80]}")
                    return "skip"
                else:
                    return "pending"

        # ── SKIP FILTERS — every exit now logged with reason ──────────────────
        # NOTE: removed broad '"-" in subj' check — it was blocking legitimate
        # complaints like "SBI_2379 01-12V BATTERY". Now only skip true replies.
        if is_reply_or_forward(subj):
            write_to_log(SKIP_LOG, f"SKIP [reply/forward]: {subj[:80]}")
            return "skip"
        if contains_complaint_number(subj) or contains_complaint_number(body):
            write_to_log(SKIP_LOG, f"SKIP [already has comp no]: {subj[:80]}")
            return "skip"
        if not is_likely_complaint(subj + " " + body):
            write_to_log(SKIP_LOG, f"SKIP [not a complaint email]: {subj[:80]}")
            return "skip"

        bank_subj = extract_bank(subj)
        bank_body = extract_bank(body)
        # Prefer body bank over subject bank — body table is more specific
        # e.g. subject "REGARDING ONE CAMERA NOT WORKING SBM-" → SBM (wrong)
        #      body table "SBM_2021_KHUPARI_MH" → SBM (correct, but here ITI in MasterData)
        # Use body bank if available, fall back to subject bank
        bank = bank_body if bank_body else bank_subj

        # ── BLOCK if bank unknown ─────────────────────────────────────────────
        if not bank:
            write_to_log(SKIP_LOG,
                f"SKIP [bank not identified]: subj={subj[:80]}")
            return "skip"

        # ── SOL EXTRACTION — handles both keyword and table formats ───────────
        sol = extract_sol(subj) or extract_sol(body)

        # Table-format fallback: emails with Panel ID / SOL ID in a table
        # e.g. SBI emails from Ashish Yadav with "Panel ID | 2379" layout
        if not sol:
            sol = extract_sol_from_table(body)

        sol = norm_sol(sol)

        if len(sol) > 40:
            write_to_log(SKIP_LOG,
                f"SKIP [SOL too long={len(sol)}]: sol={sol[:40]} subj={subj[:80]}")
            return "skip"

        # ── FUNCTION 3: No SOL found → send wrong format reply ──────────────
        if not sol:
            # Only send wrong format reply if the email has NO structured data at all
            # (no table, no SOL_ID label, no branch code pattern)
            # Avoid penalising valid emails where SOL extraction just failed
            has_table_data = (
                "sol" in body.lower() or
                "sol_id" in body.lower() or
                "branch" in body.lower() or
                "\t" in body or
                "|" in body or
                re.search(r'\b\d{3,6}\b', body) is not None
            )
            if not has_table_data:
                write_to_log(SKIP_LOG,
                    f"SKIP [no SOL + no table data, sending wrong format reply]: subj={subj[:80]}")
                self.send_wrong_format_reply(m)
                self._mark_done(entry_id)
                return "skip"
            else:
                write_to_log(SKIP_LOG,
                    f"SKIP [SOL not extracted but table data exists]: subj={subj[:80]}")
                return "skip"

        body_for_fault   = strip_quoted_and_disclaimer(body)
        nature_from_subj = extract_fault(subj)
        nature_from_body = extract_fault(body_for_fault)

        bank_subj_pat = re.compile(
            r'^(' + '|'.join(re.escape(p) for p in ALL_BANK_PREFIXES) + r')[_\-]\S',
            re.IGNORECASE
        )
        if nature_from_body and bank_subj_pat.match(nature_from_body):
            nature_from_body = ""

        nature = nature_from_subj or nature_from_body or "Not Mentioned"

        bad_fragments = ("confidential", "intended only for", "received this",
                         "disclaimer", "individual named", "is intended for")
        if any(bf in nature.lower() for bf in bad_fragments):
            nature = "Not Mentioned"

        ok = write_complaint(bank, sol, m.ReceivedTime, subj, nature, self.cache)

        if ok == "duplicate":
            # Find existing open complaint and send reminder dispatch
            existing = find_open_complaint(sol, bank)
            if existing and existing.get("comp_no"):
                write_to_log(AUDIT_LOG,
                    f"DUPLICATE REMINDER: sol={sol} old_comp={existing['comp_no']} subj={subj[:80]}")
                self._send_duplicate_reminder(m, existing, entry_id)
                try: m.UnRead = False
                except: pass
                return "done"
            else:
                try: m.UnRead = False
                except: pass
                return "skip"

        # ── FUNCTION 1: SOL not in MasterData → log from email data, NO dispatch ─
        if not ok:
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS — logging from email: sol={sol} bank={bank}")
            city_em    = _extract_field_from_body(body, ["city", "location"])
            state_em   = _extract_field_from_body(body, ["state"])
            address_em = _extract_field_from_body(body, ["address"])
            # Re-extract bank from full body — body table is more reliable than subject
            # e.g. subject says "SBM-" but body has "SBM BANK" → use body bank
            bank_from_body = extract_bank(body)
            final_bank = bank_from_body if bank_from_body else bank
            ok = write_complaint_from_email(
                final_bank, sol, m.ReceivedTime, subj, nature,
                city_em, state_em, address_em
            )
            if not ok:
                return "failed"
            # MasterData miss: log Excel entry only, do NOT dispatch, leave unread
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS (no dispatch): sol={sol} bank={bank} subj={subj[:80]}")
            return "done"

        if ok:
            try: m.UnRead = False
            except: pass
            write_to_log(AUDIT_LOG, f"LOGGED: sol={sol} bank={bank} subj={subj[:80]}")

            bank_prefix = None
            up_bank = (bank or "").upper()
            for prefix, sheet in DISPATCH_SHEET_MAP.items():
                target = BANK_PREFIX_MAP.get(prefix)
                if target and norm_bank(target) == up_bank:
                    bank_prefix = prefix
                    break
            if not bank_prefix:
                pat   = r'\b(' + '|'.join(re.escape(p) for p in DISPATCH_SHEET_MAP.keys()) + r')\b'
                match = re.search(pat, subj, re.I)
                if match:
                    bank_prefix = match.group(1).upper()

            if bank_prefix:
                self.pending_dispatch[entry_id] = {
                    "bank_prefix": bank_prefix,
                    "sol":         sol,
                    "attempts":    0,
                }
            else:
                write_to_log(SKIP_LOG, f"NO DISPATCH MAP: bank={bank} sol={sol} subj={subj[:80]}")
            return "done"

        return "failed"

    # ── BACKLOG SCAN ──────────────────────────────────────────────────────────
    def process_backlog(self, inbox):
        print("  Running startup backlog scan...")
        cutoff = datetime.now() - timedelta(hours=BACKLOG_HOURS)
        items  = inbox.Items
        items.Sort("[ReceivedTime]", True)
        count  = 0
        for i in range(1, min(items.Count + 1, 2001)):
            try: m = items.Item(i)
            except: break
            if m.EntryID in self.processed_entry_ids:
                continue
            try:
                received = strip_tz(m.ReceivedTime)
                if received < cutoff:
                    break
            except:
                continue
            if not m.UnRead:
                continue
            subj = str(m.Subject).strip()
            body = str(m.Body).strip() if hasattr(m, 'Body') else ""
            is_complaint = is_likely_complaint(subj + " " + body)
            is_closure   = contains_complaint_number(subj + " " + body)
            if is_complaint or is_closure:
                result = self._process_single(m)
                if result in ("done", "skip"):
                    self._mark_done(m.EntryID)
                count += 1
        print(f"  Backlog scan complete: {count} emails processed")
        if self.pending_dispatch:
            print(f"  {len(self.pending_dispatch)} dispatch(es) queued from backlog, processing...")
            time.sleep(3)
            self.process_pending_dispatch()

    # ── PENDING DISPATCH RETRY ────────────────────────────────────────────────
    def process_pending_dispatch(self):
        for entry_id, info in list(self.pending_dispatch.items()):
            try:
                d = get_excel_data(info["bank_prefix"], info["sol"], DISPATCH_SHEET_MAP, BACKLOG_HOURS)
                if d and isinstance(d, dict) and d.get("status") != "incomplete":
                    sent = self.send_dispatch(entry_id, info["bank_prefix"], info["sol"])
                    if sent:
                        del self.pending_dispatch[entry_id]
                    else:
                        info["attempts"] += 1
                        if info["attempts"] >= 10:
                            write_to_log(SKIP_LOG, f"DISPATCH FAILED AFTER RETRIES: entry={entry_id}")
                            del self.pending_dispatch[entry_id]
                    continue

                info["attempts"] += 1
                if info["attempts"] >= 10:
                    write_to_log(SKIP_LOG, f"DISPATCH TIMEOUT: entry={entry_id} bank={info['bank_prefix']}")
                    del self.pending_dispatch[entry_id]
            except Exception as e:
                info["attempts"] += 1
                write_to_log(SKIP_LOG, f"PENDING DISPATCH RETRY ERROR: entry={entry_id} err={e}")
                if info["attempts"] >= 10:
                    del self.pending_dispatch[entry_id]

    # ── REMINDER SYSTEM ───────────────────────────────────────────────────────
    def _load_reminders_sent(self) -> dict:
        sent = {}
        try:
            with open(REMINDER_SENT_FILE, "r") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    parts = line.split("|")
                    if len(parts) == 2:
                        comp_no, date_str = parts
                        try:
                            sent[comp_no] = datetime.strptime(date_str, "%Y-%m-%d").date()
                        except:
                            pass
        except FileNotFoundError:
            pass
        return sent

    def _mark_reminder_sent(self, comp_no: str, today: date):
        sent = self._load_reminders_sent()
        sent[comp_no] = today
        with open(REMINDER_SENT_FILE, "w") as f:
            for cn, dt in sent.items():
                f.write(f"{cn}|{dt.strftime('%Y-%m-%d')}\n")
        db.mark_reminder_sent(comp_no, today)

    def _find_original_dispatch_in_sent(self, outlook, comp_no: str):
        """Find Ujjwal's dispatch email for this complaint number in Sent folder.

        Identifying the dispatch email reliably:
          1. Subject must contain the complaint number (e.g. SSFB-060216450-RENTAL)
          2. Body must contain "We have logged a complaint" — unique to Ujjwal's dispatches
          3. Body must contain "Your complaint No." — second dispatch signature phrase
        This is more reliable than sender checks which fail on Exchange accounts
        because SenderEmailAddress returns Exchange DN not SMTP.
        """
        cn_upper = comp_no.upper()

        # Dispatch body fingerprints — both must be present
        DISPATCH_FINGERPRINTS = [
            "we have logged a complaint",
            "your complaint no",
        ]

        def is_dispatch(item) -> bool:
            """Return True only if this item is Ujjwal's dispatch email.

            THREE checks must ALL pass:
            1. Subject contains complaint number (e.g. BOM-0604121359-RENTAL)
               — engineer emails never have comp number in subject
            2. Body contains dispatch fingerprints in the TOP portion only
               — not in quoted chain below (which would cause false positives
               when engineer emails contain Ujjwal's quoted reply below them)
            3. Subject does NOT start with RE: or FW: — dispatch is a fresh reply
               with complaint number appended, not a forwarded chain
            """
            try:
                subj = str(item.Subject).strip()
                subj_upper = subj.upper()

                # Check 1: complaint number must be in subject
                if cn_upper not in subj_upper:
                    return False

                # Check 2: subject must NOT be a pure reply/forward
                # Dispatch subject format: "BOM_1470 Two way... BOM-0604121359-RENTAL"
                # NOT: "RE: BOM_1470..." or "FW: BOM_1470..."
                # (Though dispatch IS a reply, Outlook keeps original subject + appends comp no)

                # Check 3: look for fingerprints in TOP of body only (before quoted chain)
                # Outlook separates quoted chain with "From:" on its own line
                full_body = str(item.Body)
                # Find start of quoted chain — "From:" at start of line
                import re as _re
                quoted_start = _re.search(r'\n\s*From:\s+\S', full_body)
                if quoted_start:
                    top_body = full_body[:quoted_start.start()].lower()
                else:
                    top_body = full_body[:1500].lower()  # first 1500 chars only

                return all(fp in top_body for fp in DISPATCH_FINGERPRINTS)
            except:
                return False

        try:
            ns = outlook.GetNamespace("MAPI")
            sent_folders = []
            try: sent_folders.append(ns.GetDefaultFolder(5))
            except: pass
            try:
                for store in ns.Stores:
                    try:
                        sf = store.GetDefaultFolder(5)
                        if sf not in sent_folders:
                            sent_folders.append(sf)
                    except: pass
            except: pass

            for sent_fdr in sent_folders:
                try:
                    # SQL filter: subject contains complaint number
                    filter_str = f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{comp_no}%'"
                    restricted = sent_fdr.Items.Restrict(filter_str)
                    if restricted.Count > 0:
                        restricted.Sort("[SentOn]", False)
                        for i in range(1, restricted.Count + 1):
                            try:
                                item = restricted.Item(i)
                                if is_dispatch(item):
                                    write_to_log(REMINDER_LOG,
                                        f"DISPATCH FOUND (SQL): comp={comp_no} subj={item.Subject[:60]}")
                                    return item
                            except: continue
                except:
                    # Fallback: manual scan
                    try:
                        items = sent_fdr.Items
                        items.Sort("[SentOn]", True)
                        limit = min(2000, items.Count)
                        for i in range(1, limit + 1):
                            try:
                                item = items.Item(i)
                                if is_dispatch(item):
                                    write_to_log(REMINDER_LOG,
                                        f"DISPATCH FOUND (scan): comp={comp_no} subj={item.Subject[:60]}")
                                    return item
                            except: continue
                    except: continue

        except Exception as e:
            write_to_log(SKIP_LOG, f"REMINDER find_sent error for {comp_no}: {e}")

        write_to_log(SKIP_LOG,
            f"REMINDER SKIP (dispatch not found in Sent): comp={comp_no}")
        return None

    def _load_reminder_last_run(self):
        """Read the last reminder run date from disk so restarts don't re-fire."""
        try:
            with open(REMINDER_LAST_RUN_FILE, "r") as f:
                ds = f.read().strip()
                return datetime.strptime(ds, "%Y-%m-%d").date()
        except:
            return None

    def _save_reminder_last_run(self, d: date):
        try:
            with open(REMINDER_LAST_RUN_FILE, "w") as f:
                f.write(d.strftime("%Y-%m-%d"))
        except Exception as e:
            print(f"  Warning: could not save reminder_last_run: {e}")

    def process_reminders(self, force: bool = False):
        today = datetime.now().date()

        if not force:
            # Normal run: skip silently if already ran today
            if self.reminder_last_run == today:
                return
            if datetime.now().hour < 9:
                return

        self.reminder_last_run = today
        self._save_reminder_last_run(today)

        print(f"\n  [REMINDER] Starting TAT breach scan for {today.strftime('%d-%b-%Y')} ...")

        try:
            excel    = get_excel()
            wb_compl = find_wb(excel, COMPLAINTS_WB)
            if not wb_compl:
                print(f"  [REMINDER] {COMPLAINTS_WB} not open, skipping.")
                return
            outlook = win32com.client.GetActiveObject("Outlook.Application")
        except Exception as e:
            print(f"  [REMINDER] Startup error: {e}")
            return

        reminders_sent = self._load_reminders_sent()
        candidates     = []

        # Collect all open workbooks across all quarters
        all_wbs = []
        for qname in QUARTER_WB_NAMES:
            qwb = find_wb(excel, qname)
            if qwb:
                all_wbs.append(qwb)
        if not all_wbs:
            all_wbs = [wb_compl]

        for wb_compl in all_wbs:
          for sh_idx in range(1, wb_compl.Sheets.Count + 1):
            try:
                ws      = wb_compl.Sheets(sh_idx)
                sh_name = ws.Name
                if sh_name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
                    continue
                last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
                if last_row < 2:
                    continue

                for row in range(2, last_row + 1):
                    try:
                        comp_no   = str(ws.Cells(row, COL_COMPLAINT_NO).Value or "").strip()
                        close_val = ws.Cells(row, COL_CLOSE_DATE).Value
                        tent_val  = ws.Cells(row, COL_TENTATIVE_DATE).Value

                        if close_val and str(close_val).strip() not in ("", "None"):
                            continue
                        if not comp_no or comp_no in ("", "None", "0", "nan"):
                            continue
                        if tent_val is None:
                            continue

                        if isinstance(tent_val, (datetime, date)):
                            tent_date = tent_val.date() if isinstance(tent_val, datetime) else tent_val
                        else:
                            try:
                                tent_date = datetime.strptime(str(tent_val).strip()[:10], "%Y-%m-%d").date()
                            except:
                                continue

                        days_over = (today - tent_date).days
                        if days_over < self.REMINDER_MIN_DAYS_OVERDUE:
                            continue

                        last_reminded = reminders_sent.get(comp_no)
                        if last_reminded:
                            if (today - last_reminded).days < self.REMINDER_COOLDOWN_DAYS:
                                continue

                        candidates.append({
                            "comp_no":   comp_no,
                            "days_over": days_over,
                            "tent_date": tent_date,
                            "sheet":     sh_name,
                            "row":       row,
                            "ws":        ws,
                        })
                    except:
                        continue
            except:
                continue

        total_eligible = len(candidates)
        if not candidates:
            print(f"  [REMINDER] No eligible complaints. Nothing to send.")
            return

        candidates.sort(key=lambda x: x["days_over"], reverse=True)
        to_send = candidates[:self.REMINDER_DAILY_CAP]

        print(f"  [REMINDER] {total_eligible} eligible | "
              f"sending top {len(to_send)} (cap={self.REMINDER_DAILY_CAP}, "
              f"min_overdue={self.REMINDER_MIN_DAYS_OVERDUE}d, "
              f"cooldown={self.REMINDER_COOLDOWN_DAYS}d)")

        sent_count = 0
        skip_count = 0
        fmt_s = lambda v: v.strftime("%d-%b-%y")  if hasattr(v, "strftime") else str(v)
        fmt_l = lambda v: v.strftime("%d-%b-%Y") if hasattr(v, "strftime") else str(v)

        for c in to_send:
            comp_no   = c["comp_no"]
            days_over = c["days_over"]
            tent_date = c["tent_date"]
            ws        = c["ws"]
            row       = c["row"]

            try:
                original = self._find_original_dispatch_in_sent(outlook, comp_no)
                if not original:
                    write_to_log(SKIP_LOG, f"REMINDER SKIP: {comp_no} — original dispatch not found")
                    skip_count += 1
                    continue

                bank    = str(ws.Cells(row, COL_BANK_NAME).Value    or "").strip()
                sol     = str(ws.Cells(row, COL_SOL_ID).Value       or "").strip().replace(".0", "")
                state   = str(ws.Cells(row, COL_STATE).Value        or "").strip()
                city    = str(ws.Cells(row, COL_CITY).Value         or "").strip()
                address = str(ws.Cells(row, COL_ADDRESS).Value      or "").strip()
                manager = str(ws.Cells(row, COL_ZONAL_MANAGER).Value or "").strip()
                fault   = str(ws.Cells(row, COL_NATURE_FAULT).Value or "").strip()
                recv_v  = ws.Cells(row, COL_RECEIVED_DATE).Value


                # ReplyAll() on Ujjwal's dispatch email builds the correct chain:
                #   [Reminder] → [Ujjwal dispatch + table] → [Original complaint]
                # Recipients (To/Cc) come from the original dispatch automatically.
                reminder = original.ReplyAll()
                reminder.Subject = f"REMINDER: {original.Subject}"

                our_content = f"""
                <div style="font-family:Calibri,sans-serif;font-size:11pt;">
                <p>Dear Sir,</p>
                <p style="color:#008000;font-weight:bold;">
                This is a reminder that the below complaint has not been closed
                and the TAT has been breached by <u>{days_over} day(s)</u>.
                Kindly arrange for immediate resolution.
                </p>
                <p>Complaint No. &ndash; <b>{comp_no}</b></p>
                <table border="1" style="border-collapse:collapse;width:100%;
                       text-align:center;border:1px solid #999;">
                <tr style="background-color:#FCE4D6;font-weight:bold;">
                <td style="padding:5px;">Complaint No.</td><td>Branch</td>
                <td>Sol.Id/ATM ID</td><td>State</td><td>City</td>
                <td>Address</td><td>Manager</td><td>Received Date</td>
                <td>Fault</td><td>Tentative Date</td></tr>
                <tr>
                <td style="padding:5px;color:#008000;font-weight:bold;">{comp_no}</td>
                <td>{bank}</td><td>{sol}</td><td>{state}</td><td>{city}</td>
                <td>{address}</td><td>{manager}</td>
                <td>{fmt_s(recv_v)}</td><td>{fault}</td>
                <td style="color:#008000;font-weight:bold;">{fmt_l(tent_date)}</td>
                </tr></table><br>
                <p>Thanks &amp; Regards<br><b>Ujjwal Chaudhary</b><br>6395900373</p>
                </div>"""

                # Strip the blank editable area Outlook adds above the quoted chain.
                # Find Outlook's native border-top divider and inject our content before it.
                existing    = reminder.HTMLBody
                existing_lo = existing.lower()

                divider_markers = [
                    'border-top:solid #b5c4df',
                    'border-top:solid #e1e1e1',
                    'border-top: solid #b5c4df',
                    'bordertopcolor',
                ]
                divider_pos = -1
                for marker in divider_markers:
                    pos = existing_lo.find(marker)
                    if pos != -1:
                        div_start = existing_lo.rfind('<div', 0, pos)
                        if div_start != -1:
                            divider_pos = div_start
                            break

                if divider_pos != -1:
                    body_pos = existing_lo.find('<body')
                    if body_pos != -1:
                        tag_end = existing.find('>', body_pos) + 1
                        reminder.HTMLBody = existing[:tag_end] + our_content + existing[divider_pos:]
                    else:
                        reminder.HTMLBody = our_content + existing[divider_pos:]
                else:
                    body_pos = existing_lo.find('<body')
                    if body_pos != -1:
                        tag_end = existing.find('>', body_pos) + 1
                        reminder.HTMLBody = existing[:tag_end] + our_content + existing[tag_end:]
                    else:
                        reminder.HTMLBody = our_content + existing

                        reminder.HTMLBody = our_content + existing




                try:
                    reminder.Send()
                except Exception as se:
                    err = str(se)
                    if not any(c in err for c in ["-2147221238", "-2147352567"]):
                        write_to_log(SKIP_LOG, f"REMINDER SEND FAIL: {comp_no} err={err}")
                        skip_count += 1
                        continue

                self._mark_reminder_sent(comp_no, today)
                write_to_log(REMINDER_LOG,
                    f"REMINDER SENT: {comp_no} | TAT={tent_date} | Overdue={days_over}d | Sheet={c['sheet']}")
                print(f"  [REMINDER] ✓ {comp_no} ({c['sheet']}) — {days_over}d overdue")
                sent_count += 1

            except Exception as e:
                write_to_log(SKIP_LOG, f"REMINDER ERROR: {comp_no} err={e}")
                skip_count += 1

        print(f"  [REMINDER] Done — {sent_count} sent, "
              f"{skip_count} skipped, "
              f"{total_eligible - len(to_send)} held back by daily cap.\n")

    # ── MAIN LOOP ─────────────────────────────────────────────────────────────
    def run(self):
        print("=" * 60)
        print("  ANG India Combined Complaint System v12")
        print("=" * 60)
        print("  Poller active. Tracking live folder events...")
        print("=" * 60 + "\n")

        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
            ns      = outlook.GetNamespace("MAPI")
            inbox   = ns.GetDefaultFolder(6)
        except Exception as e:
            print(f"  ERROR: Outlook workspace must be running. ({e})")
            return

        init_master_cache(self.cache)

        # ── FUNCTION 2: Quarter transition check ──────────────────────────────
        try:
            from config import QUARTER_WB_NAMES
            xl = get_excel()
            if xl:
                new_qname = get_quarter_wb_name()   # e.g. COMPLAINTSQ2.xlsm on July 1
                # Find the PREVIOUS quarter wb (already open) to copy structure from
                # Try all known wb names — whichever is open is the source
                prev_wb = None
                for qname in QUARTER_WB_NAMES:
                    if qname == new_qname:
                        continue   # skip the new one we're about to create
                    wb = find_wb(xl, qname)
                    if wb:
                        prev_wb = wb
                        break
                if prev_wb:
                    check_and_create_new_quarter(prev_wb.FullName)
                    print(f"  Quarter file ready: {new_qname}")
                else:
                    print(f"  Quarter check: no previous wb found open, skipping.")
        except Exception as e:
            print(f"  Quarter check warning: {e}")

        self.process_backlog(inbox)
        print("\n  Monitoring incoming stream queue...\n")

        while True:
            try:
                cutoff = datetime.now() - timedelta(hours=BACKLOG_HOURS)
                items  = inbox.Items
                items.Sort("[ReceivedTime]", True)

                for i in range(1, 1001):
                    try: m = items.Item(i)
                    except: break

                    if m.EntryID in self.processed_entry_ids:
                        continue

                    try:
                        received = strip_tz(m.ReceivedTime)
                        if received < cutoff:
                            self.processed_entry_ids.add(m.EntryID)
                            continue
                    except:
                        pass

                    result = self._process_single(m)

                    if result in ("done", "skip"):
                        self._mark_done(m.EntryID)
                    elif result == "failed":
                        self._increment_retry(m.EntryID, str(m.Subject), "", "", "write failed")
                    elif result == "incomplete":
                        self._increment_retry(m.EntryID, str(m.Subject), "", "", "comp no empty")

                self.process_pending_dispatch()
                self.process_reminders()
                time.sleep(15)

            except Exception as e:
                print(f"  Loop Intercept Exception: {e}")
                time.sleep(5)


# ── ENTRY POINT ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    force_remind = "--remind" in sys.argv

    system = ANGComplaintSystem()

    if force_remind:
        # --remind mode: connect to Outlook+Excel, send reminders, then exit
        print("=" * 60)
        print("  ANG India — FORCE REMINDER MODE")
        print("  Sending reminders regardless of last run date...")
        print("=" * 60 + "\n")
        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
            ns      = outlook.GetNamespace("MAPI")
        except Exception as e:
            print(f"  ERROR: Outlook must be running. ({e})")
            sys.exit(1)
        init_master_cache(system.cache)
        system.process_reminders(force=True)
        print("  Done. Exiting.")
    else:
        system.run()
