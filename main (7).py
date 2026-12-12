# ══════════════════════════════════════════════════════════════════════════════
# main.py — ANGComplaintSystem: orchestrator class + main polling loop
# RUN THIS FILE:  python main.py
# ══════════════════════════════════════════════════════════════════════════════
import re
import json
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
    CRITICAL_SENDERS, SKIP_BANKS,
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
from llm_client import extract_closure_info, extract_fault_llm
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
    REMINDER_DAILY_CAP        = 50   # max reminders sent per day across all banks
    REMINDER_COOLDOWN_DAYS    = 5    # don't re-remind same complaint within 5 days

    def __init__(self):
        self.processed_entry_ids  = self._load_processed_ids()
        self.retry_counts         = {}
        self.closure_retry_counts = {}
        self.pending_dispatch     = {}
        self.dispatched_entry_ids = set()
        self.reminder_last_run    = self._load_reminder_last_run()
        # Track complaints written in this session so they aren't flagged as
        # their own duplicates on a subsequent poll cycle.
        self._session_new_complaints = set()   # keys: "(sol_key, bank_key)"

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
                        except Exception:
                            ids.add(eid)
                            kept.append(line)
                    else:
                        ids.add(line)
                        kept.append(line)
            # Atomic rewrite: write to temp file first, then rename.
            # This prevents data loss if the process is killed mid-write.
            tmp = PROCESSED_IDS_FILE + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                f.write("\n".join(kept) + "\n" if kept else "")
                f.flush()
                _os.fsync(f.fileno())
            _os.replace(tmp, PROCESSED_IDS_FILE)
        except Exception as e:
            print(f"  Warning loading IDs: {e}")
        return ids

    def _save_id(self, entry_id):
        today = datetime.now().strftime("%Y-%m-%d")
        try:
            with open(PROCESSED_IDS_FILE, "a", encoding="utf-8") as f:
                f.write(f"{entry_id}|{today}\n")
                f.flush()
                _os.fsync(f.fileno())
        except Exception:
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
        except Exception:
            pass
        try:
            pa   = item.PropertyAccessor
            smtp = pa.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001E")
            if smtp and "@" in smtp:
                return smtp
        except Exception:
            pass
        return ""



    # ── FUNCTION 3 — Wrong format auto-reply ──────────────────────────────────
    def send_wrong_format_reply(self, mail_item):
        """Reply to sender + CC when complaint has no SOL ID found."""
        try:
            reply = mail_item.ReplyAll()
            reply.Subject = f"RE: {mail_item.Subject} — Please Raise Complaint in Correct Format"
            reply.HTMLBody = _sanitize_for_com(f"""
            <div style="font-family:Calibri,sans-serif;font-size:11pt;">
            <p>{WRONG_FORMAT_REPLY.replace(chr(10), '<br>')}</p>
            </div>""" + mail_item.HTMLBody)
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
                except Exception: pass
            return result
        except Exception as e:
            write_to_log(SKIP_LOG, f"QUOTATION ERROR: {e}")
            return False

    # ── CLOSURE PROCESSING ────────────────────────────────────────────────────
    def process_closure(self, mail_item, prefetched_comp_no=None, prefetched_remark=None, prefetched_close_date=None):
        try:
            subj = str(mail_item.Subject).strip()
            body = str(mail_item.Body).strip()
            recv = strip_tz(mail_item.ReceivedTime)
        except Exception:
            return "retry"

        if prefetched_comp_no is not None:
            comp_no = prefetched_comp_no
            remark  = prefetched_remark or "Closure confirmed."
            close_date = prefetched_close_date
        else:
            _, comp_no, remark, close_date = extract_closure_info(subj, body)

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

            apply_closure(matched_ws, matched_row, recv, remark, close_date=close_date)
            matched_wb.Save()
            close_info = f" | close_date={close_date}" if close_date else ""
            write_to_log(CLOSURE_LOG,
                f"CLOSED: comp={comp_no} | sheet={sheet_name} | row={matched_row} | remark={remark[:80]}{close_info}")
            print(f"  [CLOSURE] Closed {comp_no} in '{sheet_name}' row {matched_row}" +
                  (f" (work date: {close_date})" if close_date else ""))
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
                except Exception:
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

            reply.HTMLBody = _sanitize_for_com(f"""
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
            </div>""" + header + mail_item.HTMLBody)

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
                except Exception:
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

            reply.HTMLBody = _sanitize_for_com(f"""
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
            </div>""" + header + mail_item.HTMLBody)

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

        # Extract sender email early — used for complaint sender_email field
        try:
            sender_email = self.get_smtp(m).lower()
        except Exception:
            sender_email = ""

        # ── CRITICAL SENDER BLOCK — never process emails from senior management ─
        try:
            sender_name  = str(m.SenderName).lower()
            for cs in CRITICAL_SENDERS:
                if cs.lower() in sender_email or cs.lower().split("@")[0] in sender_name:
                    write_to_log(SKIP_LOG, f"SKIP [critical sender]: {sender_email} subj={subj[:60]}")
                    return "skip"
        except Exception:
            pass

        # ── FUNCTION 4: Quotation email check ────────────────────────────────
        if self.process_quotation(m):
            self._mark_done(entry_id)
            return "done"

        _is_cls, _comp_no, _remark, _close_date = extract_closure_info(subj, body)
        if _is_cls:
            result = self.process_closure(m, prefetched_comp_no=_comp_no, prefetched_remark=_remark, prefetched_close_date=_close_date)
            if result in ("done", "skip"):
                try: m.UnRead = False
                except Exception: pass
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

        # Skip ServiceNow RITM tickets (not ANG complaints)
        if re.match(r"RITM\d{5,}", subj, re.IGNORECASE):
            write_to_log(SKIP_LOG, f"SKIP [ServiceNow RITM]: {subj[:80]}")
            return "skip"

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
        # Prefer subject bank — body may contain multiple bank prefixes from
        # forwarded/quoted emails, and extract_bank() returns the FIRST match,
        # which can be a different bank than the actual complaint.
        bank = bank_subj if bank_subj else bank_body

        # ── BLOCK if bank unknown ─────────────────────────────────────────────
        if not bank:
            write_to_log(SKIP_LOG,
                f"SKIP [bank not identified]: subj={subj[:80]}")
            return "skip"

        # ── BLOCK if bank is in skip list ────────────────────────────────────
        if bank.upper() in [b.upper() for b in SKIP_BANKS]:
            write_to_log(SKIP_LOG,
                f"SKIP [bank in SKIP_BANKS]: bank={bank} subj={subj[:80]}")
            return "skip"

        # ── SOL EXTRACTION — handles both keyword and table formats ─────────────────────────────────────────────────────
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

        # ── EARLY DUPLICATE CHECK: if open complaint already exists, send reminder ─
        # This prevents re-dispatching when Outlook EntryID changes after a
        # force-kill (processed_ids check fails but complaint is already in Excel).
        # Also sends a duplicate reminder dispatch so the manager is notified.
        existing  = find_open_complaint(sol, bank)
        nature    = None
        force_new = False
        if existing and existing.get("comp_no"):
            nature = self._get_nature(subj, body)
            if self._fault_matches(existing.get("fault"), nature):
                # SAME fault as the open call -> only re-use the previous open call
                write_to_log(AUDIT_LOG,
                    f"DUPLICATE (early check, same fault): {existing['comp_no']} sol={sol} bank={bank} subj={subj[:80]}")
                self._send_duplicate_reminder(m, existing, entry_id)
                try: m.UnRead = False
                except Exception: pass
                return "done"
            # DIFFERENT fault -> raise as a NEW complaint
            force_new = True
            write_to_log(AUDIT_LOG,
                f"NEW CALL (fault differs from open {existing['comp_no']}: "
                f"'{existing.get('fault')}' vs '{nature}') sol={sol} bank={bank}")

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

        if nature is None:
            nature = self._get_nature(subj, body)

        ok = self._write_complaint(bank, sol, m, subj, nature, sender_email,
                                   entry_id, allow_duplicate=force_new)
        if ok == "unsupported":
            # excel_ops cannot create a 2nd open call yet -> old behaviour
            self._send_duplicate_reminder(m, existing, entry_id)
            try: m.UnRead = False
            except Exception: pass
            return "done"

        if ok == "duplicate":
            # Check if this complaint was just created in this session — if so,
            # it's a self-match (same email scanned twice) not a real repeat.
            _dup_key = f"{norm_sol(sol)}|{norm_bank(bank)}"
            if _dup_key in self._session_new_complaints:
                write_to_log(AUDIT_LOG,
                    f"DUPLICATE SKIP (self-match): sol={sol} subj={subj[:80]}")
                try: m.UnRead = False
                except Exception: pass
                return "done"

            # Find existing open complaint: same fault -> reminder, else new call
            existing = find_open_complaint(sol, bank)
            if existing and existing.get("comp_no"):
                if self._fault_matches(existing.get("fault"), nature):
                    write_to_log(AUDIT_LOG,
                        f"DUPLICATE REMINDER: sol={sol} old_comp={existing['comp_no']} subj={subj[:80]}")
                    self._send_duplicate_reminder(m, existing, entry_id)
                    try: m.UnRead = False
                    except Exception: pass
                    return "done"
                write_to_log(AUDIT_LOG,
                    f"NEW CALL (fault differs from open {existing['comp_no']}: "
                    f"'{existing.get('fault')}' vs '{nature}') sol={sol} bank={bank}")
                force_new = True
                ok = self._write_complaint(bank, sol, m, subj, nature, sender_email,
                                           entry_id, allow_duplicate=True)
                if ok == "unsupported":
                    self._send_duplicate_reminder(m, existing, entry_id)
                    try: m.UnRead = False
                    except Exception: pass
                    return "done"
                if ok == "duplicate":
                    return "skip"
                # otherwise fall through to the normal logged/dispatch flow
            else:
                try: m.UnRead = False
                except Exception: pass
                return "skip"

        # ── FUNCTION 1: SOL not in MasterData → log from email data, NO dispatch ─
        if not ok:
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS — logging from email: sol={sol} bank={bank}")
            city_em    = _extract_field_from_body(body, ["city", "location"])
            state_em   = _extract_field_from_body(body, ["state"])
            address_em = _extract_field_from_body(body, ["address"])
            # Use the bank already determined above — do NOT re-extract from body
            # because extract_bank(body) picks the FIRST bank prefix found,
            # which may be from a forwarded/quoted email, not the actual complaint.
            final_bank = bank
            ok = write_complaint_from_email(
                final_bank, sol, m.ReceivedTime, subj, nature,
                city_em, state_em, address_em,
                sender_email=sender_email, entry_id=entry_id,
                allow_duplicate=force_new
            )
            if not ok:
                return "failed"
            # MasterData miss: log Excel entry only, do NOT dispatch, leave unread
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS (no dispatch): sol={sol} bank={bank} subj={subj[:80]}")
            if self._is_offline_fault(nature):
                self._register_offline_followup(sol, bank, nature, sender_email, m.ReceivedTime)
            return "done"

        if ok:
            try: m.UnRead = False
            except Exception: pass
            write_to_log(AUDIT_LOG, f"LOGGED: sol={sol} bank={bank} fault='{nature}' offline={self._is_offline_fault(nature)} subj={subj[:80]}")
            # Mark as freshly created so a subsequent duplicate scan won't
            # flag this complaint as its own repeat.
            self._session_new_complaints.add(f"{norm_sol(sol)}|{norm_bank(bank)}")
            if self._is_offline_fault(nature):
                self._register_offline_followup(sol, bank, nature, sender_email, m.ReceivedTime)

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
        llm_count = 0
        for i in range(1, min(items.Count + 1, 2001)):
            try: m = items.Item(i)
            except Exception: break
            if m.EntryID in self.processed_entry_ids:
                continue
            try:
                received = strip_tz(m.ReceivedTime)
                if received < cutoff:
                    break
            except Exception:
                continue
            if not m.UnRead:
                continue
            subj = str(m.Subject).strip()
            body = str(m.Body).strip() if hasattr(m, 'Body') else ""
            is_complaint = is_likely_complaint(subj + " " + body)
            is_closure   = contains_complaint_number(subj + " " + body)
            if is_complaint or is_closure:
                try:
                    result = self._process_single(m)
                except Exception as e:
                    print(f"  Backlog item error (skipping): {e}")
                    self._mark_done(m.EntryID)
                    continue
                if result in ("done", "skip"):
                    self._mark_done(m.EntryID)
                count += 1
                llm_count += 1
                # Throttle: pause after every 10 LLM calls to stay within free tier limits
                if llm_count % 10 == 0:
                    print(f"  [THROTTLE] Pausing 5s after {llm_count} LLM calls...")
                    time.sleep(5)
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
                        except Exception:
                            pass
        except FileNotFoundError:
            pass
        return sent

    def _mark_reminder_sent(self, comp_no: str, today: date):
        sent = self._load_reminders_sent()
        sent[comp_no] = today
        try:
            with open(REMINDER_SENT_FILE, "w") as f:
                for cn, dt in sent.items():
                    f.write(f"{cn}|{dt.strftime('%Y-%m-%d')}\n")
        except Exception:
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
        except Exception:
            pass
        try:
            pa   = item.PropertyAccessor
            smtp = pa.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001E")
            if smtp and "@" in smtp:
                return smtp
        except Exception:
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
                except Exception: pass
            return result
        except Exception as e:
            write_to_log(SKIP_LOG, f"QUOTATION ERROR: {e}")
            return False

    # ── CLOSURE PROCESSING ────────────────────────────────────────────────────
    def process_closure(self, mail_item, prefetched_comp_no=None, prefetched_remark=None, prefetched_close_date=None):
        try:
            subj = str(mail_item.Subject).strip()
            body = str(mail_item.Body).strip()
            recv = strip_tz(mail_item.ReceivedTime)
        except Exception:
            return "retry"

        if prefetched_comp_no is not None:
            comp_no = prefetched_comp_no
            remark  = prefetched_remark or "Closure confirmed."
            close_date = prefetched_close_date
        else:
            _, comp_no, remark, close_date = extract_closure_info(subj, body)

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

            apply_closure(matched_ws, matched_row, recv, remark, close_date=close_date)
            matched_wb.Save()
            close_info = f" | close_date={close_date}" if close_date else ""
            write_to_log(CLOSURE_LOG,
                f"CLOSED: comp={comp_no} | sheet={sheet_name} | row={matched_row} | remark={remark[:80]}{close_info}")
            print(f"  [CLOSURE] Closed {comp_no} in '{sheet_name}' row {matched_row}" +
                  (f" (work date: {close_date})" if close_date else ""))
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
                except Exception:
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
                except Exception:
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

        # Extract sender email early — used for complaint sender_email field
        try:
            sender_email = self.get_smtp(m).lower()
        except Exception:
            sender_email = ""

        # ── CRITICAL SENDER BLOCK — never process emails from senior management ─
        try:
            sender_name  = str(m.SenderName).lower()
            for cs in CRITICAL_SENDERS:
                if cs.lower() in sender_email or cs.lower().split("@")[0] in sender_name:
                    write_to_log(SKIP_LOG, f"SKIP [critical sender]: {sender_email} subj={subj[:60]}")
                    return "skip"
        except Exception:
            pass

        # ── FUNCTION 4: Quotation email check ────────────────────────────────
        if self.process_quotation(m):
            self._mark_done(entry_id)
            return "done"

        _is_cls, _comp_no, _remark, _close_date = extract_closure_info(subj, body)
        if _is_cls:
            result = self.process_closure(m, prefetched_comp_no=_comp_no, prefetched_remark=_remark, prefetched_close_date=_close_date)
            if result in ("done", "skip"):
                try: m.UnRead = False
                except Exception: pass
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

        # Skip ServiceNow RITM tickets (not ANG complaints)
        if re.match(r"RITM\d{5,}", subj, re.IGNORECASE):
            write_to_log(SKIP_LOG, f"SKIP [ServiceNow RITM]: {subj[:80]}")
            return "skip"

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
        # Prefer subject bank — body may contain multiple bank prefixes from
        # forwarded/quoted emails, and extract_bank() returns the FIRST match,
        # which can be a different bank than the actual complaint.
        bank = bank_subj if bank_subj else bank_body

        # ── BLOCK if bank unknown ─────────────────────────────────────────────
        if not bank:
            write_to_log(SKIP_LOG,
                f"SKIP [bank not identified]: subj={subj[:80]}")
            return "skip"

        # ── BLOCK if bank is in skip list ────────────────────────────────────
        if bank.upper() in [b.upper() for b in SKIP_BANKS]:
            write_to_log(SKIP_LOG,
                f"SKIP [bank in SKIP_BANKS]: bank={bank} subj={subj[:80]}")
            return "skip"

        # ── SOL EXTRACTION — handles both keyword and table formats ─────────────────────────────────────────────────────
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

        # ── EARLY DUPLICATE CHECK: if open complaint already exists, send reminder ─
        # This prevents re-dispatching when Outlook EntryID changes after a
        # force-kill (processed_ids check fails but complaint is already in Excel).
        # Also sends a duplicate reminder dispatch so the manager is notified.
        existing  = find_open_complaint(sol, bank)
        nature    = None
        force_new = False
        if existing and existing.get("comp_no"):
            nature = self._get_nature(subj, body)
            if self._fault_matches(existing.get("fault"), nature):
                # SAME fault as the open call -> only re-use the previous open call
                write_to_log(AUDIT_LOG,
                    f"DUPLICATE (early check, same fault): {existing['comp_no']} sol={sol} bank={bank} subj={subj[:80]}")
                self._send_duplicate_reminder(m, existing, entry_id)
                try: m.UnRead = False
                except Exception: pass
                return "done"
            # DIFFERENT fault -> raise as a NEW complaint
            force_new = True
            write_to_log(AUDIT_LOG,
                f"NEW CALL (fault differs from open {existing['comp_no']}: "
                f"'{existing.get('fault')}' vs '{nature}') sol={sol} bank={bank}")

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

        if nature is None:
            nature = self._get_nature(subj, body)

        ok = self._write_complaint(bank, sol, m, subj, nature, sender_email,
                                   entry_id, allow_duplicate=force_new)
        if ok == "unsupported":
            # excel_ops cannot create a 2nd open call yet -> old behaviour
            self._send_duplicate_reminder(m, existing, entry_id)
            try: m.UnRead = False
            except Exception: pass
            return "done"

        if ok == "duplicate":
            # Check if this complaint was just created in this session — if so,
            # it's a self-match (same email scanned twice) not a real repeat.
            _dup_key = f"{norm_sol(sol)}|{norm_bank(bank)}"
            if _dup_key in self._session_new_complaints:
                write_to_log(AUDIT_LOG,
                    f"DUPLICATE SKIP (self-match): sol={sol} subj={subj[:80]}")
                try: m.UnRead = False
                except Exception: pass
                return "done"

            # Find existing open complaint: same fault -> reminder, else new call
            existing = find_open_complaint(sol, bank)
            if existing and existing.get("comp_no"):
                if self._fault_matches(existing.get("fault"), nature):
                    write_to_log(AUDIT_LOG,
                        f"DUPLICATE REMINDER: sol={sol} old_comp={existing['comp_no']} subj={subj[:80]}")
                    self._send_duplicate_reminder(m, existing, entry_id)
                    try: m.UnRead = False
                    except Exception: pass
                    return "done"
                write_to_log(AUDIT_LOG,
                    f"NEW CALL (fault differs from open {existing['comp_no']}: "
                    f"'{existing.get('fault')}' vs '{nature}') sol={sol} bank={bank}")
                force_new = True
                ok = self._write_complaint(bank, sol, m, subj, nature, sender_email,
                                           entry_id, allow_duplicate=True)
                if ok == "unsupported":
                    self._send_duplicate_reminder(m, existing, entry_id)
                    try: m.UnRead = False
                    except Exception: pass
                    return "done"
                if ok == "duplicate":
                    return "skip"
                # otherwise fall through to the normal logged/dispatch flow
            else:
                try: m.UnRead = False
                except Exception: pass
                return "skip"

        # ── FUNCTION 1: SOL not in MasterData → log from email data, NO dispatch ─
        if not ok:
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS — logging from email: sol={sol} bank={bank}")
            city_em    = _extract_field_from_body(body, ["city", "location"])
            state_em   = _extract_field_from_body(body, ["state"])
            address_em = _extract_field_from_body(body, ["address"])
            # Use the bank already determined above — do NOT re-extract from body
            # because extract_bank(body) picks the FIRST bank prefix found,
            # which may be from a forwarded/quoted email, not the actual complaint.
            final_bank = bank
            ok = write_complaint_from_email(
                final_bank, sol, m.ReceivedTime, subj, nature,
                city_em, state_em, address_em,
                sender_email=sender_email, entry_id=entry_id,
                allow_duplicate=force_new
            )
            if not ok:
                return "failed"
            # MasterData miss: log Excel entry only, do NOT dispatch, leave unread
            write_to_log(AUDIT_LOG,
                f"MASTERDATA MISS (no dispatch): sol={sol} bank={bank} subj={subj[:80]}")
            if self._is_offline_fault(nature):
                self._register_offline_followup(sol, bank, nature, sender_email, m.ReceivedTime)
            return "done"

        if ok:
            try: m.UnRead = False
            except Exception: pass
            write_to_log(AUDIT_LOG, f"LOGGED: sol={sol} bank={bank} fault='{nature}' offline={self._is_offline_fault(nature)} subj={subj[:80]}")
            # Mark as freshly created so a subsequent duplicate scan won't
            # flag this complaint as its own repeat.
            self._session_new_complaints.add(f"{norm_sol(sol)}|{norm_bank(bank)}")
            if self._is_offline_fault(nature):
                self._register_offline_followup(sol, bank, nature, sender_email, m.ReceivedTime)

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
        llm_count = 0
        for i in range(1, min(items.Count + 1, 2001)):
            try: m = items.Item(i)
            except Exception: break
            if m.EntryID in self.processed_entry_ids:
                continue
            try:
                received = strip_tz(m.ReceivedTime)
                if received < cutoff:
                    break
            except Exception:
                continue
            if not m.UnRead:
                continue
            subj = str(m.Subject).strip()
            body = str(m.Body).strip() if hasattr(m, 'Body') else ""
            is_complaint = is_likely_complaint(subj + " " + body)
            is_closure   = contains_complaint_number(subj + " " + body)
            if is_complaint or is_closure:
                try:
                    result = self._process_single(m)
                except Exception as e:
                    print(f"  Backlog item error (skipping): {e}")
                    self._mark_done(m.EntryID)
                    continue
                if result in ("done", "skip"):
                    self._mark_done(m.EntryID)
                count += 1
                llm_count += 1
                # Throttle: pause after every 10 LLM calls to stay within free tier limits
                if llm_count % 10 == 0:
                    print(f"  [THROTTLE] Pausing 5s after {llm_count} LLM calls...")
                    time.sleep(5)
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
                        except Exception:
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

    def _find_original_dispatch_in_sent(self, outlook, comp_no: str, diagnose: bool = False):
        """)Find Ujjwal's dispatch email for this complaint number in Sent folder.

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
            except Exception:
                return False

        try:
            ns = outlook.GetNamespace("MAPI")
            sent_folders = []
            try: sent_folders.append(ns.GetDefaultFolder(5))
            except Exception: pass
            try:
                for store in ns.Stores:
                    try:
                        sf = store.GetDefaultFolder(5)
                        if sf not in sent_folders:
                            sent_folders.append(sf)
                    except Exception: pass
            except Exception: pass

            if diagnose:
                write_to_log(REMINDER_LOG,
                    f"DIAG comp={comp_no} sent_folders={len(sent_folders)}")

            for sent_fdr in sent_folders:
                fdr_name = str(sent_fdr.Name)
                item_count = sent_fdr.Items.Count
                if diagnose:
                    write_to_log(REMINDER_LOG,
                        f"DIAG comp={comp_no} folder='{fdr_name}' items={item_count}")

                # SQL filter: subject contains complaint number
                sql_count = 0
                try:
                    filter_str = f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{comp_no}%'"
                    restricted = sent_fdr.Items.Restrict(filter_str)
                    sql_count = restricted.Count
                    if diagnose:
                        write_to_log(REMINDER_LOG,
                            f"DIAG comp={comp_no} sql_filter_count={sql_count}")

                    if sql_count > 0:
                        restricted.Sort("[SentOn]", True)
                        for i in range(1, restricted.Count + 1):
                            try:
                                item = restricted.Item(i)
                                if is_dispatch(item):
                                    write_to_log(REMINDER_LOG,
                                        f"DISPATCH FOUND (SQL): comp={comp_no} subj={item.Subject[:60]}")
                                    return item
                                elif diagnose:
                                    write_to_log(REMINDER_LOG,
                                        f"DIAG comp={comp_no} sql_match subj={str(item.Subject)[:60]} "
                                        f"but fingerprints FAILED")
                            except Exception: continue
                except Exception as ex:
                    if diagnose:
                        write_to_log(REMINDER_LOG,
                            f"DIAG comp={comp_no} sql_error={ex}")

                # Fallback: manual scan (run if SQL returned 0 or errored)
                if sql_count == 0:
                    if diagnose:
                        write_to_log(REMINDER_LOG,
                            f"DIAG comp={comp_no} falling back to manual scan of last 2000 items")
                    try:
                        items = sent_fdr.Items
                        items.Sort("[SentOn]", True)
                        limit = min(5000, items.Count)
                        scan_matches = 0
                        for i in range(1, limit + 1):
                            try:
                                item = items.Item(i)
                                subj = str(getattr(item, 'Subject', '') or '')
                                if comp_no.upper() in subj.upper():
                                    scan_matches += 1
                                    if is_dispatch(item):
                                        write_to_log(REMINDER_LOG,
                                            f"DISPATCH FOUND (scan): comp={comp_no} subj={item.Subject[:60]}")
                                        return item
                            except Exception: continue
                        if diagnose:
                            write_to_log(REMINDER_LOG,
                                f"DIAG comp={comp_no} manual_scan: scanned {limit} items, "
                                f"subject_matches={scan_matches}")
                    except Exception: continue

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
        except Exception:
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
          try:
            sheet_count = wb_compl.Sheets.Count
          except Exception:
            write_to_log(SKIP_LOG, f"REMINDER: workbook COM stale, skipping")
            continue
          for sh_idx in range(1, sheet_count + 1):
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
                            except Exception:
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
                    except Exception:
                        continue
            except Exception:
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
        diag_done = False  # run diagnostics on first failure only
        fmt_s = lambda v: v.strftime("%d-%b-%y")  if hasattr(v, "strftime") else str(v)
        fmt_l = lambda v: v.strftime("%d-%b-%Y") if hasattr(v, "strftime") else str(v)

        for c in to_send:
            comp_no   = c["comp_no"]
            days_over = c["days_over"]
            tent_date = c["tent_date"]
            ws        = c["ws"]
            row       = c["row"]

            try:
                original = self._find_original_dispatch_in_sent(outlook, comp_no,
                                                               diagnose=(force and not diag_done))
                diag_done = True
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


                # ReplyAll() on Ujjwal's dispatch email to get recipients.
                # Outlook's ReplyAll() on a sent item only quotes the ROOT of
                # the conversation (the original complaint), losing Ujjwal's
                # dispatch content.  We fix this by extracting the dispatch
                # content ourselves and injecting it into the reminder body.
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

                # Extract Ujjwal's dispatch content from the original email.
                # The dispatch HTML has: [dispatch content] → [divider] → [quoted chain]
                # We need the dispatch content (everything before the first divider).
                dispatch_html = str(original.HTMLBody)
                dispatch_lo   = dispatch_html.lower()

                divider_markers = [
                    'border-top:solid #b5c4df',
                    'border-top:solid #e1e1e1',
                    'border-top: solid #b5c4df',
                    'bordertopcolor',
                ]
                dispatch_divider_pos = -1
                for marker in divider_markers:
                    pos = dispatch_lo.find(marker)
                    if pos != -1:
                        div_start = dispatch_lo.rfind('<div', 0, pos)
                        if div_start != -1:
                            dispatch_divider_pos = div_start
                            break

                # Extract the dispatch's own content (before its quoted chain)
                if dispatch_divider_pos != -1:
                    dispatch_content = dispatch_html[:dispatch_divider_pos]
                else:
                    # No divider found — use full dispatch body
                    dispatch_content = dispatch_html

                # Build Outlook-style envelope header for the dispatch
                # so it appears as a proper quoted email in the chain.
                dispatch_sender = str(original.SenderName or "Ujjwal Chaudhary")
                try:
                    dispatch_sender_email = self.get_smtp(original)
                except Exception:
                    dispatch_sender_email = "ujjwal@angindia.in"
                dispatch_sent = original.SentOn
                if hasattr(dispatch_sent, 'strftime'):
                    dispatch_sent_str = dispatch_sent.strftime("%d %B %Y %H:%M")
                else:
                    dispatch_sent_str = str(dispatch_sent)
                dispatch_to = str(original.To or "")
                dispatch_cc = str(original.CC or "")
                dispatch_subj = str(original.Subject or "")

                dispatch_envelope = (
                    f'<div style=\'border:none;border-top:solid #B5C4DF 1.0pt;'
                    f'padding:3.0pt 0cm 0cm 0cm\'>'
                    f'<p><b><span style=\'font-size:10.0pt;font-family:"Segoe UI",sans-serif\'>'
                    f'From:</span></b> '
                    f'<span style=\'font-size:10.0pt;font-family:"Segoe UI",sans-serif\'>'
                    f'{dispatch_sender} [{dispatch_sender_email}]<br>'
                    f'<b>Sent:</b> {dispatch_sent_str}<br>'
                    f'<b>To:</b> {dispatch_to}<br>'
                    f'<b>Cc:</b> {dispatch_cc}<br>'
                    f'<b>Subject:</b> {dispatch_subj}</span></p></div>'
                )

                dispatch_content = dispatch_envelope + dispatch_content

                # Now build the reminder body:
                # [Our reminder] + [Ujjwal's dispatch] + [Original complaint chain from ReplyAll]
                existing    = reminder.HTMLBody
                existing_lo = existing.lower()

                existing_divider_pos = -1
                for marker in divider_markers:
                    pos = existing_lo.find(marker)
                    if pos != -1:
                        div_start = existing_lo.rfind('<div', 0, pos)
                        if div_start != -1:
                            existing_divider_pos = div_start
                            break

                if existing_divider_pos != -1:
                    body_pos = existing_lo.find('<body')
                    if body_pos != -1:
                        tag_end = existing.find('>', body_pos) + 1
                        reminder.HTMLBody = (existing[:tag_end] + our_content
                                             + dispatch_content
                                             + existing[existing_divider_pos:])
                    else:
                        reminder.HTMLBody = (our_content + dispatch_content
                                             + existing[existing_divider_pos:])
                else:
                    body_pos = existing_lo.find('<body')
                    if body_pos != -1:
                        tag_end = existing.find('>', body_pos) + 1
                        reminder.HTMLBody = (existing[:tag_end] + our_content
                                             + dispatch_content
                                             + existing[tag_end:])
                    else:
                        reminder.HTMLBody = our_content + dispatch_content + existing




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

    # ══ NATURE-OF-FAULT MATCHING ═══════════════════════════════════════════════
    # Edit these categories to match how your banks describe faults.
    _FAULT_CATEGORIES = [
        ("offline", re.compile(r"off[\s\-_]?line|not\s+online|not\s+reachable|link\s+down", re.I)),
        ("hdd",     re.compile(r"\bhdd\b|hard\s*disk|\bdisk\b|storage|recording|backup", re.I)),
        ("camera",  re.compile(r"camera|\bcam\b|cctv|video\s*loss|no\s+video|picture|image|lens", re.I)),
        ("power",   re.compile(r"power|adapter|smps|\bups\b|battery|supply", re.I)),
        ("display", re.compile(r"monitor|display|screen|\blcd\b|\bled\b", re.I)),
        ("alarm",   re.compile(r"alarm|siren|sensor|panic|\bpir\b|hooter", re.I)),
        ("access",  re.compile(r"door|access\s*control|biometric|card\s*reader|\block\b", re.I)),
        ("dvr_nvr", re.compile(r"\bdvr\b|\bnvr\b|\bhang\b|hanging|restart|reboot|not\s+boot", re.I)),
    ]
    _BLANK_FAULTS = ("", "none", "nan", "n/a", "na", "not mentioned", "not specified")

    def _get_nature(self, subj, body):
        """Extract nature of fault from an email (LLM) with disclaimer clean-up."""
        body_for_fault = strip_quoted_and_disclaimer(body)
        nature = extract_fault_llm(subj, body_for_fault)
        nature = str(nature or "Not Mentioned")
        bad_fragments = ("confidential", "intended only for", "received this",
                         "disclaimer", "individual named", "is intended for")
        if any(bf in nature.lower() for bf in bad_fragments):
            nature = "Not Mentioned"
        return nature

    def _fault_categories(self, text):
        return {name for name, rx in self._FAULT_CATEGORIES if rx.search(text or "")}

    def _fault_matches(self, old_fault, new_fault):
        """True if the new email's fault is the SAME as the open call's fault.
        Unknown / 'Not Mentioned' on either side counts as a match (we cannot
        prove it is different, so we do not raise a new call)."""
        a = str(old_fault or "").strip()
        b = str(new_fault or "").strip()
        if a.lower() in self._BLANK_FAULTS or b.lower() in self._BLANK_FAULTS:
            return True
        ca, cb = self._fault_categories(a), self._fault_categories(b)
        if ca and cb:
            return bool(ca & cb)
        ta = set(re.findall(r"[a-z0-9]+", a.lower()))
        tb = set(re.findall(r"[a-z0-9]+", b.lower()))
        if not ta or not tb:
            return True
        return len(ta & tb) / len(ta | tb) >= 0.6

    def _write_complaint(self, bank, sol, m, subj, nature, sender_email,
                         entry_id, allow_duplicate=False):
        """Wrapper around excel_ops.write_complaint.
        allow_duplicate=True asks excel_ops to create a NEW row even though an
        open call exists for the same SOL/bank (needs the excel_ops change).
        Returns "unsupported" if excel_ops does not accept that argument yet."""
        kwargs = dict(sender_email=sender_email, entry_id=entry_id)
        if allow_duplicate:
            kwargs["allow_duplicate"] = True
        try:
            return write_complaint(bank, sol, m.ReceivedTime, subj, nature,
                                   self.cache, **kwargs)
        except TypeError as e:
            if allow_duplicate and "allow_duplicate" in str(e):
                write_to_log(SKIP_LOG,
                    "excel_ops.write_complaint has no allow_duplicate arg yet - "
                    f"falling back to reminder: sol={sol} bank={bank}")
                return "unsupported"
            raise

    # ══ OFFLINE SITE FOLLOW-UP (ask original sender after 12 h) ════════════════
    OFFLINE_CONFIRM_HOURS = 12     # ask sender this many hours after complaint
    OFFLINE_MAX_AGE_HOURS = 72     # too stale -> do not ask any more
    OFFLINE_SEND_START_HR = 9      # only send between 09:00 ...
    OFFLINE_SEND_END_HR   = 19     # ... and 19:00 (otherwise waits)
    OFFLINE_DAILY_CAP     = 25     # max follow-up emails per day (rest wait for next day)
    _OFFLINE_RX = re.compile(r"off[\s\-_]?line|not\s+online", re.I)

    def _is_offline_fault(self, nature):
        return bool(self._OFFLINE_RX.search(str(nature or "")))

    def _offline_file(self):
        base = _os.path.dirname(_os.path.abspath(PROCESSED_IDS_FILE))
        return _os.path.join(base, "offline_followups.json")

    def _load_offline(self):
        try:
            with open(self._offline_file(), "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _save_offline(self, data):
        path = self._offline_file()
        tmp  = path + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=1)
                f.flush()
                _os.fsync(f.fileno())
            _os.replace(tmp, path)
        except Exception as e:
            write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP SAVE FAIL: {e}")

    def _register_offline_followup(self, sol, bank, nature, sender_email, received):
        """Remember who raised an OFFLINE complaint so we can ask them after 12 h."""
        try:
            sender_email = (sender_email or "").strip().lower()
            if not sender_email or sender_email == MY_EMAIL.lower():
                write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP: no usable sender for sol={sol} bank={bank}")
                return
            try:
                ex = find_open_complaint(sol, bank)
            except Exception:
                ex = None
            comp_no = str((ex or {}).get("comp_no") or "")
            try:
                raised = strip_tz(received)
            except Exception:
                raised = datetime.now()
            key  = f"{norm_sol(sol)}|{norm_bank(bank)}|{raised.strftime('%Y%m%d%H%M%S')}"
            data = self._load_offline()
            if key in data:
                return
            data[key] = {
                "sol": str(sol), "bank": str(bank), "comp_no": comp_no,
                "nature": str(nature), "sender_email": sender_email,
                "raised_at": raised.isoformat(), "status": "pending", "attempts": 0,
            }
            self._save_offline(data)
            write_to_log(AUDIT_LOG,
                f"OFFLINE FOLLOWUP QUEUED: comp={comp_no or '?'} sol={sol} bank={bank} "
                f"sender={sender_email} due after {self.OFFLINE_CONFIRM_HOURS}h")
        except Exception as e:
            write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP REGISTER ERROR: {e}")

    # ── helpers for the confirmation e-mail chain ─────────────────────────────
    _CHAIN_DIVIDERS = ['border-top:solid #b5c4df', 'border-top:solid #e1e1e1',
                       'border-top: solid #b5c4df', 'bordertopcolor']

    def _rcp_smtp(self, rcp):
        """Real SMTP address of an Outlook recipient (works for Exchange users too)."""
        try:
            ae = rcp.AddressEntry
            if ae is not None and str(getattr(ae, "Type", "")).upper() == "EX":
                u = ae.GetExchangeUser()
                if u is not None and u.PrimarySmtpAddress:
                    return str(u.PrimarySmtpAddress).strip()
        except Exception:
            pass
        try:
            v = rcp.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x39FE001E")
            if v:
                return str(v).strip()
        except Exception:
            pass
        return str(getattr(rcp, "Address", "") or "").strip()

    def _dispatch_cc_list(self, original, sender_email):
        """Everyone on Ujjwal's dispatch (2nd) e-mail - its To (manager) AND its CC -
        minus the original sender (he goes in To of the confirmation) and minus ourselves."""
        skip = {str(sender_email).lower(), MY_EMAIL.lower(), "ujjwal@angindia.in"}
        out, seen = [], set()
        try:
            rcps = original.Recipients
            for i in range(1, rcps.Count + 1):
                r = rcps.Item(i)
                if r.Type not in (1, 2):  # 1 = olTo, 2 = olCC
                    continue
                a = self._rcp_smtp(r)
                if not a or "@" not in a:
                    continue
                k = a.lower()
                if k in skip or k in seen:
                    continue
                seen.add(k)
                out.append(a)
        except Exception as e:
            write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP CC read error: {e}")
        return out

    def _reply_in_chain(self, original, our_content):
        """Same chain as the reminder: [our mail] + [Ujjwal's dispatch] + [original complaint chain]."""
        reply = original.ReplyAll()
        dispatch_html = str(original.HTMLBody)
        dlo = dispatch_html.lower()

        def divider_pos(html, lo):
            for marker in self._CHAIN_DIVIDERS:
                pos = lo.find(marker)
                if pos != -1:
                    ds = lo.rfind('<div', 0, pos)
                    if ds != -1:
                        return ds
            return -1

        dpos = divider_pos(dispatch_html, dlo)
        dispatch_content = dispatch_html[:dpos] if dpos != -1 else dispatch_html

        sender_name = str(original.SenderName or "Ujjwal Chaudhary")
        try:
            sender_addr = self.get_smtp(original)
        except Exception:
            sender_addr = "ujjwal@angindia.in"
        st = original.SentOn
        st = st.strftime("%d %B %Y %H:%M") if hasattr(st, "strftime") else str(st)
        envelope = (
            "<div style='border:none;border-top:solid #B5C4DF 1.0pt;padding:3.0pt 0cm 0cm 0cm'>"
            "<p><b><span style='font-size:10.0pt;font-family:\"Segoe UI\",sans-serif'>From:</span></b> "
            "<span style='font-size:10.0pt;font-family:\"Segoe UI\",sans-serif'>"
            f"{sender_name} [{sender_addr}]<br><b>Sent:</b> {st}<br>"
            f"<b>To:</b> {original.To or ''}<br><b>Cc:</b> {original.CC or ''}<br>"
            f"<b>Subject:</b> {original.Subject or ''}</span></p></div>")
        dispatch_content = envelope + dispatch_content

        existing = reply.HTMLBody
        elo = existing.lower()
        epos = divider_pos(existing, elo)
        body_pos = elo.find('<body')
        tag_end = existing.find('>', body_pos) + 1 if body_pos != -1 else 0
        if epos != -1:
            reply.HTMLBody = existing[:tag_end] + our_content + dispatch_content + existing[epos:]
        else:
            reply.HTMLBody = existing[:tag_end] + our_content + dispatch_content + existing[tag_end:]
        return reply

    def _send_offline_confirmation(self, outlook, rec, comp_no, ex):
        """3rd mail of the chain: [1] original sender's complaint, [2] Ujjwal's dispatch,
        [3] this confirmation -> To = original sender, CC = CC list of the dispatch mail."""
        try:
            fmt = lambda v: v.strftime("%d-%b-%Y") if hasattr(v, "strftime") else str(v or "")
            raised = datetime.fromisoformat(rec["raised_at"]).strftime("%d %B %Y %H:%M")
            bank, sol = rec["bank"], rec["sol"]
            sender = rec["sender_email"]
            content = f"""
            <div style="font-family:Calibri,sans-serif;font-size:11pt;">
            <p>Dear Sir/Madam,</p>
            <p>The below site was reported <b>OFFLINE</b> on {raised}
            (Complaint No. <b>{comp_no}</b>).<br>
            Kindly confirm whether the site is now <b>back online</b>.</p>
            <p>Please reply with <b>ONLINE</b> if the site is working,
            or <b>STILL OFFLINE</b> if the issue continues.</p>
            <table border="1" style="border-collapse:collapse;text-align:center;border:1px solid #999;">
            <tr style="background-color:#FCE4D6;font-weight:bold;">
            <td style="padding:5px;">Complaint No.</td><td>Branch</td><td>Sol.Id/ATM ID</td>
            <td>City</td><td>Address</td><td>Fault</td><td>Received Date</td></tr>
            <tr><td style="padding:5px;font-weight:bold;">{comp_no}</td>
            <td>{bank}</td><td>{sol}</td><td>{(ex or {}).get('city', '')}</td>
            <td>{(ex or {}).get('address', '')}</td><td>{rec.get('nature', '')}</td>
            <td>{fmt((ex or {}).get('received_date'))}</td></tr></table><br>
            <p>Thanks &amp; Regards<br><b>Ujjwal Chaudhary</b><br>6395900373</p>
            </div>"""

            original = None
            try:
                original = self._find_original_dispatch_in_sent(outlook, comp_no)
            except Exception as e:
                write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP dispatch lookup error {comp_no}: {e}")

            if original is not None:
                mail = self._reply_in_chain(original, content)
                mail.Subject = f"Site Status Confirmation: {original.Subject}"
                cc = self._dispatch_cc_list(original, sender)
                mail.To = sender
                mail.CC = "; ".join(cc)
                write_to_log(AUDIT_LOG,
                    f"OFFLINE FOLLOWUP CHAIN: {comp_no} To={sender} CC={len(cc)} addresses")
            else:
                # No dispatch mail (e.g. MasterData miss) -> plain mail to the sender only
                write_to_log(SKIP_LOG,
                    f"OFFLINE FOLLOWUP: dispatch not found for {comp_no}, sending plain mail to sender only")
                mail = outlook.CreateItem(0)
                mail.To = sender
                mail.Subject = f"Site Status Confirmation - {comp_no} - {bank} {sol}"
                mail.HTMLBody = content
            try:
                mail.Send()
            except Exception as se:
                err = str(se)
                if not any(c in err for c in ["-2147221238", "-2147352567"]):
                    raise
            return True
        except Exception as e:
            write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP SEND FAIL: comp={comp_no} err={e}")
            return False

    def process_offline_followups(self):
        """Called every poll cycle. Sends the 12-hour 'is the site online?' mail."""
        now = datetime.now()
        if not (self.OFFLINE_SEND_START_HR <= now.hour < self.OFFLINE_SEND_END_HR):
            return
        data = self._load_offline()
        pending = [(k, v) for k, v in data.items() if v.get("status") == "pending"]
        if not pending:
            return
        pending.sort(key=lambda kv: kv[1].get("raised_at", ""))   # oldest first
        today_str  = now.strftime("%Y-%m-%d")
        today_sent = sum(1 for v in data.values()
                         if v.get("status") == "sent"
                         and str(v.get("sent_at", ""))[:10] == today_str)
        if today_sent >= self.OFFLINE_DAILY_CAP:
            return
        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
        except Exception:
            return

        changed = False
        for key, rec in pending:
            try:
                raised = datetime.fromisoformat(rec["raised_at"])
            except Exception:
                rec["status"] = "bad_record"; changed = True; continue

            age_h = (now - raised).total_seconds() / 3600.0
            if age_h < self.OFFLINE_CONFIRM_HOURS:
                continue
            if age_h > self.OFFLINE_MAX_AGE_HOURS:
                rec["status"] = "expired"; changed = True; continue

            try:
                ex = find_open_complaint(rec["sol"], rec["bank"])
            except Exception as e:
                write_to_log(SKIP_LOG, f"OFFLINE FOLLOWUP LOOKUP RETRY: {key} err={e}")
                continue
            if not ex or not ex.get("comp_no"):
                rec["status"] = "closed_before_followup"; changed = True
                write_to_log(AUDIT_LOG, f"OFFLINE FOLLOWUP SKIP (already closed): {key}")
                continue

            if today_sent >= self.OFFLINE_DAILY_CAP:
                break   # cap reached - remaining stay pending for tomorrow
            comp_no = rec.get("comp_no") or str(ex["comp_no"])
            rec["comp_no"] = comp_no
            if self._send_offline_confirmation(outlook, rec, comp_no, ex):
                rec["status"]  = "sent"
                rec["sent_at"] = now.isoformat()
                today_sent += 1
                write_to_log(AUDIT_LOG,
                    f"OFFLINE FOLLOWUP SENT: {comp_no} -> {rec['sender_email']} (age {age_h:.1f}h)")
                print(f"  [OFFLINE] Confirmation sent: {comp_no} -> {rec['sender_email']}")
            else:
                rec["attempts"] = rec.get("attempts", 0) + 1
                if rec["attempts"] >= 3:
                    rec["status"] = "failed"
            changed = True
        if changed:
            self._save_offline(data)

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
                    except Exception: break

                    if m.EntryID in self.processed_entry_ids:
                        continue

                    try:
                        received = strip_tz(m.ReceivedTime)
                        if received < cutoff:
                            self.processed_entry_ids.add(m.EntryID)
                            continue
                    except Exception:
                        self.processed_entry_ids.add(m.EntryID)
                        continue

                    try:
                        result = self._process_single(m)
                    except Exception as e:
                        print(f"  Item error (skipping): {e}")
                        self._mark_done(m.EntryID)
                        continue

                    if result in ("done", "skip"):
                        self._mark_done(m.EntryID)
                    elif result == "failed":
                        self._increment_retry(m.EntryID, str(m.Subject), "", "", "write failed")
                    elif result == "incomplete":
                        self._increment_retry(m.EntryID, str(m.Subject), "", "", "comp no empty")

                self.process_pending_dispatch()
                self.process_reminders()
                self.process_offline_followups()
                time.sleep(15)

            except Exception as e:
                print(f"  Loop Intercept Exception: {e}")
                time.sleep(5)


# ── ENTRY POINT ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    force_remind = "--remind" in sys.argv

    system = ANGComplaintSystem()

    if "--offline-now" in sys.argv:
        # Test mode: send due offline confirmations immediately (ignores the
        # 12h wait and the 9-19 window; the daily cap still applies), then exit.
        system.OFFLINE_CONFIRM_HOURS = 0
        system.OFFLINE_SEND_START_HR = 0
        system.OFFLINE_SEND_END_HR   = 24
        data = system._load_offline()
        print(f"  Queue file: {system._offline_file()}")
        print(f"  Entries: {len(data)}")
        system.process_offline_followups()
        data = system._load_offline()
        from collections import Counter
        print("  Status counts:", dict(Counter(v.get("status") for v in data.values())))
        sys.exit(0)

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
