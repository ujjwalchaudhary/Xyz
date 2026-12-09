#!/usr/bin/env python3
"""
IIFL Eye portal — close ticket from closing email + visit-report PDF.

Flow (same idea as I-Maintain WIP automation):
  1. Parse closing email  -> BM code, close intent
  2. Parse attached PDF   -> engineer name, customer/BM name, remarks
  3. Dry-run: print payload only (default, safe)
  4. Live: search ticket on portal by BM code only (e.g. BM4817), accept (Note: Engineer visited), Close ticket -> Engineer visited branch, fill fields, attach PDF, Request closure

Login:
  - Chrome auto-launches with --remote-debugging-port=9222 (same as I-Maintain pull)
  - You only complete vendor login + OTP in the opened window

Credentials: set via environment or iifl_config.env (never commit real secrets).
  IIFL_VENDOR_CODE=VND-003
  IIFL_PASSWORD=...
  IIFL_OTP_EMAIL=ujjwal@angindia.in

Usage:
  python iifl_close_ticket.py --pdf report.pdf --email-file mail.txt --dry-run
  python iifl_close_ticket.py --pdf report.pdf --email-file mail.txt --live
  python iifl_close_ticket.py --pdf report.pdf --bm BM4817 --dry-run
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import time
import socket
import subprocess
import shutil
from dataclasses import dataclass, asdict, field
from datetime import datetime
from pathlib import Path
from typing import Optional

# ── optional deps ────────────────────────────────────────────────────────────
try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait, Select
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.common.keys import Keys
except ImportError:
    webdriver = None

# ── config ───────────────────────────────────────────────────────────────────
PORTAL_LOGIN = "https://iifleye.iifl.com/vendor/login"
PORTAL_TICKETS = "https://iifleye.iifl.com/vendor/tickets"
CDP_PORT = int(os.environ.get("IIFL_CDP_PORT", "9222"))
DEFAULT_REMARKS = "Engineer visited the Branch"
ACCEPT_NOTE = "Engineer visited"   # typed in Note* when accepting the ticket
LOG_DIR = Path(os.environ.get("IIFL_LOG_DIR", r"C:\mimo\iifl_logs"))
CONFIG_ENV = Path(__file__).resolve().parent / "iifl_config.env"


def load_env_file(path: Path = CONFIG_ENV) -> None:
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k, v = k.strip(), v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


load_env_file()


def log(msg: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line)
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        with open(LOG_DIR / "iifl_close.log", "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


# ── data ─────────────────────────────────────────────────────────────────────
@dataclass
class ClosePayload:
    bm_code: str = ""
    sol_id: str = ""
    engineer_name: str = ""
    engineer_emp: str = ""
    engineer_phone: str = ""
    customer_name: str = ""  # branch manager / customer on report
    customer_emp: str = ""
    customer_phone: str = ""
    engineer_remarks: str = ""
    customer_remarks: str = ""
    portal_remarks: str = DEFAULT_REMARKS
    address: str = ""
    epms_id: str = ""
    report_datetime: str = ""
    pdf_path: str = ""
    email_subject: str = ""
    close_intent: bool = False
    source_notes: list = field(default_factory=list)

    def ok_for_portal(self) -> tuple[bool, str]:
        if not self.bm_code:
            return False, "missing BM code"
        if not self.pdf_path or not Path(self.pdf_path).is_file():
            return False, "missing PDF visit report"
        if not self.engineer_name:
            return False, "missing engineer name from PDF"
        return True, "ok"


# ── parsers ──────────────────────────────────────────────────────────────────
BM_RE = re.compile(r"\b(?:IIFL[-\s]?)?(BM\s*[-_]?\s*\d{3,6})\b", re.I)
BM_NORM = re.compile(r"BM\s*[-_]?\s*(\d{3,6})", re.I)

CLOSE_KW = (
    "KINDLY CLOSE", "PLEASE CLOSE", "CLOSE THE CALL", "CLOSE THE TICKET",
    "ISSUE HAS BEEN RESOLVED", "ISSUE RESOLVED", "ENGINEER VISITED",
    "AS PER HIS REPORT", "AS PER THE REPORT", "RESOLVED. KINDLY CLOSE",
)


def normalize_bm(raw: str) -> str:
    if not raw:
        return ""
    m = BM_NORM.search(raw.replace(" ", ""))
    if m:
        return f"BM{m.group(1)}"
    m = BM_NORM.search(raw)
    if m:
        return f"BM{m.group(1)}"
    return raw.strip().upper().replace(" ", "").replace("_", "")


def parse_email_text(text: str, subject: str = "") -> dict:
    """Extract BM + close intent from closing email body/subject."""
    blob = f"{subject or ''}\n{text or ''}"
    upper = blob.upper()
    bm = ""
    for m in BM_RE.finditer(blob):
        bm = normalize_bm(m.group(1))
        if bm:
            break
    # Also: standalone BM4817 in table rows
    if not bm:
        m = re.search(r"(?m)^\s*(BM\d{3,6})\s*$", blob)
        if m:
            bm = normalize_bm(m.group(1))
    close_intent = any(k in upper for k in CLOSE_KW)
    return {
        "bm_code": bm,
        "close_intent": close_intent,
        "subject": subject or "",
    }


def _pdf_text(pdf_path: str) -> str:
    if pdfplumber is None:
        raise RuntimeError("pdfplumber not installed. Run: pip install pdfplumber")
    parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            parts.append(page.extract_text() or "")
    return "\n".join(parts)


def parse_visit_pdf(pdf_path: str) -> dict:
    """Extract engineer / customer / BM / remarks from ANG ePMS visit report PDF."""
    text = _pdf_text(pdf_path)
    out = {
        "sol_id": "",
        "bm_code": "",
        "engineer_name": "",
        "engineer_emp": "",
        "engineer_phone": "",
        "customer_name": "",
        "customer_emp": "",
        "customer_phone": "",
        "engineer_remarks": "",
        "customer_remarks": "",
        "address": "",
        "epms_id": "",
        "report_datetime": "",
        "raw_len": len(text),
    }

    def grab(patterns, flags=re.I):
        for p in patterns:
            m = re.search(p, text, flags)
            if m:
                return (m.group(1) or "").strip()
        return ""

    sol = grab([r"SOL\s*ID\s+([A-Z0-9\-]+)", r"SOL\s*ID\s*[:\-]?\s*(IIFL[-\s]?BM\s*\d+)"])
    out["sol_id"] = sol
    if sol:
        out["bm_code"] = normalize_bm(sol)
    if not out["bm_code"]:
        m = BM_RE.search(text)
        if m:
            out["bm_code"] = normalize_bm(m.group(1))

    out["engineer_name"] = grab([
        r"ENGINEER\s*NAME\s+([A-Za-z][A-Za-z .]+?)(?:\n|EMP\s*CODE)",
        r"ENGINEER\s*NAME\s*[:\-]?\s*([A-Za-z][A-Za-z .]{2,40})",
    ])
    # EMP CODE under engineer (first EMP CODE)
    emps = re.findall(r"EMP\s*CODE\s+([A-Za-z0-9]+)", text, re.I)
    phones = re.findall(r"CONTACT\s*NO\.?\s*([0-9]{10})", text, re.I)
    if emps:
        out["engineer_emp"] = emps[0]
    if len(emps) > 1:
        out["customer_emp"] = emps[1]
    if phones:
        out["engineer_phone"] = phones[0]
    if len(phones) > 1:
        out["customer_phone"] = phones[1]

    out["customer_name"] = grab([
        r"CUSTOMER\s*NAME\s+([A-Za-z][A-Za-z .]+?)(?:\n|EMP\s*CODE)",
        r"CUSTOMER\s*NAME\s*[:\-]?\s*([A-Za-z][A-Za-z .]{2,40})",
    ])
    out["engineer_remarks"] = grab([
        r"ENGINEER\s*REMARKS\s*:?\s*(.+?)(?:\n\s*CUSTOMER|\n\s*EMP\s*CODE|$)",
    ])
    out["customer_remarks"] = grab([
        r"CUSTOMER\s*REMARKS\s*:?\s*(.+?)(?:\n|$)",
    ])
    out["address"] = grab([
        r"ADDRESS\s+(.+?)(?:\n\s*SOL\s*ID|\n\s*SYSTEM|\n)",
    ])
    out["epms_id"] = grab([r"ePMS\s*ID\s+([A-Z0-9]+)"])
    out["report_datetime"] = grab([
        r"DATE\s*AND\s*TIME\s+(\d{2}[-/][A-Za-z]{3}[-/]\d{4}\s+\d{1,2}:\d{2}:\d{2}\s*[AP]M)",
        r"DATE\s*AND\s*TIME\s+(.+?)(?:\n|$)",
    ])

    # cleanup multiline address junk
    if out["address"]:
        out["address"] = re.sub(r"\s+", " ", out["address"]).strip()
    for k in ("engineer_name", "customer_name", "engineer_remarks", "customer_remarks"):
        if out.get(k):
            out[k] = re.sub(r"\s+", " ", out[k]).strip(" :-")

    return out


def build_payload(
    pdf_path: str,
    email_text: str = "",
    subject: str = "",
    bm_override: str = "",
) -> ClosePayload:
    p = ClosePayload(pdf_path=str(Path(pdf_path).resolve()))
    notes = []

    if email_text or subject:
        em = parse_email_text(email_text, subject)
        p.email_subject = em.get("subject") or subject
        p.close_intent = bool(em.get("close_intent"))
        if em.get("bm_code"):
            p.bm_code = em["bm_code"]
            notes.append(f"BM from email: {p.bm_code}")
        if p.close_intent:
            notes.append("close intent detected in email")

    pdf = parse_visit_pdf(pdf_path)
    p.sol_id = pdf.get("sol_id") or ""
    p.engineer_name = pdf.get("engineer_name") or ""
    p.engineer_emp = pdf.get("engineer_emp") or ""
    p.engineer_phone = pdf.get("engineer_phone") or ""
    p.customer_name = pdf.get("customer_name") or ""
    p.customer_emp = pdf.get("customer_emp") or ""
    p.customer_phone = pdf.get("customer_phone") or ""
    p.engineer_remarks = pdf.get("engineer_remarks") or ""
    p.customer_remarks = pdf.get("customer_remarks") or ""
    p.address = pdf.get("address") or ""
    p.epms_id = pdf.get("epms_id") or ""
    p.report_datetime = pdf.get("report_datetime") or ""
    if pdf.get("bm_code"):
        if not p.bm_code:
            p.bm_code = pdf["bm_code"]
            notes.append(f"BM from PDF: {p.bm_code}")
        elif normalize_bm(p.bm_code) != normalize_bm(pdf["bm_code"]):
            notes.append(
                f"WARNING: email BM {p.bm_code} != PDF BM {pdf['bm_code']} — using PDF"
            )
            p.bm_code = pdf["bm_code"]

    if bm_override:
        p.bm_code = normalize_bm(bm_override)
        notes.append(f"BM override: {p.bm_code}")

    # Portal remarks: fixed phrase + optional PDF remark
    if p.engineer_remarks:
        p.portal_remarks = f"{DEFAULT_REMARKS}. {p.engineer_remarks}"
    else:
        p.portal_remarks = DEFAULT_REMARKS

    # If no email, still treat as closable when PDF is a completed visit report
    if not email_text and p.engineer_name and p.bm_code:
        p.close_intent = True
        notes.append("no email — PDF visit report treated as close source")

    p.source_notes = notes
    return p


# ── chrome auto-launch (same pattern as I-Maintain pull) ─────────────────────
def _find_chrome():
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""),
                     r"Google\Chrome\Application\chrome.exe"),
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    found = shutil.which("chrome") or shutil.which("chrome.exe")
    if found and os.path.isfile(found):
        return found
    try:
        import winreg
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                key = winreg.OpenKey(
                    root,
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe",
                )
                val, _ = winreg.QueryValueEx(key, "")
                if os.path.isfile(val):
                    return val
            except OSError:
                pass
    except ImportError:
        pass
    return None


def _port_open(port, host="127.0.0.1"):
    try:
        with socket.create_connection((host, port), timeout=2):
            return True
    except (OSError, ConnectionRefusedError, TimeoutError):
        return False


def _kill_chrome():
    subprocess.run(["taskkill", "/F", "/IM", "chrome.exe"], capture_output=True)
    time.sleep(2)


def ensure_chrome(port=None, max_wait=30, kill_existing=True):
    """Ensure Chrome is running with --remote-debugging-port. Auto-launches if needed."""
    port = port or CDP_PORT
    if _port_open(port):
        log(f"Chrome debug port {port} already open")
        return "existing"

    chrome = _find_chrome()
    if not chrome:
        log("ERROR: Google Chrome not found. Install Chrome or add it to PATH.")
        return None

    log(f"Found Chrome: {chrome}")
    if kill_existing:
        log("Closing existing Chrome...")
        _kill_chrome()

    # Separate profile so CDP works reliably on Windows (same as I-Maintain)
    debug_profile = os.path.join(
        os.environ.get("TEMP", r"C:\temp"), "chrome-iifl-cdp"
    )
    os.makedirs(debug_profile, exist_ok=True)

    log(f"Launching Chrome (port {port})...")
    try:
        subprocess.Popen(
            [
                chrome,
                f"--remote-debugging-port={port}",
                f"--user-data-dir={debug_profile}",
                "--no-first-run",
                "--no-default-browser-check",
                PORTAL_LOGIN,
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception as e:
        log(f"ERROR launching Chrome: {e}")
        return None

    for _ in range(max_wait):
        if _port_open(port):
            log("Chrome ready")
            return chrome
        time.sleep(1)

    log(f"ERROR: Chrome port {port} not open after {max_wait}s")
    log(f'  Manually run: "{chrome}" --remote-debugging-port={port} --user-data-dir="{debug_profile}"')
    return None


def ensure_logged_in_iifl(driver, timeout=300):
    """Open login if needed; wait until user completes vendor login + OTP."""
    url = (driver.current_url or "").lower()
    if "tickets" in url and "login" not in url:
        return True

    log("Navigating to IIFL login...")
    try:
        driver.get(PORTAL_LOGIN)
    except Exception:
        pass
    time.sleep(2)

    # Best-effort pre-fill vendor code / password from env
    vendor = os.environ.get("IIFL_VENDOR_CODE", "VND-003")
    password = os.environ.get("IIFL_PASSWORD", "")
    try:
        # common patterns — ignore failures
        for sel in ("select", "select[name*='vendor' i]", "select[id*='vendor' i]"):
            try:
                from selenium.webdriver.support.ui import Select as _Select
                for el in driver.find_elements(By.CSS_SELECTOR, sel):
                    try:
                        s = _Select(el)
                        for opt in s.options:
                            if vendor.upper() in (opt.text or "").upper() or vendor.upper() in (opt.get_attribute("value") or "").upper():
                                s.select_by_visible_text(opt.text)
                                break
                    except Exception:
                        continue
            except Exception:
                pass
        if password:
            for sel in ("input[type='password']", "input[name*='pass' i]", "input[id*='pass' i]"):
                els = driver.find_elements(By.CSS_SELECTOR, sel)
                if els:
                    els[0].clear()
                    els[0].send_keys(password)
                    break
    except Exception:
        pass

    print()
    print("  " + "=" * 56)
    print("  Complete login in the Chrome window:")
    print("    1. Vendor code: VND-003 (dropdown)")
    print("    2. Enter password (if not pre-filled)")
    print("    3. Enter OTP sent to ujjwal@angindia.in")
    print("    4. Wait until Tickets page is visible")
    print("  " + "=" * 56)
    print(f"\n  Waiting for login (max {timeout // 60} min)...")

    for _ in range(timeout):
        try:
            u = (driver.current_url or "").lower()
            if "login" not in u and ("ticket" in u or "vendor" in u or "dashboard" in u):
                log("Logged in (URL no longer login)")
                return True
            # also accept cookies / session if tickets link exists
            if driver.find_elements(By.CSS_SELECTOR, "a[href*='ticket' i], table tbody tr"):
                if "login" not in u:
                    log("Logged in (tickets UI visible)")
                    return True
        except Exception:
            pass
        time.sleep(1)

    log("TIMEOUT waiting for IIFL login")
    return False


# ── selenium / portal ────────────────────────────────────────────────────────
def attach_chrome(port: int = CDP_PORT):
    if webdriver is None:
        raise RuntimeError("selenium not installed. Run: pip install selenium")
    if not ensure_chrome(port=port):
        raise RuntimeError(
            f"Could not start/attach Chrome on port {port}. "
            "Close all Chrome windows and try again."
        )
    opts = Options()
    opts.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
    driver = webdriver.Chrome(options=opts)
    return driver


def find_ticket_card(driver, bm_code: str):
    """Return the full ticket CARD (has MNL id + Accept/View button) for a BM code."""
    want = re.sub(r"[\s\-_]", "", bm_code.upper())
    id_re = re.compile(r"\b[A-Z]{1,5}-\d{3,}\b")  # MNL-28959, N-42787, ...
    action_xp = (
        ".//*[self::button or @role='button'][starts-with(normalize-space(.),'Accept') "
        "or starts-with(normalize-space(.),'View')]"
    )
    xp = (
        f"//*[not(self::script) and not(self::style) and "
        f"contains(translate(normalize-space(text()),'bm','BM'),'{bm_code.upper()}')]"
    )
    try:
        hits = driver.find_elements(By.XPATH, xp)
    except Exception:
        return None
    for el in hits:
        try:
            if not el.is_displayed():
                continue
            if want not in re.sub(r"[\s\-_]", "", (el.text or "").upper()):
                continue
            node, fallback = el, None
            for _ in range(10):
                ids = set(id_re.findall(node.text or ""))
                if len(ids) >= 2:      # climbed into the list container
                    break
                if ids:
                    fallback = fallback or node
                if node.find_elements(By.XPATH, action_xp):
                    # full card: has its Accept/View button and only one ticket in it
                    return node
                node = node.find_element(By.XPATH, "..")
            if fallback is not None:
                return fallback
        except Exception:
            continue
    return None


def safe_click(driver, el) -> None:
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.3)
        el.click()
    except Exception:
        driver.execute_script("arguments[0].click();", el)


def wait_xpath(driver, xp: str, timeout: int = 10, enabled: bool = False, root=None):
    """Poll for the first displayed (and optionally enabled) element matching xp."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            for el in (root or driver).find_elements(By.XPATH, xp):
                if el.is_displayed() and (el.is_enabled() or not enabled):
                    return el
        except Exception:
            pass
        time.sleep(0.5)
    return None


def set_text(driver, el, value: str) -> None:
    safe_click(driver, el)
    try:
        el.send_keys(Keys.CONTROL, "a")
        el.send_keys(Keys.DELETE)
    except Exception:
        pass
    el.send_keys(value)


def find_search_box(driver, timeout: int = 20):
    """Find a visible search input; waits for load and checks iframes."""
    selectors = (
        "input[type='search']",
        "input[placeholder*='Search' i]",
        "input[placeholder*='BM' i]",
        "input[aria-controls]",              # DataTables
        ".dataTables_filter input",
        "input[name*='search' i]",
        "input[id*='search' i]",
        "input[type='text']",
        "input.form-control",
    )

    def _scan():
        for sel in selectors:
            try:
                for el in driver.find_elements(By.CSS_SELECTOR, sel):
                    if el.is_displayed() and el.is_enabled():
                        return el
            except Exception:
                continue
        return None

    end = time.time() + timeout
    while time.time() < end:
        driver.switch_to.default_content()
        el = _scan()
        if el:
            return el
        # try each iframe
        for fr in driver.find_elements(By.CSS_SELECTOR, "iframe"):
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(fr)
                el = _scan()
                if el:
                    return el
            except Exception:
                continue
        driver.switch_to.default_content()
        time.sleep(1)
    return None


def portal_search_and_close(driver, payload: ClosePayload, do_close: bool = False) -> dict:
    """
    Assumes browser session is already logged into IIFL vendor portal.
    Selectors are best-effort — adjust after first live inspection (see --inspect).
    """
    result = {
        "ok": False,
        "bm": payload.bm_code,
        "step": "",
        "message": "",
        "ticket_hint": "",
    }
    wait = WebDriverWait(driver, 20)

    def step(s):
        result["step"] = s
        log(f"PORTAL: {s}")

    try:
        step("open tickets page")
        driver.get(PORTAL_TICKETS)
        time.sleep(3)

        # Detect login redirect
        if "login" in (driver.current_url or "").lower():
            result["message"] = "Not logged in — open Chrome with CDP and login first (OTP)"
            return result

        # Search ONLY by BM code (e.g. BM4817) — never the full SOL ID
        terms = [payload.bm_code]

        def _norm(x: str) -> str:
            return re.sub(r"[\s\-_]", "", (x or "").upper())

        wanted = {_norm(t) for t in terms}
        target = None

        for term in terms:
            step(f"search {term}")
            search = find_search_box(driver)
            if not search:
                result["message"] = "Search box not found — run with --inspect and update selectors"
                return result

            try:
                search.clear()
            except Exception:
                pass
            # Ctrl+A + Delete is more reliable than clear() on JS tables
            try:
                search.send_keys(Keys.CONTROL, "a")
                search.send_keys(Keys.DELETE)
            except Exception:
                pass
            search.send_keys(term)
            search.send_keys(Keys.ENTER)
            time.sleep(2.5)

            step("locate ticket card")
            # Portal shows tickets as CARDS (MNL-xxxxx + BM chip), not table rows.
            # Find the BM chip text, then climb to the card that holds the MNL ticket id.
            end_wait = time.time() + 12
            while time.time() < end_wait and not target:
                target = find_ticket_card(driver, term)
                if not target:
                    time.sleep(1)
            if target:
                break
            log(f"PORTAL: no row matched for '{term}'")

        if not target:
            result["message"] = f"No ticket card found for {' / '.join(terms)}"
            return result

        result["ticket_hint"] = (target.text or "")[:200].replace("\n", " | ")
        log(f"PORTAL: row = {result['ticket_hint']}")

        if not do_close:
            result["ok"] = True
            result["message"] = "DRY-RUN portal: found row, not accepting/closing"
            return result

        def fail(msg: str) -> dict:
            result["message"] = msg
            log(f"PORTAL: FAILED at '{result['step']}' — {msg}")
            return result

        engineer_name = payload.engineer_name
        csr_name = payload.customer_name            # branch person who signed the PDF
        description = payload.engineer_remarks or payload.portal_remarks or DEFAULT_REMARKS

        # ---- Step 4/5: open ticket -> Accept (if not yet accepted) ----
        step("open ticket / accept")
        accept_btn = None
        try:
            btns = target.find_elements(
                By.XPATH,
                ".//*[self::button or @role='button'][starts-with(normalize-space(.),'Accept')]",
            )
            accept_btn = next((b for b in btns if b.is_displayed()), None)
        except Exception:
            pass

        if accept_btn is not None:
            safe_click(driver, accept_btn)
            time.sleep(1)

            # ---- Step 6: Note* = "Engineer visited" then click "Accept ticket" ----
            step("write note + Accept ticket")
            note = wait_xpath(driver, "//textarea[contains(@placeholder,'Engineer dispatched')]", 10) \
                or wait_xpath(driver, "//textarea", 5)
            if note is None:
                return fail("Accept panel Note box not found")
            set_text(driver, note, ACCEPT_NOTE)
            time.sleep(0.5)
            acc = wait_xpath(driver, "//button[normalize-space(.)='Accept ticket']", 10, enabled=True)
            if acc is None:
                return fail("'Accept ticket' button not found / not enabled")
            safe_click(driver, acc)
            time.sleep(2)
        else:
            log("PORTAL: no Accept button on card (already accepted?) — opening with View")
            try:
                view = target.find_element(
                    By.XPATH,
                    ".//*[self::button or @role='button' or self::a][starts-with(normalize-space(.),'View')]",
                )
                safe_click(driver, view)
            except Exception:
                safe_click(driver, target)
            time.sleep(1.5)

        # ---- Close ticket button (detail panel) ----
        step("click Close ticket")
        close_btn = wait_xpath(driver, "//button[normalize-space(.)='Close ticket']", 15, enabled=True)
        if close_btn is None:
            # card may have turned into View after accept — open it
            card = find_ticket_card(driver, payload.bm_code)
            if card is not None:
                try:
                    view = card.find_element(
                        By.XPATH,
                        ".//*[self::button or @role='button' or self::a][starts-with(normalize-space(.),'View')]",
                    )
                    safe_click(driver, view)
                except Exception:
                    safe_click(driver, card)
                close_btn = wait_xpath(driver, "//button[normalize-space(.)='Close ticket']", 10, enabled=True)
        if close_btn is None:
            return fail("'Close ticket' button not found")
        safe_click(driver, close_btn)
        time.sleep(1)

        # ---- Step 7: Engineer visited branch + fields ----
        step("select Engineer visited branch")
        opt = wait_xpath(driver, "//*[normalize-space(text())='Engineer visited branch']", 10)
        if opt is None:
            return fail("'Engineer visited branch' option not found")
        safe_click(driver, opt)
        time.sleep(0.8)

        step("fill Engineer Name / CSR Authorizer / Description")
        eng_in = wait_xpath(driver, "//input[contains(@placeholder,'Who did the work')]", 10)
        if eng_in is None:
            # option may not have registered — click its parent card once more
            try:
                safe_click(driver, opt.find_element(By.XPATH, "./ancestor::*[self::label or self::button or @role='button' or @role='radio'][1]"))
            except Exception:
                pass
            eng_in = wait_xpath(driver, "//input[contains(@placeholder,'Who did the work')]", 6)
        csr_in = wait_xpath(driver, "//input[contains(@placeholder,'branch authorized')]", 5)
        desc_in = wait_xpath(driver, "//textarea[contains(@placeholder,'What was done')]", 5)
        if not (eng_in and csr_in and desc_in):
            return fail("Engineer Name / CSR Authorizer / Description fields not found")
        set_text(driver, eng_in, engineer_name)
        set_text(driver, csr_in, csr_name)
        set_text(driver, desc_in, description)
        log(f"PORTAL: engineer='{engineer_name}' csr='{csr_name}' description='{description[:60]}'")

        # ---- attach PDF (Document(s)*) ----
        step("attach PDF")
        pdf_abs = str(Path(payload.pdf_path).resolve())
        file_inputs = driver.find_elements(By.CSS_SELECTOR, "input[type='file']")
        if not file_inputs:
            return fail("file upload input not found — attach PDF manually and click Request closure")
        file_inputs[-1].send_keys(pdf_abs)
        time.sleep(2.5)
        log(f"PORTAL: attached {Path(pdf_abs).name}")

        # ---- Request closure ----
        step("click Request closure")
        req = wait_xpath(driver, "//button[normalize-space(.)='Request closure']", 15, enabled=True)
        if req is None:
            return fail("'Request closure' button not found / still disabled (a required field may be empty)")
        safe_click(driver, req)

        # verify: the Request closure button should disappear once submitted
        end_v = time.time() + 10
        submitted = False
        while time.time() < end_v:
            time.sleep(1)
            try:
                still = [b for b in driver.find_elements(By.XPATH, "//button[normalize-space(.)='Request closure']") if b.is_displayed()]
            except Exception:
                still = []
            if not still:
                submitted = True
                break
        if not submitted:
            return fail("Request closure clicked but panel is still open — check portal for validation errors")

        result["ok"] = True
        result["message"] = "closure request submitted to IIFL admin"
        log("PORTAL: closure request submitted")
        return result
    except Exception as e:
        result["message"] = f"{type(e).__name__}: {e}"
        log(f"PORTAL ERROR: {result['message']}")
        return result


def inspect_page(driver) -> None:
    """Print URL, title, inputs — for fixing selectors on live portal."""
    print("URL:", driver.current_url)
    print("Title:", driver.title)
    print("iframes:", len(driver.find_elements(By.CSS_SELECTOR, "iframe")))
    print("--- inputs ---")
    for el in driver.find_elements(By.CSS_SELECTOR, "input, select, textarea, button"):
        try:
            tag = el.tag_name
            info = {
                "tag": tag,
                "type": el.get_attribute("type"),
                "name": el.get_attribute("name"),
                "id": el.get_attribute("id"),
                "placeholder": el.get_attribute("placeholder"),
                "text": (el.text or "")[:60],
                "class": (el.get_attribute("class") or "")[:60],
                "visible": el.is_displayed(),
            }
            print(info)
        except Exception:
            pass


# ── CLI ──────────────────────────────────────────────────────────────────────
def main(argv=None):
    ap = argparse.ArgumentParser(description="IIFL portal close ticket from email + visit PDF")
    ap.add_argument("--pdf", required=True, help="Path to visit report PDF")
    ap.add_argument("--email-file", default="", help="Path to closing email .txt")
    ap.add_argument("--subject", default="", help="Email subject (optional)")
    ap.add_argument("--bm", default="", help="Override BM code e.g. BM4817")
    ap.add_argument("--dry-run", action="store_true", default=True,
                    help="Parse only / find ticket, do not close (default)")
    ap.add_argument("--live", action="store_true",
                    help="Actually accept/fill/close on portal (requires logged-in Chrome CDP)")
    ap.add_argument("--portal-find", action="store_true",
                    help="With Chrome CDP: search BM on portal but do not close")
    ap.add_argument("--inspect", action="store_true",
                    help="Dump page fields from current Chrome tab (selectors)")
    ap.add_argument("--cdp-port", type=int, default=CDP_PORT)
    args = ap.parse_args(argv)

    if args.live:
        args.dry_run = False

    pdf = Path(args.pdf)
    if not pdf.is_file():
        log(f"ERROR: PDF not found: {pdf}")
        return 2

    email_text = ""
    subject = args.subject or ""
    if args.email_file:
        ef = Path(args.email_file)
        if not ef.is_file():
            log(f"ERROR: email file not found: {ef}")
            return 2
        raw = ef.read_text(encoding="utf-8", errors="ignore")
        # split subject if file is full .eml-like
        if not subject:
            m = re.search(r"(?im)^Subject:\s*(.+)$", raw)
            if m:
                subject = m.group(1).strip()
        email_text = raw

    log(f"Parsing PDF: {pdf.name}")
    payload = build_payload(
        str(pdf),
        email_text=email_text,
        subject=subject,
        bm_override=args.bm,
    )
    ok, why = payload.ok_for_portal()
    print("\n========== CLOSE PAYLOAD ==========")
    print(json.dumps(asdict(payload), indent=2, ensure_ascii=False))
    print("===================================")
    print(f"Portal-ready: {ok} ({why})")
    for n in payload.source_notes:
        print(f"  note: {n}")

    # save payload json next to log
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        out_json = LOG_DIR / f"payload_{payload.bm_code or 'unknown'}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        out_json.write_text(json.dumps(asdict(payload), indent=2, ensure_ascii=False), encoding="utf-8")
        log(f"Saved payload -> {out_json}")
    except Exception as e:
        log(f"Could not save payload json: {e}")

    if args.inspect or args.portal_find or args.live:
        try:
            log("Checking Chrome (auto-launch if needed, same as I-Maintain)...")
            driver = attach_chrome(args.cdp_port)
        except Exception as e:
            log(f"ERROR attaching Chrome CDP :{args.cdp_port}: {e}")
            log("Close all Chrome windows and run again — script will auto-launch Chrome.")
            return 3
        if args.inspect:
            inspect_page(driver)
            return 0
        if not ensure_logged_in_iifl(driver):
            log("Could not confirm IIFL login. Complete OTP in Chrome and re-run.")
            return 3
        res = portal_search_and_close(driver, payload, do_close=bool(args.live))
        print("\n========== PORTAL RESULT ==========")
        print(json.dumps(res, indent=2, ensure_ascii=False))
        print("===================================")
        return 0 if res.get("ok") else 4

    if args.dry_run:
        log("DRY-RUN complete — no portal action. Use --portal-find or --live after login.")
    return 0 if ok else 1


if __name__ == "__main__":
    # Selenium (py3.14 / Windows) logs a harmless "[WinError 6] The handle is invalid"
    # traceback when it stops chromedriver at exit (Chrome stays open via CDP). Only the
    # log message is silenced; the run result above it is unaffected.
    logging.getLogger("selenium.webdriver.common.service").setLevel(logging.CRITICAL)
    logging.getLogger("selenium").setLevel(logging.CRITICAL)
    sys.exit(main() or 0)
