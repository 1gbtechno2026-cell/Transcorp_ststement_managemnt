"""Log in to the Transcorp portal for each card and download its statement for a date range.

Usage:
    python -m app.downloader --from 2026-10-01 --to 2026-10-31
    python -m app.downloader --from 2026-10-01 --to 2026-10-31 --cards cards.xlsx --out "D:/Statements"
    python -m app.downloader --record        # opens Playwright recorder to find selectors

Credentials are read from a local CSV/XLSX (default: cards.csv) with columns:
    mobile_number,password
Card number is the login user ID. Credentials are never logged; card numbers are masked.
"""
from __future__ import annotations

import argparse
import contextlib
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Callable

from .otp_client import OtpClient, OtpServiceError
from .parser import ParseError, mask_card, parse_file
from .pdf import render_pdf
from .statement import build_statement

# When packaged as an .exe, look for config/cards next to the .exe.
ROOT = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent
if getattr(sys, "frozen", False):
    # PyInstaller's Playwright hook points browsers at the temporary unpack dir (wiped each run).
    # Use the standard per-user location instead so the browser is downloaded only once.
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ms-playwright")
CONFIG_PATH = ROOT / "portal_config.json"
DEFAULT_CARDS = ROOT / "cards.csv"
OUT_DIR = ROOT / "downloads"

Log = Callable[[str], None]


class Cancelled(Exception):
    pass


class NoTransactions(Exception):
    """The portal shows no transactions for the period, so it offers no statement."""


def normalize_mobile(v: str) -> str:
    """'+91 98765-43210' / '919876543210' / 9876543210.0 -> '9876543210'."""
    d = re.sub(r"\D", "", v[:-2] if v.endswith(".0") else v)
    if len(d) == 12 and d.startswith("91"):
        d = d[2:]
    elif len(d) == 11 and d.startswith("0"):
        d = d[1:]
    return d


def mask_id(v: str) -> str:
    d = re.sub(r"\D", "", v)
    if len(d) == 10:  # mobile number
        return "XXXXXX" + d[-4:]
    return mask_card(v)


@dataclass
class Card:
    card_number: str  # login ID: mobile number (or card number / customer ID)
    password: str
    label: str = ""  # optional "id" column, used to name the output file
    kit: str = ""    # optional kit number; blank = first kit on the account

    @property
    def file_tag(self) -> str:
        safe = re.sub(r"[^A-Za-z0-9_-]+", "_", self.label).strip("_")[:40]
        base = safe or self.last4
        k = re.sub(r"[^A-Za-z0-9_-]+", "", self.kit)[:20]
        return f"{base}_kit{k}" if k else base

    @property
    def last4(self) -> str:
        d = re.sub(r"\D", "", self.card_number)
        return d[-4:] if d else self.card_number[-4:]


@dataclass
class CardResult:
    card: str  # masked
    ok: bool
    files: list[str]
    message: str
    extracted: object | None = None  # extractor.ParsedStatement when the PDF was read
    balances: dict | None = None     # card balance by category, e.g. {"INR": 7950.0, "FUEL": 0.0}

    @property
    def has_output(self) -> bool:
        return bool(self.files or self.extracted is not None or self.balances is not None)


class RunResults(list):
    """List of CardResult, plus the path of the combined Excel file (if one was written)."""
    excel_path: Path | None = None
    balance_totals: dict | None = None


def load_config(path: Path | None = None) -> dict:
    if path is None and not CONFIG_PATH.exists():
        # No config file next to the app (e.g. only the .exe was copied): use the built-in settings.
        import copy
        from .default_config import DEFAULT_CONFIG
        return copy.deepcopy(DEFAULT_CONFIG)
    path = path or CONFIG_PATH
    if not path.exists():
        raise FileNotFoundError(f"Config file not found: {path}")
    cfg = json.loads(path.read_text(encoding="utf-8"))
    if "REPLACE" in cfg.get("login_url", "REPLACE"):
        raise ValueError(f"Set 'login_url' in {path} to the Transcorp portal login page.")
    return cfg


def _rows_from_file(path: Path) -> list[list[str]]:
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = [["" if c is None else str(c) for c in r] for r in wb.active.iter_rows(values_only=True)]
        wb.close()
        return rows
    with path.open(newline="", encoding="utf-8-sig") as f:
        return list(csv.reader(f))


def load_cards(path: Path) -> list[Card]:
    if not path.exists():
        raise FileNotFoundError(f"{path.name} not found. Create it with columns: mobile_number,password")
    rows = [r for r in _rows_from_file(path) if any(c.strip() for c in r)]
    if not rows:
        raise ValueError(f"{path.name} is empty.")
    head = [re.sub(r"[^a-z]", "", h.lower()) for h in rows[0]]
    mobile_keys = ("mobile", "mobileno", "mobilenumber", "mobilenum", "phone", "phoneno", "phonenumber", "contactno", "contact")
    other_keys = ("cardnumber", "cardno", "card", "customerid", "custid", "userid", "username", "loginid")
    mi = next((head.index(k) for k in mobile_keys if k in head), None)
    ui = mi if mi is not None else next((head.index(k) for k in other_keys if k in head), None)
    pi = next((head.index(k) for k in ("password", "pass", "pwd", "passcode") if k in head), None)
    label_keys = ("id", "sno", "srno", "name", "label", "customerid", "custid", "accountid", "empid", "employeeid", "ref", "refno")
    li = None  # no ID column: ignored if present
    ki = next((head.index(k) for k in ("kitnumber", "kitno", "kit", "kitnum", "kitid") if k in head), None)
    if ui is None or pi is None:
        raise ValueError(f"{path.name} must have a header row: mobile_number,password")
    cards, bad = [], []
    for n, r in enumerate(rows[1:], start=2):
        num = r[ui].strip() if ui < len(r) else ""
        num = num[:-2] if num.endswith(".0") else num  # Excel numeric cells
        pwd = r[pi] if pi < len(r) else ""
        if not num and not pwd:
            continue
        if mi is not None:
            num = normalize_mobile(num)
            if len(num) != 10:
                bad.append(f"row {n}")
                continue
        label = (r[li].strip() if li is not None and li < len(r) else "")
        label = label[:-2] if label.endswith(".0") else label
        if num and pwd:
            kit = (r[ki].strip() if ki is not None and ki < len(r) else "")
            kit = kit[:-2] if kit.endswith(".0") else kit
            cards.append(Card(num, pwd, label, kit))
        else:
            bad.append(f"row {n}")
    if bad:
        raise ValueError(f"{path.name}: invalid mobile number or missing password in " + ", ".join(bad[:10]))
    if not cards:
        raise ValueError(f"No accounts found in {path.name}.")
    return dedupe_cards(cards)


def apply_kits(cards: list[Card], kits_text: str) -> list[Card]:
    """Kit numbers typed in the app (comma/space separated). Accounts that already have a kit in the
    file keep it; every account without one is downloaded once per typed kit. Blank text = no change."""
    kits = [k for k in re.split(r"[,;\s]+", kits_text or "") if k]
    if not kits:
        return cards
    out: list[Card] = []
    for c in cards:
        if c.kit:
            out.append(c)
        else:
            out.extend(Card(c.card_number, c.password, c.label, k) for k in kits)
    return out


def dedupe_cards(cards: list[Card]) -> list[Card]:
    """Same mobile + same kit listed twice -> download it once."""
    seen: set[tuple[str, str]] = set()
    out = []
    for c in cards:
        key = (c.card_number, re.sub(r"\D", "", c.kit) or c.kit.strip().lower())
        if key not in seen:
            seen.add(key)
            out.append(c)
    return out


def install_browser(log: Log = print) -> None:
    """Download Playwright's Chromium (first run on a PC that never had it)."""
    log("First run: downloading browser engine (about 150 MB, one time only)...")
    from playwright._impl._driver import compute_driver_executable, get_driver_env
    drv = compute_driver_executable()
    cmd = [*drv] if isinstance(drv, tuple) else [str(drv)]
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    res = subprocess.run([*cmd, "install", "chromium"], env=get_driver_env(), capture_output=True, text=True, creationflags=flags)
    if res.returncode != 0:
        raise RuntimeError("Browser install failed: " + (res.stderr or res.stdout)[-500:])
    log("Browser engine installed.")


def _set_date(page, selector: str, value: str, via_js: bool) -> None:
    loc = page.locator(selector).first
    if via_js:
        # For read-only date pickers: set value directly and fire events the page listens to.
        loc.evaluate(
            "(el, v) => { el.removeAttribute('readonly'); el.value = v;"
            " ['input','change','blur'].forEach(e => el.dispatchEvent(new Event(e, {bubbles: true}))); }",
            value,
        )
    else:
        loc.fill("")
        loc.fill(value)
        loc.press("Tab")


def _scrape_table(page, selector: str, dest: Path) -> Path:
    rows = page.locator(selector).first.evaluate(
        "t => Array.from(t.querySelectorAll('tr')).map(r => Array.from(r.querySelectorAll('th,td')).map(c => c.innerText.trim()))"
    )
    with dest.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(r for r in rows if any(r))
    return dest


def _make_pdf(raw: Path, card: Card, d_from: date, d_to: date, out: Path) -> Path | None:
    """If the portal gave CSV/XLSX, apply our date filter and render a branded PDF."""
    if raw.suffix.lower() not in (".csv", ".xlsx", ".xlsm"):
        return None
    txns, _ = parse_file(raw.name, raw.read_bytes())
    for t in txns:  # the portal export usually has no card column
        if t.card_number == "DEFAULT":
            t.card_number = card.card_number
    st = build_statement(txns, card.card_number, d_from, d_to)
    out.write_bytes(render_pdf(st))
    return out


STATEMENT_TEXT = re.compile(r"statement|transaction|passbook|txn|history", re.I)
SEARCH_TEXT = re.compile(r"^\s*(search|submit|go|view|show|get|apply|fetch|filter)\b", re.I)
DOWNLOAD_TEXT = re.compile(r"download|pdf|excel|export|xls|csv", re.I)
CLICKABLE = "a, button, [role=menuitem], [role=tab], .nav-link, input[type=button], input[type=submit]"


def _message_text(el) -> str:
    """Text of a portal pop-up without its icon labels ("close", "notifications")."""
    try:
        msg = el.locator("[data-notify='message']")
        txt = msg.first.inner_text() if msg.count() else el.inner_text()
    except Exception:
        txt = ""
    txt = re.sub(r"\s+", " ", txt).strip(" x×")
    return re.sub(r"^(close\s*)?(notifications\s*)?", "", txt, flags=re.I).strip()


def _first_visible(locator):
    for i in range(min(locator.count(), 30)):
        el = locator.nth(i)
        try:
            if el.is_visible():
                return el
        except Exception:
            pass
    return None


def _find_date_inputs(page):
    """Best guess at the From/To date inputs on the current page."""
    inputs = [el for el in page.locator("input:visible").all()
              if (el.get_attribute("type") or "text").lower() in ("text", "date", "")]

    def attrs(el):
        return " ".join((el.get_attribute(a) or "") for a in ("id", "name", "placeholder", "class", "formcontrolname")).lower()
    frm = next((el for el in inputs if re.search(r"from|start", attrs(el))), None)
    to = next((el for el in inputs if el != frm and re.search(r"\bto\b|todate|to_date|to-date|end", attrs(el))), None)
    if frm and to:
        return frm, to
    dated = [el for el in inputs if re.search(r"date|picker", attrs(el)) or (el.get_attribute("type") or "") == "date"]
    return (dated[0], dated[1]) if len(dated) >= 2 else (None, None)


def _set_date_el(el, d: date, fmt: str) -> None:
    value = d.strftime("%Y-%m-%d") if (el.get_attribute("type") or "") == "date" else d.strftime(fmt)
    el.evaluate(
        "(el, v) => { el.removeAttribute('readonly'); el.value = v;"
        " ['input','change','keyup','blur'].forEach(e => el.dispatchEvent(new Event(e, {bubbles: true})));"
        " if (window.jQuery) { try { jQuery(el).trigger('change'); } catch (e) {} } }",
        value,
    )


def _auto_statement(page, d_from: date, d_to: date, fmt: str, raw_base: Path, timeout_ms: int, log: Log) -> Path:
    link = _first_visible(page.locator(CLICKABLE).filter(has_text=STATEMENT_TEXT))
    if link is None:
        raise RuntimeError("Logged in, but could not find a Statement/Transactions menu (see _errors folder)")
    log(f"    opening '{link.inner_text().strip()[:40]}'")
    link.click()
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(1000)

    frm, to = _find_date_inputs(page)
    if frm and to:
        _set_date_el(frm, d_from, fmt)
        _set_date_el(to, d_to, fmt)
        log(f"    date filter {d_from.strftime(fmt)} - {d_to.strftime(fmt)}")
        btn = _first_visible(page.locator(CLICKABLE).filter(has_text=SEARCH_TEXT))
        if btn is not None:
            btn.click()
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(1500)
    else:
        log("    no date fields on the statement page; dates are filtered after download")

    dl_btn = _first_visible(page.locator(CLICKABLE).filter(has_text=DOWNLOAD_TEXT))
    if dl_btn is not None:
        with page.expect_download(timeout=timeout_ms * 2) as info:
            dl_btn.click()
        dl = info.value
        raw = raw_base.with_suffix(Path(dl.suggested_filename).suffix or ".pdf")
        dl.save_as(raw)
        return raw
    tables = [t for t in page.locator("table:visible").all() if t.locator("tr").count() > 1]
    if not tables:
        raise RuntimeError("Statement page opened, but found no Download button or transactions table")
    best = max(tables, key=lambda t: t.locator("tr").count())
    rows = best.evaluate("t => Array.from(t.querySelectorAll('tr')).map(r => Array.from(r.querySelectorAll('th,td')).map(c => c.innerText.trim()))")
    raw = raw_base.with_suffix(".csv")
    with raw.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(r for r in rows if any(r))
    return raw


def _wait_logged_in(page, cfg: dict, sel: dict, wait_ms: int) -> None:
    """Poll until the portal shows the logged-in page, or fail fast on an error message."""
    url_re = re.compile(cfg["logged_in_url"]) if cfg.get("logged_in_url") else None
    marker = sel.get("logged_in_marker")
    err_sel = sel.get("login_error")
    waited = 0
    while waited <= wait_ms:
        if url_re and url_re.search(page.url):
            page.wait_for_load_state("networkidle")
            return
        if marker and not url_re:
            try:
                if page.locator(marker).first.is_visible():
                    return
            except Exception:
                pass
        if err_sel and waited > 500:
            txt = ""
            try:
                el = _first_visible(page.locator(err_sel))
                if el is not None:
                    txt = _message_text(el)
            except Exception:
                pass
            if txt:
                raise RuntimeError(f"Login failed: {txt[:150]}")
        page.wait_for_timeout(300)
        waited += 300
    raise RuntimeError("Login failed: wrong password or login not completed")


_READ_BALANCES_JS = """sel => Array.from(document.querySelectorAll(sel)).map(el => {
  const h = el.querySelector('h4, h3, h5, .card-title, .stats-title');
  const name = (h ? h.innerText : '').trim();
  let value = el.innerText;
  if (h) value = value.replace(h.innerText, '');
  return [name, value.trim()];
})"""


def read_balances(page, sel: dict, timeout_ms: int) -> dict[str, float]:
    """Card balance by category from the home page (filled by AJAX after login)."""
    item = sel.get("balance_item", "#balance .stats")
    page.wait_for_function(
        "sel => Array.from(document.querySelectorAll(sel)).some(e => /\\d/.test(e.innerText))",
        arg=item, timeout=timeout_ms)
    out: dict[str, float] = {}
    for name, value in page.evaluate(_READ_BALANCES_JS, item):
        m = re.search(r"-?[\d,]*\.?\d+", value or "")
        if name and m:
            out[name.strip().upper()] = float(m.group(0).replace(",", ""))
    if not out:
        raise RuntimeError("Could not read the Card Balance panel")
    return out


def fetch_one(browser, cfg: dict, card: Card, d_from: date, d_to: date, log: Log,
              out_dir: Path, work_dir: Path, interactive: bool, keep_pdf: bool = True,
              mode: str = "statement", cancel: threading.Event | None = None) -> CardResult:
    sel = cfg["selectors"]
    masked = mask_id(card.card_number)
    tag = f"{card.file_tag}_{d_from:%Y%m%d}_{d_to:%Y%m%d}"
    timeout_ms = int(cfg.get("action_timeout_sec", 30)) * 1000
    # Headless: nobody can type a captcha/OTP, so don't wait minutes for it.
    manual_ms = timeout_ms if not interactive else int(cfg.get("manual_step_timeout_sec", 180)) * 1000

    ctx = browser.new_context(accept_downloads=True)
    ctx.set_default_timeout(timeout_ms)
    page = ctx.new_page()
    files: list[str] = []
    info: dict = {}  # e.g. the kit actually selected on the portal
    logged_in = False
    try:
        log(f"[{masked}] logging in")
        page.goto(cfg["login_url"], wait_until="networkidle")
        if page.title().strip().startswith("403"):
            raise RuntimeError("Portal returned 403 Forbidden (it blocks hidden/headless browsers)")
        for step in cfg.get("before_login_clicks", []):
            page.locator(step).first.click()
        page.locator(sel["username"]).first.fill(card.card_number)
        pwd_box = page.locator(sel["password"]).first
        otp = sel.get("otp")
        otp_needed = False
        otp_client = OtpClient.from_config(cfg) if otp else None
        otp_before: set = set()
        if cfg.get("two_step_login"):
            if otp_client:
                # Note the OTPs already stored, BEFORE the portal sends a new one (fails early if the service is down).
                try:
                    otp_before = otp_client.snapshot(card.card_number)
                except OtpServiceError as e:
                    raise RuntimeError(str(e)) from None
            # Step 1: submit the user ID; the portal checks it, then reveals the password (and/or OTP) box.
            page.locator(sel["login_button"]).first.click()
            try:
                page.locator(", ".join(f"{x}:visible" for x in (sel["password"], otp) if x)).first.wait_for(state="visible")
            except Exception:
                # Mobile number rejected (e.g. not registered): surface the portal's message.
                try:
                    _wait_logged_in(page, cfg, sel, 1500)
                except RuntimeError as e:
                    if "wrong password" not in str(e):
                        raise
                raise RuntimeError("Mobile number was not accepted by the portal (password box never appeared)") from None
            otp_needed = bool(otp) and page.locator(otp).first.is_visible()
            if otp_needed and not pwd_box.is_visible():
                raise RuntimeError("Portal asked for OTP instead of password (password not set for this account?)")
        pwd_box.fill(card.password)  # sets value + input event (not a paste, so the paste block doesn't apply)
        if pwd_box.input_value() != card.password:
            raise RuntimeError("Could not enter the password into the portal")
        if otp_needed and otp_client:
            log(f"[{masked}] waiting for the OTP SMS")
            try:
                code = otp_client.wait_for_new(card.card_number, otp_before, lambda: bool(cancel and cancel.is_set()))
            except OtpServiceError as e:
                raise RuntimeError(str(e)) from None
            log(f"[{masked}] OTP received")  # the value itself is never logged
            page.locator(otp).first.fill(code)
            submit = _first_visible(page.locator(sel.get("password_submit") or sel["login_button"]))
            (submit or page.locator(sel["login_button"]).first).click()
        elif otp_needed:
            if not interactive:
                raise RuntimeError("Portal asks for an OTP for this account; set otp_service_url and otp_api_key "
                                   "in portal_config.json, or log in to this one manually on the portal")
            log(f"[{masked}] enter the OTP in the browser window and click Log in")
        else:
            # Step 2 uses its own button on this portal (#validatePasscode); fall back to the first one.
            submit = _first_visible(page.locator(sel.get("password_submit") or sel["login_button"]))
            (submit or page.locator(sel["login_button"]).first).click()

        _wait_logged_in(page, cfg, sel, manual_ms)
        logged_in = True
        log(f"[{masked}] logged in")

        if mode == "balance":
            bal = read_balances(page, sel, timeout_ms * 2)  # balance AJAX can be slow under load
            inr = bal.get("INR")
            msg = f"INR {inr:,.2f}" if inr is not None else ", ".join(f"{k} {v:,.2f}" for k, v in bal.items())
            log(f"[{masked}] balance {msg}")
            _logout(page, sel)
            return CardResult(masked, True, files, msg, balances=bal)

        fmt = cfg.get("portal_date_format", "%d/%m/%Y")
        if not any(sel.get(k) for k in ("statement_link", "download_button", "transactions_table")):
            raw = _auto_statement(page, d_from, d_to, fmt, work_dir / tag, timeout_ms, log)
        else:
            raw = _configured_statement(page, cfg, sel, d_from, d_to, fmt, work_dir, tag, timeout_ms, card, log, info)
        return _finish(page, sel, card, raw, d_from, d_to, out_dir, tag, masked, log, files, keep_pdf, info)
    except NoTransactions as e:
        log(f"[{masked}] {e}")
        _logout(page, sel)
        return CardResult(masked, True, [], str(e))
    except Exception as e:  # keep going with the next card
        err_dir = out_dir / "_errors"
        err_dir.mkdir(parents=True, exist_ok=True)
        stem = err_dir / f"{card.file_tag}_{datetime.now():%H%M%S}"
        try:
            page.screenshot(path=f"{stem}.png", full_page=True)
            if logged_in:  # page source helps set up the statement steps
                Path(f"{stem}.html").write_text(page.content(), encoding="utf-8")
        except Exception:
            pass
        msg = str(e).splitlines()[0][:300]
        log(f"[{masked}] FAILED: {msg}")
        return CardResult(masked, False, files, msg)
    finally:
        ctx.close()


_SELECT_KIT_JS = """([sel, wanted]) => {
  const s = document.querySelector(sel);
  const opts = Array.from(s.options).filter(o => o.value);
  if (!opts.length) return {ok: false, msg: 'No kit/card found on this account'};
  const digits = v => (v || '').replace(/\\D/g, '');
  // Blank kit: always the same one (lowest by name), not whatever order the portal happened to load.
  opts.sort((a, b) => a.text.trim().localeCompare(b.text.trim(), undefined, {numeric: true}));
  let pick = opts[0];
  if (wanted) {
    const w = digits(wanted) || wanted.trim();
    pick = opts.find(o => o.text.trim() === wanted.trim() || (w && (digits(o.text).endsWith(w) || digits(o.value) === w)));
    if (!pick) return {ok: false, msg: 'Kit ' + wanted + ' not found on this account (' + opts.length + ' kit(s) available)'};
  }
  s.value = pick.value;
  s.dispatchEvent(new Event('change', {bubbles: true}));
  if (window.jQuery) { try { jQuery(s).trigger('change'); if (jQuery.fn.selectpicker) jQuery(s).selectpicker('refresh'); } catch (e) {} }
  return {ok: true, msg: pick.text.trim()};
}"""


def _select_kit(page, selector: str, wanted: str, timeout_ms: int) -> str:
    # The kit list is filled by an AJAX call after the home page loads.
    page.wait_for_function(
        "sel => { const s = document.querySelector(sel); return s && Array.from(s.options).some(o => o.value); }",
        arg=selector, timeout=timeout_ms)
    res = page.evaluate(_SELECT_KIT_JS, [selector, wanted or ""])
    if not res["ok"]:
        raise RuntimeError(res["msg"])
    return res["msg"]


def _wait_for_result(page, sel: dict, timeout_ms: int) -> None:
    """After VIEW: wait until the download button shows, or the portal says there is no data / an error."""
    dl, empty, err = sel["download_button"], sel.get("no_data"), sel.get("login_error")
    waited = 0
    page.wait_for_timeout(800)
    while waited <= timeout_ms:
        if page.locator(dl).first.is_visible():
            return
        if empty and _first_visible(page.locator(empty)) is not None:
            raise NoTransactions("No transactions in this period")
        if err:
            el = _first_visible(page.locator(err))
            if el is not None:
                txt = _message_text(el)
                if txt:
                    if re.search(r"no (transaction|data|record)", txt, re.I):
                        raise NoTransactions(txt[:150])
                    raise RuntimeError(f"Portal: {txt[:150]}")
        page.wait_for_timeout(400)
        waited += 400
    raise RuntimeError("Statement did not load (no Download button appeared after VIEW)")


def _configured_statement(page, cfg, sel, d_from, d_to, fmt, work_dir, tag, timeout_ms,
                          card=None, log=None, info: dict | None = None) -> Path:
    for step in cfg.get("before_statement_clicks", []):
        page.locator(step).first.click()
    if sel.get("statement_link"):
        page.locator(sel["statement_link"]).first.click()
        page.wait_for_load_state("networkidle")

    if sel.get("kit_select"):
        kit = _select_kit(page, sel["kit_select"], card.kit if card else "", timeout_ms)
        if info is not None:
            info["kit"] = kit
        if log:
            log(f"    kit {kit}" + ("" if (card and card.kit) else " (no kit given: using the first one)"))
    if sel.get("from_date") and sel.get("to_date"):
        via_js = bool(cfg.get("set_date_via_js", False))
        _set_date(page, sel["from_date"], d_from.strftime(fmt), via_js)
        _set_date(page, sel["to_date"], d_to.strftime(fmt), via_js)
        if log:
            log(f"    dates {d_from.strftime(fmt)} to {d_to.strftime(fmt)}")
    if sel.get("search_button"):
        page.locator(sel["search_button"]).first.click()
        if sel.get("download_button"):
            _wait_for_result(page, sel, timeout_ms)
        else:
            page.wait_for_load_state("networkidle")

    if sel.get("download_button"):
        with page.expect_download(timeout=timeout_ms * 2) as dl_info:
            page.locator(sel["download_button"]).first.click()
        dl = dl_info.value
        ext = Path(dl.suggested_filename).suffix or ".pdf"
        raw = work_dir / f"{tag}{ext}"
        dl.save_as(raw)
    elif sel.get("transactions_table"):
        raw = _scrape_table(page, sel["transactions_table"], work_dir / f"{tag}.csv")
    else:
        raise ValueError("Set 'download_button' or 'transactions_table' in portal_config.json")
    return raw


def _logout(page, sel) -> None:
    if sel.get("logout"):
        try:
            page.locator(sel["logout"]).first.click(timeout=5000)
        except Exception:
            pass


def _finish(page, sel, card, raw, d_from, d_to, out_dir, tag, masked, log, files,
            keep_pdf: bool = True, info: dict | None = None) -> CardResult:
    if raw.suffix.lower() == ".pdf":
        # Portal statement PDF: extract the transactions; keep the PDF only if asked.
        from .extractor import parse_statement
        pdf_out = out_dir / f"Statement_{tag}.pdf"
        try:
            st = parse_statement(raw, card.kit)
        except Exception as e:
            shutil.copy2(raw, pdf_out)  # keep the evidence if it can't be read
            files.append(str(pdf_out))
            log(f"[{masked}] could not extract data ({e}); PDF saved as {pdf_out.name}")
            _logout(page, sel)
            return CardResult(masked, True, files, f"PDF saved, but data could not be extracted: {e}")
        st.account_id, st.mobile, st.kit = card.label, card.card_number, (info or {}).get("kit", card.kit)
        msg = f"{len(st.transactions)} transaction(s) extracted"
        if keep_pdf:
            shutil.copy2(raw, pdf_out)
            files.append(str(pdf_out))
            msg += f" + {pdf_out.name}"
        log(f"[{masked}] {msg}")
        _logout(page, sel)
        return CardResult(masked, True, files, msg, extracted=st)

    final = out_dir / f"Statement_{tag}.pdf"
    try:
        made = _make_pdf(raw, card, d_from, d_to, final)
    except ParseError as e:
        made = None
        log(f"[{masked}] could not convert {raw.suffix} to PDF ({e}); saving original file")
    if not made:  # portal already gave a PDF (or unconvertible file): keep it as is
        final = out_dir / f"Statement_{tag}{raw.suffix}"
        shutil.copy2(raw, final)
    files.append(str(final))
    log(f"[{masked}] saved {final.name}")

    if sel.get("logout"):
        try:
            page.locator(sel["logout"]).first.click(timeout=5000)
        except Exception:
            pass
    return CardResult(masked, True, files, final.name)


MAX_PARALLEL = 4
LOGIN_GAP_SEC = 2  # minimum gap between two logins (all windows together); the portal blocks fast bursts
_TEMPORARY = re.compile(r"timeout|timed out|net::|ERR_|did not load|Target .*closed|Navigation|OTP SMS did not arrive|OTP service busy|OTP service not reachable|403 Forbidden|503|502|504", re.I)


def _is_temporary(message: str) -> bool:
    """Errors worth one retry: slow/unreachable portal. Not wrong passwords, OTP, unknown kit, etc."""
    return bool(_TEMPORARY.search(message or "")) and not message.lower().startswith("login failed: invalid")
_install_lock = threading.Lock()


def _launch_browser(p, cfg: dict, headless: bool, show_browser: bool, slot: int, parallel: int, log: Log):
    args = []
    if not headless:
        if show_browser:
            # Tile the windows side by side so every account can be watched.
            cols = min(parallel, 3)
            w, h = 1280 // cols if parallel > 1 else 1280, 800 if parallel <= 3 else 400
            args = [f"--window-position={(slot % cols) * w},{(slot // cols) * h}", f"--window-size={w},{h}"]
        else:
            # Invisible mode: a normal (non-headless) browser whose window sits off-screen.
            # The portal rejects headless browsers; off-screen keeps it out of sight without
            # the input glitches of a minimized window.
            args = ["--window-position=-32000,-32000", "--window-size=1280,800"]
    slow = int(cfg.get("slow_mo_ms", 0)) if show_browser else 0

    def launch():
        return p.chromium.launch(headless=headless, args=args, slow_mo=slow)
    try:
        return launch()
    except Exception as e:
        if "Executable doesn't exist" not in str(e):
            raise
    with _install_lock:  # only one worker downloads the browser; the others then retry
        try:
            return launch()
        except Exception:
            install_browser(log)
        return launch()


def run(d_from: date, d_to: date, cards_path: Path = DEFAULT_CARDS, log: Log = print,
        out_dir: Path | None = None, headless: bool | None = None,
        cancel: threading.Event | None = None, config_path: Path | None = None,
        show_browser: bool = False,
        on_status: Callable[[int, str, str], None] | None = None,
        cards: list[Card] | None = None,
        parallel: int = 1,
        keep_pdf: bool = True,
        mode: str = "statement",
        on_result: Callable[[int, "CardResult"], None] | None = None) -> RunResults:
    """Download statements for every account.

    parallel = number of browser windows working at the same time (1..MAX_PARALLEL); each
    window is a separate browser, so sessions never mix. If the portal blocks headless browsers
    (config allow_headless=false), normal windows are used, placed off-screen (invisible) unless show_browser=True.
    Data from every statement PDF is extracted into one Excel file in out_dir; keep_pdf also saves the PDFs.
    mode="balance" only reads each card's balance (no statement) and writes one balance Excel with totals.
    Returns results in account order (accounts skipped by Stop are left out).
    """
    if d_from > d_to:
        raise ValueError("'From' date must be on or before 'To' date.")
    import queue as _queue
    from playwright.sync_api import sync_playwright

    cfg = load_config(config_path)
    cards = dedupe_cards(cards) if cards is not None else load_cards(cards_path)
    out_dir = Path(out_dir or OUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    if headless is None or not cfg.get("allow_headless", True):
        headless = bool(cfg.get("headless", False))
    if show_browser:
        headless = False
    parallel = max(1, min(int(parallel or 1), MAX_PARALLEL, len(cards)))

    lock = threading.Lock()
    user_log, user_status = log, (on_status or (lambda i, st, msg: None))

    def log(msg: str) -> None:  # callbacks may not be thread-safe (e.g. a file)
        with lock:
            user_log(msg)

    def status(i: int, st: str, msg: str) -> None:
        with lock:
            user_status(i, st, msg)

    log(f"{len(cards)} account(s), period {d_from:%d-%m-%Y} to {d_to:%d-%m-%Y}, {parallel} window(s)")
    todo: _queue.Queue = _queue.Queue()
    for i, card in enumerate(cards):
        todo.put((i, card))
    results: list[CardResult | None] = [None] * len(cards)
    gate = {"next": 0.0}  # earliest time the next login may start (shared by all windows)
    gate_lock = threading.Lock()

    def wait_turn(extra: float = 0.0) -> None:
        """One login at a time every LOGIN_GAP_SEC; a 403 pushes everybody back by 'extra' seconds."""
        with gate_lock:
            now = time.time()
            if extra:
                gate["next"] = max(gate["next"], now + extra)
            start = max(now, gate["next"])
            gate["next"] = start + LOGIN_GAP_SEC
        while time.time() < start:
            if cancel and cancel.is_set():
                return
            time.sleep(0.5)
    errors: list[BaseException] = []

    def worker(slot: int, tmp: Path) -> None:
        work_dir = tmp / f"w{slot}"
        work_dir.mkdir(parents=True, exist_ok=True)
        try:
            with sync_playwright() as p:
                browser = _launch_browser(p, cfg, headless, show_browser, slot, parallel, log)
                try:
                    while not (cancel and cancel.is_set()):
                        try:
                            i, card = todo.get_nowait()
                        except _queue.Empty:
                            break
                        log(f"--- Account {i + 1} of {len(cards)} ---")
                        status(i, "Waiting", "waiting for its turn...")
                        wait_turn()
                        status(i, "Running", "logging in...")
                        r = fetch_one(browser, cfg, card, d_from, d_to, log, out_dir, work_dir, show_browser,
                                      keep_pdf, mode, cancel)
                        # 403 = the portal is throttling many quick logins: wait longer each time, up to 3 retries.
                        waits = [3, 20, 45, 90]
                        tries = 0
                        while not r.ok and _is_temporary(r.message) and tries < 3 and not (cancel and cancel.is_set()):
                            blocked = "403" in r.message
                            wait = waits[tries + 1] if blocked else waits[0]
                            tries += 1
                            log(f"[{r.card}] retrying in {wait}s ({r.message[:60]})")
                            status(i, "Running", f"portal busy, retrying in {wait}s..." if blocked else "retrying (portal was slow)...")
                            wait_turn(wait if blocked else 0)  # a 403 makes every window wait, not just this one
                            r = fetch_one(browser, cfg, card, d_from, d_to, log, out_dir, work_dir, show_browser,
                                          keep_pdf, mode, cancel)
                            if not blocked and tries >= 1:
                                break  # slow portal: one retry as before
                        if not r.ok and _is_temporary(r.message):
                            if "403" in r.message:
                                r.message = ("Portal blocked this PC for now (403). Wait a few minutes, use fewer "
                                             "parallel windows (1-2) and run again")
                            else:
                                r.message = "Portal too slow / not responding (tried twice): " + r.message
                        results[i] = r
                        if on_result:
                            with lock:
                                on_result(i, r)
                        status(i, ("Done" if r.has_output else "No data") if r.ok else "Failed", r.message)
                finally:
                    browser.close()
        except Exception as e:  # e.g. browser could not start: stop this worker, keep the others
            with lock:
                errors.append(e)
            log(f"Window {slot + 1} stopped: {str(e).splitlines()[0][:200]}")

    from .hide_windows import TaskbarHider
    hide = (not headless and not show_browser)
    with tempfile.TemporaryDirectory(prefix="transcorp_") as tmp, (TaskbarHider() if hide else contextlib.nullcontext()):
        threads = [threading.Thread(target=worker, args=(n, Path(tmp)), daemon=True) for n in range(parallel)]
        for n, t in enumerate(threads):
            t.start()
            if n < parallel - 1:
                time.sleep(1.5)  # stagger start-up so logins don't all hit the portal at once
        for t in threads:
            t.join()

    done = RunResults(r for r in results if r is not None)
    if not done and errors:
        raise errors[0]
    if cancel and cancel.is_set() and len(done) < len(cards):
        log("Stopped by user.")

    if mode == "balance":
        from .extractor import export_balances
        rows = [(card, results[i]) for i, card in enumerate(cards) if results[i] is not None]
        xlsx = out_dir / f"Transcorp_Balances_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        done.balance_totals = export_balances(rows, xlsx)
        done.excel_path = xlsx
        tot = done.balance_totals
        log(f"Balance Excel saved: {xlsx.name} (total INR {tot.get('INR', 0):,.2f})")

    extracted = [r.extracted for r in done if r.extracted is not None]
    if extracted:
        from .extractor import export_excel
        xlsx = out_dir / f"Transcorp_Statements_{d_from:%Y%m%d}_{d_to:%Y%m%d}.xlsx"
        if xlsx.exists():  # never overwrite an earlier run (it may be open in Excel)
            xlsx = xlsx.with_name(f"{xlsx.stem}_{datetime.now():%H%M%S}.xlsx")
        rows = export_excel(extracted, xlsx)
        done.excel_path = xlsx
        log(f"Excel saved: {xlsx.name} ({rows} transaction rows from {len(extracted)} account(s))")

    saved = sum(bool(r.ok and r.has_output) for r in done)
    nodata = sum(bool(r.ok and not r.has_output) for r in done)
    failed = sum(not r.ok for r in done)
    what = "balance(s) read" if mode == "balance" else "downloaded"
    log(f"Done: {saved} {what}, {nodata} with no transactions, {failed} failed. Output: {out_dir}")
    return done


def _date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--from", dest="d_from", type=_date, help="Start date YYYY-MM-DD")
    ap.add_argument("--to", dest="d_to", type=_date, help="End date YYYY-MM-DD")
    ap.add_argument("--cards", type=Path, default=DEFAULT_CARDS, help="CSV/XLSX with mobile_number,password")
    ap.add_argument("--out", type=Path, default=OUT_DIR, help="Output folder")
    ap.add_argument("--show", action="store_true", help="Show the browser window (default: minimized)")
    ap.add_argument("--parallel", type=int, default=3, help="Browser windows working at once (1-5, default 3)")
    ap.add_argument("--pdf", action="store_true", help="Also save the statement PDFs (default: Excel only)")
    ap.add_argument("--balance", action="store_true", help="Only read card balances (no statements)")
    ap.add_argument("--kit", default="", help="Kit number(s), comma separated, for accounts without a kit in the file")
    ap.add_argument("--record", action="store_true", help="Open Playwright recorder on the login page to find selectors")
    a = ap.parse_args()
    if a.record:
        url = json.loads(CONFIG_PATH.read_text(encoding="utf-8")).get("login_url", "") if CONFIG_PATH.exists() else ""
        subprocess.run([sys.executable, "-m", "playwright", "codegen", url])
        return
    if a.balance and not (a.d_from and a.d_to):
        a.d_from = a.d_to = date.today()  # dates are not used for balances
    if not (a.d_from and a.d_to):
        ap.error("--from and --to are required")
    results = run(a.d_from, a.d_to, cards=apply_kits(load_cards(a.cards), a.kit), out_dir=a.out, show_browser=a.show, parallel=a.parallel, keep_pdf=a.pdf,
                  mode="balance" if a.balance else "statement")
    sys.exit(0 if all(r.ok for r in results) else 1)


if __name__ == "__main__":
    main()
