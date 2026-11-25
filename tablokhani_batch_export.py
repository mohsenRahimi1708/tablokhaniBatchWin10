"""Tablokhani stock-notification batch exporter.

What it does
------------
1. Logs into https://tablokhani.com automatically (email/password) or reuses a saved
   session (``.tablokhani_session.pkl``: cookies + localStorage JWT).
2. ALWAYS navigates to https://tablokhani.com/stock-notification and force-clicks the
   "نمای کلی" (overview) tab with JavaScript before anything else.
3. Creates a Jalali-timestamped folder, e.g. ``C:\\Tablokhani_Exports\\14050829_143000``
   (folder stamp is taken once, at start-up).
4. Turns every sidebar filter OFF, then walks the filters you select, turning each on,
   waiting for the grid to settle, scraping it, saving
   ``14050829_143000__<filter>.xlsx`` (stamp regenerated per filter, at the moment that
   filter's table finished loading) and turning the filter off again.
5. Failures on one filter are logged and skipped; the batch continues.
6. Every run also writes ``<folder stamp>__batch.log`` into its export folder: the same
   lines the console shows (filter names, reset warnings, scrape strategy, row counts,
   saved paths), so a broken run can be sent along as-is.

Run
---
    uv add selenium pandas openpyxl lxml
    uv run python tablokhani_batch_export.py
    uv run python tablokhani_batch_export.py --filters "1,3-5"      # pick by number/range
    uv run python tablokhani_batch_export.py --filters "کد به کد طلایی"
    uv run python tablokhani_batch_export.py --headless --export-dir D:\\exports

Credentials are never stored in the file: they are asked for in the terminal (or read
from TABLOKHANI_EMAIL / TABLOKHANI_PASSWORD if you export them yourself).
"""

from __future__ import annotations

import argparse
import getpass
import os
import pickle
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import (
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from tablokhani_dates import (
    FILE_STAMP_TEMPLATE,
    FOLDER_STAMP_TEMPLATE,
    format_jalali,
    safe_filename,
)

# --------------------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------------------

BASE_URL = "https://tablokhani.com"
LOGIN_URL = BASE_URL + "/auth?redirect=%2F"
STOCK_URL = BASE_URL + "/stock-notification"

SESSION_FILE = Path(".tablokhani_session.pkl")
DEFAULT_EXPORT_ROOT = Path(
    os.environ.get(
        "TABLOKHANI_EXPORT_DIR",
        r"C:\Tablokhani_Exports" if os.name == "nt" else "Tablokhani_Exports",
    )
)

LOGIN_TAB_TEXT = "ایمیل و رمز عبور"  # Email + password tab (page defaults to mobile)
LOGIN_BUTTON_TEXT = "ورود"
OVERVIEW_TAB_TEXT = "نمای کلی"

# Login selectors taken verbatim from the tested direct_login.py.
EMAIL_TAB_XPATH = "//*[contains(text(), 'ایمیل و رمز عبور')]"
EMAIL_INPUT_XPATH = "//input[@type='email' or contains(@placeholder, 'ایمیل')]"
PASSWORD_INPUT_XPATH = "//input[@type='password']"
SUBMIT_BUTTON_XPATH = "//button[contains(normalize-space(.), 'ورود')]"
EXACT_SUBMIT_BUTTON_XPATH = "//button[normalize-space(.)='ورود']"

PAGE_READY_TIMEOUT = 60
TABLE_TIMEOUT = 45
TABLE_SETTLE = 2.0  # seconds the row count must stay unchanged before scraping
POST_TOGGLE_WAIT = 1.5
POST_RESET_WAIT = 1.5  # settle time after the reset pass and after each verification pass
RESET_VERIFY_PASSES = 3  # re-read every switch and re-click the ones still ON
OVERVIEW_TIMEOUT = 25  # "نمای کلی" must be found within this many seconds

# --------------------------------------------------------------------------------------
# Table extraction payload (React div-grid safe)
# --------------------------------------------------------------------------------------

EXTRACT_TABLE_JS = r"""
const norm = (s) => (s || '')
  .replace(/\u200c/g, ' ')
  .replace(/\u00a0/g, ' ')
  .replace(/\s+/g, ' ')
  .trim();
const cellText = (el) => norm(el.innerText || el.textContent || '');

const result = { headers: [], rows: [], strategy: null };

const readRow = (row) => {
  let cells = Array.from(row.querySelectorAll(
    '[role="gridcell"],[role="cell"],[role="columnheader"],[role="rowheader"]'
  ));
  if (!cells.length) {
    cells = Array.from(row.children).filter((c) => cellText(c) !== '');
  }
  return cells.map(cellText);
};

const looksNumeric = (v) => /^[\d.,+\-%\u06f0-\u06f9\u0660-\u0669 ]+$/.test(v);

// --- Strategy A: ARIA grid / table roles ---------------------------------------------
const rowNodes = Array.from(document.querySelectorAll('[role="row"]'));
if (rowNodes.length >= 2) {
  const headerRow = rowNodes.find((r) => r.querySelector('[role="columnheader"]'));
  let startIdx = 0;
  if (headerRow) {
    result.headers = readRow(headerRow);
    startIdx = rowNodes.indexOf(headerRow) + 1;
  }
  const body = [];
  for (let i = startIdx; i < rowNodes.length; i += 1) {
    const cells = readRow(rowNodes[i]);
    if (cells.some((c) => c !== '')) body.push(cells);
  }
  if (!result.headers.length && body.length) {
    const first = body[0];
    if (first.length && first.every((c) => c !== '' && !looksNumeric(c))) {
      result.headers = body.shift();
    }
  }
  if (body.length) {
    result.rows = body;
    result.strategy = 'aria-grid';
  }
}

// --- Strategy B: native <table> ------------------------------------------------------
if (!result.rows.length) {
  let best = null;
  let bestScore = 0;
  Array.from(document.querySelectorAll('table')).forEach((t) => {
    const score = t.querySelectorAll('tbody tr').length || t.querySelectorAll('tr').length;
    if (score > bestScore) {
      bestScore = score;
      best = t;
    }
  });
  if (best && bestScore) {
    const headRows = Array.from(best.querySelectorAll('thead tr'));
    const headRow = headRows[headRows.length - 1];
    result.headers = headRow ? Array.from(headRow.children).map(cellText) : [];
    const bodyRows = Array.from(best.querySelectorAll('tbody tr'));
    result.rows = bodyRows
      .map((tr) => Array.from(tr.children).map(cellText))
      .filter((r) => r.some((c) => c !== ''));
    if (result.rows.length) result.strategy = 'table';
  }
}

// --- Strategy C: class-based div grid ------------------------------------------------
if (!result.rows.length) {
  const byParent = new Map();
  Array.from(document.querySelectorAll('div, li')).forEach((el) => {
    const cls = (el.className && el.className.toString) ? el.className.toString() : '';
    if (!/(^|[\s_-])(row|rows|item|items)([\s_-]|$)/i.test(cls)) return;
    if (!el.parentElement) return;
    const kids = Array.from(el.children).filter((c) => cellText(c) !== '');
    if (kids.length < 2) return;
    const list = byParent.get(el.parentElement) || [];
    list.push(kids.map(cellText));
    byParent.set(el.parentElement, list);
  });

  let bestRows = [];
  byParent.forEach((list) => {
    if (list.length > bestRows.length) bestRows = list;
  });

  if (bestRows.length >= 2) {
    const freq = {};
    bestRows.forEach((r) => {
      freq[r.length] = (freq[r.length] || 0) + 1;
    });
    const mode = Number(
      Object.keys(freq).sort((a, b) => freq[b] - freq[a])[0]
    );
    const clean = bestRows.filter((r) => r.length === mode);
    if (clean.length >= 2) {
      const first = clean[0];
      if (first.every((c) => c !== '' && !looksNumeric(c))) result.headers = clean.shift();
      result.rows = clean;
      result.strategy = 'class-grid';
    }
  }
}

return result;
"""

# --------------------------------------------------------------------------------------
# Small utilities
# --------------------------------------------------------------------------------------


_LOG_FILE: Optional[Path] = None


def log(message: str) -> None:
    """Echo to the console and, once the run log exists, append the same line to it."""
    line = f"[{datetime.now():%H:%M:%S}] {message}"
    print(line, flush=True)
    if _LOG_FILE is None:
        return
    try:
        with _LOG_FILE.open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")
    except OSError:
        pass  # logging must never break a batch


def start_run_log(folder: Path, stamp: str) -> Optional[Path]:
    """Create ``<stamp>__batch.log`` in the export folder and mirror :func:`log` into it.

    The file holds the console record of the run: detected filter names, reset warnings,
    scrape strategy, row counts and saved paths.  Called once per batch, right after the
    Jalali export folder exists, so it can be sent along when something goes wrong.
    """
    global _LOG_FILE

    path = unique_path(folder / f"{stamp}__batch.log")
    try:
        path.write_text(
            f"Tablokhani batch export - started {datetime.now():%Y-%m-%d %H:%M:%S}"
            f" (Jalali stamp {stamp})\n",
            encoding="utf-8",
        )
    except OSError as exc:
        print(f"Could not create the run log {path}: {exc}", flush=True)
        _LOG_FILE = None
        return None

    _LOG_FILE = path
    return path


def normalize_label(text: str) -> str:
    """Compare labels ignoring ZWNJ/whitespace differences that Selenium may introduce."""
    return re.sub(r"\s+", " ", (text or "").replace("\u200c", " ")).strip()


def _xpath_literal(value: str) -> str:
    if '"' not in value:
        return f'"{value}"'
    if "'" not in value:
        return f"'{value}'"
    parts = value.split('"')
    return "concat(" + ', \'"\', '.join(f'"{p}"' for p in parts) + ")"


_CLICKABLE_TAGS = {"button", "a", "label", "input", "summary"}
_CLICKABLE_ROLES = {"button", "tab", "switch", "checkbox", "radio", "menuitem", "option"}


def _clickable_ancestor(element, depth: int = 4):
    node = element
    for _ in range(depth + 1):
        try:
            tag = (node.tag_name or "").lower()
            role = (node.get_attribute("role") or "").lower()
        except (StaleElementReferenceException, WebDriverException):
            return None
        if tag in _CLICKABLE_TAGS or role in _CLICKABLE_ROLES:
            return node
        try:
            node = node.find_element(By.XPATH, "..")
        except (StaleElementReferenceException, WebDriverException):
            return element
    return element


def click_js(driver, element) -> None:
    """Force a click, bypassing overlays and non-standard ARIA state."""
    driver.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});"
        "arguments[0].click();",
        element,
    )


def find_clickable_by_text(driver, text: str, exact: bool = False, timeout: int = 20):
    """Find the smallest visible element containing ``text`` and its clickable ancestor."""
    xpath = (
        f"//*[normalize-space(.)={_xpath_literal(text)}]"
        if exact
        else f"//*[contains(normalize-space(.), {_xpath_literal(text)})]"
    )
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            candidates = [el for el in driver.find_elements(By.XPATH, xpath) if el.is_displayed()]
        except (StaleElementReferenceException, WebDriverException):
            candidates = []
        candidates.sort(key=lambda el: len(el.text or ""))
        for el in candidates:
            target = _clickable_ancestor(el)
            if target is not None:
                return target
        time.sleep(0.4)
    raise TimeoutException(f"Clickable element with text {text!r} was not found")


def wait_for_document(driver, timeout: int = PAGE_READY_TIMEOUT) -> None:
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )


# --------------------------------------------------------------------------------------
# Session (cookies + localStorage JWT)
# --------------------------------------------------------------------------------------


def clear_session_file() -> None:
    try:
        SESSION_FILE.unlink()
    except FileNotFoundError:
        pass


def save_session(driver) -> None:
    try:
        cookies = driver.get_cookies()
        local_storage = driver.execute_script(
            "const out = {};"
            "for (let i = 0; i < localStorage.length; i += 1) {"
            "  const k = localStorage.key(i);"
            "  out[k] = localStorage.getItem(k);"
            "}"
            "return out;"
        ) or {}
    except WebDriverException as exc:
        log(f"Could not capture the session ({exc}); continuing without saving it.")
        return

    payload = {
        "cookies": cookies,
        "local_storage": local_storage,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
    }
    try:
        SESSION_FILE.write_bytes(pickle.dumps(payload))
        log(f"Session saved to {SESSION_FILE} (token keys: {', '.join(local_storage) or 'none'}).")
    except OSError as exc:
        log(f"Could not write {SESSION_FILE}: {exc}")


def restore_session(driver) -> bool:
    if not SESSION_FILE.exists():
        return False
    try:
        payload = pickle.loads(SESSION_FILE.read_bytes())
    except Exception as exc:  # corrupt/old pickle
        log(f"Session file is unreadable ({exc}); ignoring it.")
        return False

    log(f"Restoring session saved at {payload.get('saved_at', 'unknown time')}.")
    driver.get(BASE_URL)
    wait_for_document(driver, 45)

    allowed_cookie_keys = {"name", "value", "domain", "path", "expiry", "secure", "httpOnly", "sameSite"}
    for cookie in payload.get("cookies") or []:
        clean = {k: v for k, v in cookie.items() if k in allowed_cookie_keys}
        if clean.get("sameSite") not in (None, "Strict", "Lax", "None"):
            clean.pop("sameSite", None)
        try:
            driver.add_cookie(clean)
        except WebDriverException as exc:
            log(f"Cookie {clean.get('name')!r} rejected: {exc}")

    for key, value in (payload.get("local_storage") or {}).items():
        try:
            driver.execute_script(
                "window.localStorage.setItem(arguments[0], arguments[1]);", key, value
            )
        except WebDriverException:
            pass
    return True


# --------------------------------------------------------------------------------------
# Login flow
# --------------------------------------------------------------------------------------


def is_authenticated(driver) -> bool:
    wait_for_document(driver, 45)
    time.sleep(1.0)
    if "/auth" in (driver.current_url or ""):
        return False
    try:
        if driver.find_elements(By.CSS_SELECTOR, "input[type='password']"):
            return False
    except WebDriverException:
        pass
    return True


def perform_login(driver) -> None:
    driver.get(LOGIN_URL)
    wait_for_document(driver)
    wait = WebDriverWait(driver, 30)

    # The page defaults to the "Mobile Number" tab; force-click the email/password tab.
    # Same XPath + JS click as the tested direct_login.py, with a generic fallback.
    try:
        tab = wait.until(EC.element_to_be_clickable((By.XPATH, EMAIL_TAB_XPATH)))
    except TimeoutException:
        tab = find_clickable_by_text(driver, LOGIN_TAB_TEXT, timeout=20)
    click_js(driver, tab)
    time.sleep(1.0)
    log("Email/password tab selected.")

    email = (os.environ.get("TABLOKHANI_EMAIL") or input("Email: ")).strip()
    password = os.environ.get("TABLOKHANI_PASSWORD") or getpass.getpass("Password: ")
    if not email or not password:
        raise RuntimeError("Email and password are required.")

    email_input = wait.until(EC.presence_of_element_located((By.XPATH, EMAIL_INPUT_XPATH)))
    email_input.clear()
    email_input.send_keys(email)

    password_input = wait.until(
        EC.presence_of_element_located((By.XPATH, PASSWORD_INPUT_XPATH))
    )
    password_input.clear()
    password_input.send_keys(password)

    try:
        submit = wait.until(
            EC.presence_of_element_located((By.XPATH, EXACT_SUBMIT_BUTTON_XPATH))
        )
    except TimeoutException:
        submit = wait.until(EC.presence_of_element_located((By.XPATH, SUBMIT_BUTTON_XPATH)))
    click_js(driver, submit)

    log("Waiting for the login response...")
    try:
        WebDriverWait(driver, 60).until(lambda d: "/auth" not in (d.current_url or ""))
    except TimeoutException:
        raise RuntimeError(
            "Login did not complete (still on /auth). Check the credentials, or whether "
            "an OTP/CAPTCHA is being requested."
        )

    time.sleep(2.0)
    save_session(driver)
    log("Login successful.")


# --------------------------------------------------------------------------------------
# Navigation
# --------------------------------------------------------------------------------------


def open_stock_page(driver) -> None:
    """Mandatory step: the login redirect lands on /, so go to the stock page explicitly."""
    log(f"Navigating to {STOCK_URL}")
    driver.get(STOCK_URL)
    wait_for_document(driver)
    try:
        WebDriverWait(driver, 45).until(
            lambda d: d.execute_script(
                "return document.querySelectorAll('button,[role=\"tab\"],[role=\"switch\"],input,table,[role=\"row\"]').length"
            )
            > 0
        )
    except TimeoutException:
        log("Stock page UI did not report any controls; continuing anyway.")
    time.sleep(1.5)


def _find_overview_tab(driver, timeout: int = OVERVIEW_TIMEOUT):
    """Locate the overview tab by *normalized exact* text.

    The stock page renders two sibling tabs, ``لحظه ای `` (trailing space/ZWNJ) and
    `` نمای کلی``.  ``normalize_label`` folds ZWNJ and repeated whitespace, so an exact
    comparison on the normalized text selects the overview tab and never the live one.
    """
    xpath = f"//*[contains(normalize-space(.), {_xpath_literal(OVERVIEW_TAB_TEXT)})]"
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            candidates = [el for el in driver.find_elements(By.XPATH, xpath) if el.is_displayed()]
        except (StaleElementReferenceException, WebDriverException):
            candidates = []
        exact = [el for el in candidates if normalize_label(el.text) == OVERVIEW_TAB_TEXT]
        exact.sort(key=lambda el: len(el.text or ""))
        for el in exact:
            target = _clickable_ancestor(el)
            if target is not None:
                return target
        time.sleep(0.4)
    raise TimeoutException(f"Overview tab {OVERVIEW_TAB_TEXT!r} was not found")


def select_overview(driver) -> bool:
    """Force the "نمای کلی" (overview) view with a JavaScript click.

    This runs unconditionally, before any switch is touched, before scraping and
    before ``reset_toggles``.  Clicking an already-active tab is harmless.

    Returns True only when the click actually went through; the caller may proceed
    with the current view when it did not (a warning is logged either way).
    """
    try:
        tab = _find_overview_tab(driver, timeout=OVERVIEW_TIMEOUT)
    except TimeoutException:
        log(
            "WARNING: the overview tab 'نمای کلی' was not found within "
            f"{OVERVIEW_TIMEOUT}s; continuing with the current view."
        )
        return False

    try:
        click_js(driver, tab)
    except (StaleElementReferenceException, WebDriverException) as exc:
        log(f"WARNING: forcing the overview view failed ({exc}); continuing with the current view.")
        return False

    time.sleep(2.0)
    log("Switched to overview view (نمای کلی).")
    return True


# --------------------------------------------------------------------------------------
# Sidebar filter toggles
# --------------------------------------------------------------------------------------

SWITCH_SELECTORS = (
    "[role='switch']",
    "input[type='checkbox']",
    "button[aria-checked]",
    "[class*='switch']",
    "[class*='Switch']",
    "[class*='toggle']",
    "[class*='Toggle']",
)


def _switch_elements(driver) -> List:
    found = []
    seen = set()
    for selector in SWITCH_SELECTORS:
        try:
            elements = driver.find_elements(By.CSS_SELECTOR, selector)
        except WebDriverException:
            continue
        for el in elements:
            try:
                if el.id in seen or not el.is_displayed():
                    continue
                if (el.size.get("height") or 0) > 90:  # a whole panel, not a switch
                    continue
                seen.add(el.id)
                found.append(el)
            except (StaleElementReferenceException, WebDriverException):
                continue
    return found


def _label_for_switch(driver, element) -> str:
    """Best-effort label: aria-label, <label for>, then the nearest sibling text."""
    try:
        aria = (element.get_attribute("aria-label") or "").strip()
        if len(aria) >= 2:
            return normalize_label(aria)
    except WebDriverException:
        pass

    try:
        element_id = element.get_attribute("id")
        if element_id:
            labels = driver.find_elements(By.CSS_SELECTOR, f"label[for='{element_id}']")
            if labels:
                text = normalize_label(labels[0].text)
                if len(text) >= 2:
                    return text
    except WebDriverException:
        pass

    node = element
    for _ in range(4):
        try:
            parent = node.find_element(By.XPATH, "..")
            siblings = parent.find_elements(By.XPATH, "./*")
            own_rect = element.rect
        except (StaleElementReferenceException, WebDriverException):
            break

        own_top = own_rect.get("y", 0)
        own_left = own_rect.get("x", 0)
        own_bottom = own_top + own_rect.get("height", 0)
        own_y = own_top + own_rect.get("height", 0) / 2

        # The sidebar renders the label text to the LEFT of the toggle, so a left-hand
        # sibling that overlaps the switch vertically wins over a right-hand one.
        left_best: Optional[Tuple[float, int, str]] = None
        best: Optional[Tuple[float, int, str]] = None
        for sibling in siblings:
            try:
                if sibling.id == element.id or not sibling.is_displayed():
                    continue
                text = normalize_label(sibling.text)
                if not (2 <= len(text) <= 80):
                    continue
                rect = sibling.rect
                sib_top = rect.get("y", 0)
                sib_bottom = sib_top + rect.get("height", 0)
                distance = abs(sib_top + rect.get("height", 0) / 2 - own_y)
                is_left = rect.get("x", 0) + rect.get("width", 0) <= own_left + 4
                overlaps = min(own_bottom, sib_bottom) - max(own_top, sib_top) > 0
            except (StaleElementReferenceException, WebDriverException):
                continue
            candidate = (distance, -len(text), text)
            if is_left and overlaps and (left_best is None or candidate < left_best):
                left_best = candidate
            if best is None or candidate < best:
                best = candidate

        if left_best is not None:
            return left_best[2]
        if best is not None:
            return best[2]
        node = parent

    return ""


def discover_toggles(driver, timeout: int = 60) -> Dict[str, Tuple[str, object]]:
    """Map normalized label -> (label, switch element). Retries while the sidebar loads."""
    deadline = time.time() + timeout
    mapping: Dict[str, Tuple[str, object]] = {}
    while time.time() < deadline:
        mapping = {}
        for element in _switch_elements(driver):
            label = _label_for_switch(driver, element)
            key = normalize_label(label)
            if not key or key in mapping:
                continue
            mapping[key] = (label, element)
        if mapping:
            return mapping
        time.sleep(1.0)
    return mapping


def _background_looks_active(element) -> Optional[bool]:
    """CSS fallback for switches whose data-state/aria state is missing.

    A filled accent colour (the RGB channels differ noticeably) reads as ON; a neutral
    white/grey/transparent background reads as OFF.  Returns None when the computed
    background cannot be parsed.
    """
    try:
        raw = (element.value_of_css_property("background-color") or "").strip()
    except (StaleElementReferenceException, WebDriverException):
        return None

    match = re.match(r"rgba?\(([^)]+)\)", raw, re.IGNORECASE)
    if not match:
        return None
    parts = [part.strip() for part in match.group(1).split(",")]
    try:
        channels = [float(part) for part in parts[:3]]
        alpha = float(parts[3]) if len(parts) > 3 else 1.0
    except ValueError:
        return None
    if len(channels) < 3:
        return None

    if alpha <= 0.05:
        return False
    spread = max(channels) - min(channels)
    brightness = sum(channels) / 3
    return bool(spread >= 30 and brightness < 245)


def _switch_is_on(element) -> Optional[bool]:
    try:
        aria = (element.get_attribute("aria-checked") or "").lower()
        if aria in ("true", "false"):
            return aria == "true"

        pressed = (element.get_attribute("aria-pressed") or "").lower()
        if pressed in ("true", "false"):
            return pressed == "true"

        state = (element.get_attribute("data-state") or "").lower()
        if state in ("checked", "on"):
            return True
        if state in ("unchecked", "off"):
            return False

        if (element.tag_name or "").lower() == "input":
            return bool(element.is_selected())

        inner = element.find_elements(By.CSS_SELECTOR, "input[type='checkbox']")
        if inner:
            return bool(inner[0].is_selected())

        classes = (element.get_attribute("class") or "").lower()
        if re.search(r"(^|[\s_-])(checked|active|selected|on)([\s_-]|$)", classes):
            return True
        if re.search(r"(^|[\s_-])(unchecked|inactive|off)([\s_-]|$)", classes):
            return False
    except (StaleElementReferenceException, WebDriverException):
        return None

    # Last resort: the switch's own fill colour.
    return _background_looks_active(element)


def _lookup_toggle(mapping: Dict[str, Tuple[str, object]], label: str):
    key = normalize_label(label)
    if key in mapping:
        return mapping[key]
    for candidate_key, value in mapping.items():
        if key and (key in candidate_key or candidate_key in key):
            return value
    return None


def set_toggle(driver, label: str, desired_on: bool, attempts: int = 3) -> bool:
    """Set one filter; re-finds the element every attempt to survive stale references."""
    for attempt in range(1, attempts + 1):
        entry = _lookup_toggle(discover_toggles(driver, timeout=10), label)
        if entry is None:
            log(f"  Filter {label!r} not found in the sidebar (attempt {attempt}).")
            time.sleep(1.0)
            continue

        _, element = entry
        state = _switch_is_on(element)
        if state == desired_on:
            return True

        try:
            click_js(driver, element)
        except (StaleElementReferenceException, WebDriverException) as exc:
            log(f"  Click on {label!r} failed ({exc}); retrying.")
            time.sleep(0.8)
            continue

        for _ in range(12):
            time.sleep(0.3)
            try:
                entry = _lookup_toggle(discover_toggles(driver, timeout=8), label)
                if entry is None:
                    break
                new_state = _switch_is_on(entry[1])
            except (StaleElementReferenceException, WebDriverException):
                continue
            if new_state is None or new_state == desired_on:
                return True

    log(f"  Could not switch {label!r} {'ON' if desired_on else 'OFF'}.")
    return False


def reset_toggles(driver) -> int:
    """Turn every sidebar toggle OFF, then verify and re-click the stragglers.

    Only the right-hand sidebar switches from ``_switch_elements`` are touched: the
    global chips at the top (فقط نمادهای پرتقاضا, فقط نمادهای پربحث, همه صنایع) are
    never part of that set.  After the first pass the state is re-read and any switch
    still reporting ON is clicked again, up to ``RESET_VERIFY_PASSES`` times.
    """
    mapping = discover_toggles(driver)
    if not mapping:
        log("No sidebar filters detected to reset.")
        return 0

    labels = [label for label, _ in mapping.values()]
    log(f"Resetting {len(labels)} sidebar filter(s) to OFF.")
    for label in labels:
        set_toggle(driver, label, False)
    time.sleep(POST_RESET_WAIT)

    for pass_number in range(1, RESET_VERIFY_PASSES + 1):
        still_on = [
            label
            for label, element in discover_toggles(driver, timeout=10).values()
            if _switch_is_on(element) is True
        ]
        if not still_on:
            break
        log(
            f"  Reset verification pass {pass_number}: {len(still_on)} filter(s) still ON; "
            "switching them off again."
        )
        for label in still_on:
            set_toggle(driver, label, False)
        time.sleep(POST_RESET_WAIT)

    remaining = [
        label
        for label, element in discover_toggles(driver, timeout=10).values()
        if _switch_is_on(element) is True
    ]
    log(f"Reset {len(labels)} sidebar filter(s) to OFF.")
    if remaining:
        log("  Warning: still ON after reset: " + ", ".join(remaining))
    return len(labels)


# --------------------------------------------------------------------------------------
# Table scraping & export
# --------------------------------------------------------------------------------------


def _dedupe_headers(headers: Sequence[str], width: int) -> List[str]:
    result: List[str] = []
    seen: Dict[str, int] = {}
    for index in range(width):
        raw = (headers[index] if index < len(headers) else "") or ""
        name = normalize_label(raw) or f"col_{index + 1}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        result.append(name)
    return result


def _build_frame(payload: Optional[dict]) -> pd.DataFrame:
    payload = payload or {}
    headers = [h for h in (payload.get("headers") or []) if isinstance(h, str)]
    rows = [r for r in (payload.get("rows") or []) if isinstance(r, list)]
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        return pd.DataFrame()

    width = max([len(headers)] + [len(r) for r in rows])
    columns = _dedupe_headers(headers, width)
    normalized = [list(r) + [""] * (width - len(r)) for r in rows]
    return pd.DataFrame(normalized, columns=columns)


GRID_COUNT_JS = "return document.querySelectorAll('[role=\"row\"],[role=\"gridcell\"]').length;"


def wait_for_table_ready(
    driver, timeout: float = TABLE_TIMEOUT, settle: float = TABLE_SETTLE
) -> int:
    """Poll the grid element count until it stays unchanged for ``settle`` seconds.

    Single implementation of the "table finished loading" step: called explicitly before
    every scrape and reused at the top of :func:`scrape_table`.  Returns the last count.
    """
    deadline = time.time() + timeout
    last: Optional[int] = None
    stable_since: Optional[float] = None
    count = 0

    while time.time() < deadline:
        try:
            count = int(driver.execute_script(GRID_COUNT_JS) or 0)
        except (WebDriverException, TypeError, ValueError):
            count = 0

        if count and count == last:
            if stable_since is None:
                stable_since = time.time()
            elif time.time() - stable_since >= settle:
                return count
        else:
            stable_since = None
        last = count
        time.sleep(0.5)
    return count


def scrape_table(driver, timeout: int = TABLE_TIMEOUT) -> Tuple[pd.DataFrame, str]:
    """Wait until the grid stops changing, then extract it."""
    wait_for_table_ready(driver, timeout=timeout)
    deadline = time.time() + timeout
    best_payload: Optional[dict] = None
    best_rows = 0
    last_count: Optional[int] = None
    stable_since: Optional[float] = None

    while time.time() < deadline:
        try:
            payload = driver.execute_script(EXTRACT_TABLE_JS) or {}
        except WebDriverException as exc:
            log(f"  Table extraction error: {exc}")
            payload = {}

        rows = payload.get("rows") or []
        count = len(rows)
        if count:
            if count == last_count:
                if stable_since is None:
                    stable_since = time.time()
                elif time.time() - stable_since >= TABLE_SETTLE:
                    break
            else:
                stable_since = None
            if count >= best_rows:
                best_rows = count
                best_payload = payload
        else:
            stable_since = None
        last_count = count
        time.sleep(0.7)

    frame = _build_frame(best_payload)
    strategy = (best_payload or {}).get("strategy") or "none"
    if frame.empty:
        frame, strategy = _fallback_html_frame(driver)
    return frame, strategy


def _fallback_html_frame(driver) -> Tuple[pd.DataFrame, str]:
    """lxml/pandas fallback for grids the JS payload cannot read."""
    try:
        tables = pd.read_html(driver.page_source)
    except Exception:
        return pd.DataFrame(), "none"
    if not tables:
        return pd.DataFrame(), "none"
    best = max(tables, key=lambda f: f.shape[0] * max(f.shape[1], 1))
    if best.empty:
        return pd.DataFrame(), "none"
    best.columns = _dedupe_headers([str(c) for c in best.columns], best.shape[1])
    return best, "pandas-read_html"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    return path


def export_frame(frame: pd.DataFrame, folder: Path, filter_label: str, stamp: str) -> Path:
    """Write ``<stamp>__<filter>.xlsx`` where the filter is the ZWNJ-folded sidebar label."""
    label = normalize_label(filter_label)
    filename = f"{stamp}__{safe_filename(label, 90)}.xlsx"
    path = unique_path(folder / filename)
    sheet_name = safe_filename(label, 28) or "table"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name=sheet_name)
    return path


# --------------------------------------------------------------------------------------
# Filter selection
# --------------------------------------------------------------------------------------


def select_filters(labels: List[str], wanted: Optional[str]) -> List[str]:
    """Resolve --filters (names, indices, ranges or 'all') or ask interactively."""
    if not labels:
        return []

    print("\nAvailable filters:")
    for index, label in enumerate(labels, start=1):
        print(f"  {index:>2}. {label}")

    if wanted is None:
        if not sys.stdin or not sys.stdin.isatty():
            wanted = "all"
        else:
            answer = input(
                "\nSelect filters to export (e.g. 1,3,5-7 or 'all') [all]: "
            ).strip()
            wanted = answer or "all"

    if wanted.strip().lower() in ("all", "*", ""):
        return list(labels)

    chosen: List[str] = []
    normalized_labels = [normalize_label(label) for label in labels]
    for token in re.split(r"[,\u060c;]+", wanted):
        token = token.strip()
        if not token:
            continue
        if re.fullmatch(r"\d+", token):
            index = int(token) - 1
            if 0 <= index < len(labels):
                chosen.append(labels[index])
            else:
                log(f"Ignoring index {token}: out of range.")
            continue
        range_match = re.fullmatch(r"(\d+)\s*-\s*(\d+)", token)
        if range_match:
            start, end = int(range_match.group(1)), int(range_match.group(2))
            for index in range(min(start, end) - 1, max(start, end)):
                if 0 <= index < len(labels):
                    chosen.append(labels[index])
            continue
        needle = normalize_label(token)
        matches = [label for label, norm in zip(labels, normalized_labels) if needle in norm]
        if matches:
            chosen.extend(matches)
        else:
            log(f"No filter matched {token!r}; skipping it.")

    # de-duplicate, preserving sidebar order
    ordered = [label for label in labels if label in set(chosen)]
    if not ordered:
        log("Nothing matched the selection; exporting all filters instead.")
        return list(labels)
    return ordered


# --------------------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------------------


def build_driver(headless: bool = False):
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1600,1000")
    options.add_argument("--lang=fa-IR")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(120)
    return driver


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Auto-login to tablokhani.com and batch-export every sidebar filter "
        "to Jalali-stamped Excel files."
    )
    parser.add_argument(
        "--filters",
        default=None,
        help="Filters to export: 'all', names (substring), indices, or ranges, "
        "e.g. '1,3,5-7' or 'کد به کد طلایی'. Prompts if omitted.",
    )
    parser.add_argument(
        "--export-dir",
        type=Path,
        default=None,
        help=f"Root export directory (default: {DEFAULT_EXPORT_ROOT}).",
    )
    parser.add_argument("--headless", action="store_true", help="Run Chrome headless.")
    parser.add_argument(
        "--no-reset",
        action="store_true",
        help="Do not turn every filter OFF before the batch starts.",
    )
    parser.add_argument(
        "--keep-open",
        action="store_true",
        help="Leave the browser open after the batch (until Enter is pressed).",
    )
    parser.add_argument(
        "--dump",
        action="store_true",
        help="Save the stock page HTML into the export folder for debugging.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)

    root = args.export_dir or DEFAULT_EXPORT_ROOT
    # The folder stamp is taken once per run; file stamps are taken per filter, at the
    # moment that filter's table finished loading.
    folder_stamp = format_jalali(datetime.now(), FOLDER_STAMP_TEMPLATE)
    folder = root / folder_stamp
    try:
        folder.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        log(f"Cannot create export folder {folder}: {exc}")
        return 2
    log(f"Export folder (Jalali stamp {folder_stamp}): {folder}")

    run_log = start_run_log(folder, folder_stamp)
    if run_log is not None:
        log(f"Run log: {run_log}")

    driver = build_driver(headless=args.headless)
    results: List[Tuple[str, str, str]] = []  # (filter, status, path/message)

    try:
        restore_session(driver)
        open_stock_page(driver)

        if not is_authenticated(driver):
            log("No valid session; signing in with email and password.")
            clear_session_file()
            perform_login(driver)
            open_stock_page(driver)
            if not is_authenticated(driver):
                raise RuntimeError("Still on the auth page after login; aborting.")

        select_overview(driver)

        if args.dump:
            dump_path = folder / f"{folder_stamp}__stock_notification.html"
            dump_path.write_text(driver.page_source, encoding="utf-8")
            log(f"Page HTML saved to {dump_path}")

        mapping = discover_toggles(driver)
        if not mapping:
            log("No sidebar filters were detected. Saving the whole table once.")
            log("  Waiting for the table to finish loading...")
            wait_for_table_ready(driver, timeout=TABLE_TIMEOUT, settle=1.0)
            frame, strategy = scrape_table(driver)
            if frame.empty:
                log("The table was empty; nothing to export.")
                return 1
            path = export_frame(
                frame, folder, "overview", format_jalali(datetime.now(), FILE_STAMP_TEMPLATE)
            )
            log(f"Saved {len(frame)} rows -> {path} ({strategy})")
            return 0

        labels = [label for label, _ in mapping.values()]
        log(f"Detected {len(labels)} filter(s): " + " | ".join(labels))

        if not args.no_reset:
            reset_toggles(driver)

        selected = select_filters(labels, args.filters)
        log(f"Exporting {len(selected)} filter(s).\n")

        for position, label in enumerate(selected, start=1):
            log(f"[{position}/{len(selected)}] {label}")
            try:
                if not set_toggle(driver, label, True):
                    results.append((label, "toggle failed", ""))
                    continue
                time.sleep(POST_TOGGLE_WAIT)

                log("  Waiting for the table to finish loading...")
                wait_for_table_ready(driver, timeout=TABLE_TIMEOUT, settle=1.0)
                frame, strategy = scrape_table(driver)
                if frame.empty:
                    log("  Table is empty for this filter; skipping the file.")
                    results.append((label, "empty table", ""))
                    continue

                # Jalali stamp of the moment this filter's table finished loading.
                stamp = format_jalali(datetime.now(), FILE_STAMP_TEMPLATE)
                path = export_frame(frame, folder, label, stamp)
                log(f"  {len(frame)} rows x {frame.shape[1]} cols -> {path.name} ({strategy})")
                results.append((label, "ok", str(path)))
            except (StaleElementReferenceException, TimeoutException, WebDriverException) as exc:
                log(f"  Failed: {exc}")
                results.append((label, f"error: {exc}".strip(), ""))
            except Exception as exc:  # keep the batch alive
                log(f"  Unexpected failure: {exc}")
                results.append((label, f"error: {exc}", ""))
            finally:
                try:
                    set_toggle(driver, label, False)
                    time.sleep(0.8)
                except Exception:
                    pass

    except KeyboardInterrupt:
        log("Interrupted by the user.")
        return 130
    except Exception as exc:
        log(f"Fatal: {exc}")
        return 1
    finally:
        if args.keep_open:
            try:
                input("Press Enter to close the browser...")
            except EOFError:
                pass
        try:
            driver.quit()
        except WebDriverException:
            pass

    # Summary ---------------------------------------------------------------------
    # Goes through log() so the run record in the .log file ends with the same summary.
    log("=" * 78)
    log(f"Batch finished. Folder (Jalali): {folder}")
    ok = sum(1 for _, status, _ in results if status == "ok")
    log(f"Exported {ok}/{len(results)} filter(s).")
    for label, status, detail in results:
        marker = "OK " if status == "ok" else "-- "
        log(f"  {marker}{label}: {status}" + (f" -> {detail}" if detail else ""))
    if run_log is not None:
        log(f"Run log saved to {run_log}")
    log("=" * 78)
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
