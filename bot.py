"""Playwright automation bot for PMAY-G AwaasPlus 2024 Sanction reports.

Security & compliance note:
- CAPTCHA is NEVER solved, bypassed, or automated by this bot.
- The user logs in manually (entering the CAPTCHA) inside the visible browser window.
- After login completes, the bot automates dropdown iteration, View Details scraping,
  checkpoint saving, and formatted Excel export.
"""

from __future__ import annotations

import json
import re
import threading
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from playwright.sync_api import (
    Browser,
    BrowserContext,
    Locator,
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

import portal_selectors as sel
from config import BotConfig, LOGIN_URL, SANCTION_URL, normalize_block_name
from excel_exporter import (
    export_master_workbook,
    export_per_block_workbooks,
    export_per_gp_workbooks,
)
from parser import extract_detail_metadata, extract_status_fields
from storage import BeneficiaryRecord, CheckpointStore


@dataclass
class SelectOption:
    value: str
    label: str


class SessionExpiredError(RuntimeError):
    """Raised when the portal redirects back to loginmaster.aspx."""


class PmaygSanctionBot:
    """Automates post-login extraction of AwaasPlus 2024 sanction status reports."""

    def __init__(
        self,
        config: BotConfig,
        stop_event: threading.Event | None = None,
    ) -> None:
        self.cfg = config
        self.stop_event = stop_event or threading.Event()
        self.store = CheckpointStore(
            config.checkpoint_file, config.completed_slices_file
        )
        self._pw: Playwright | None = None
        self._browser: Browser | None = None
        self._context: BrowserContext | None = None
        self.page: Page | None = None

    # ------------------------------------------------------------------
    # Lifecycle & login
    # ------------------------------------------------------------------
    def start(self) -> None:
        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.launch(
            headless=False,
            slow_mo=50,
            args=["--start-maximized"],
        )
        self._context = self._browser.new_context(
            no_viewport=True,
            accept_downloads=True,
        )
        self._context.set_default_timeout(self.cfg.timeout_ms)
        self.page = self._context.new_page()

    def stop(self) -> None:
        try:
            if self._context:
                self._context.close()
            if self._browser:
                self._browser.close()
        finally:
            if self._pw:
                self._pw.stop()

    def _prefill_credentials_if_provided(self, page: Page) -> None:
        """Optionally fill user ID/password/financial year from config; never touch CAPTCHA."""
        if self.cfg.financial_year:
            fy_target = self.cfg.financial_year.strip()
            for css in sel.LOGIN_FY_SELECTORS:
                fy_loc = page.locator(css).first
                if fy_loc.count() > 0 and fy_loc.is_visible():
                    try:
                        matched_val = fy_loc.evaluate(
                            """(el, target) => {
                                const opt = Array.from(el.options).find(
                                    o => (o.text || '').trim() === target || (o.value || '').trim() === target || (o.text || '').includes(target)
                                );
                                return opt ? opt.value : null;
                            }""",
                            fy_target,
                        )
                        if matched_val:
                            fy_loc.select_option(value=matched_val)
                    except Exception:  # noqa: BLE001
                        pass
                    break
        if self.cfg.user_id:
            for css in sel.LOGIN_USER_SELECTORS:
                loc = page.locator(css).first
                if loc.count() > 0 and loc.is_visible():
                    loc.fill(self.cfg.user_id)
                    break
        if self.cfg.password:
            for css in sel.LOGIN_PASSWORD_SELECTORS:
                loc = page.locator(css).first
                if loc.count() > 0 and loc.is_visible():
                    loc.fill(self.cfg.password)
                    break

    def _get_live_url(self, page: Page) -> str:
        """Read current page URL without relying solely on cached sync property."""
        try:
            return str(page.evaluate("location.href") or page.url)
        except Exception:  # noqa: BLE001
            return page.url

    def _is_logged_in_url(self, url: str) -> bool:
        low = (url or "").lower()
        if "pmayg.dord.gov.in" not in low:
            return False
        # Exclude any login portal or login form URLs (loginmaster.aspx, login.aspx, etc.)
        if "login" in low or "logout" in low or "error" in low:
            return False
        return True

    def _is_dashboard_ready(self, page: Page) -> bool:
        """Confirm we are past all login/CAPTCHA screens and on the portal dashboard."""
        url = self._get_live_url(page)
        if not self._is_logged_in_url(url):
            return False
        low = url.lower()
        if any(k in low for k in ("dpcindexframe", "awaasplus-sanction", "indexframe")):
            return True
        try:
            body_text = page.evaluate("document.body ? document.body.innerText : ''") or ""
            return any(
                marker in body_text
                for marker in ("AwaasPlus 2024", "DRDA :", "Sanction")
            )
        except Exception:  # noqa: BLE001
            return False

    def _click_mis_data_entry_if_present(self, page: Page) -> None:
        """On loginmaster.aspx, click the first 'MIS DATA ENTRY -> Login' button."""
        if "loginmaster.aspx" not in self._get_live_url(page).lower():
            return
        try:
            card = (
                page.locator("div, section, article")
                .filter(has_text=re.compile(r"MIS\s+DATA\s+ENTRY", re.IGNORECASE))
                .filter(has=page.locator("a, button, input[type='submit'], input[type='button']"))
                .last
            )
            if card.count() > 0 and card.is_visible():
                btn = card.locator("a, button, input[type='submit'], input[type='button']").filter(
                    has_text=re.compile(r"Login", re.IGNORECASE)
                ).first
                if btn.count() > 0 and btn.is_visible():
                    print("[INFO] Clicking 'MIS DATA ENTRY -> Login'...", flush=True)
                    btn.click()
                    page.wait_for_load_state("domcontentloaded")
                    page.wait_for_timeout(1200)
        except Exception:  # noqa: BLE001
            pass

    def wait_for_manual_login(self, page: Page, reason: str = "initial") -> Page:
        """Open login portal, enter MIS DATA ENTRY, and wait for manual CAPTCHA login.

        Uses `page.wait_for_timeout(...)` instead of `time.sleep(...)` so Playwright's
        sync event loop keeps pumping URL/navigation events from Chromium.
        """
        current_url = self._get_live_url(page)
        if not self._is_dashboard_ready(page):
            if "pmayg.dord.gov.in" not in current_url.lower():
                page.goto(LOGIN_URL, wait_until="domcontentloaded")
                page.wait_for_timeout(800)
            self._click_mis_data_entry_if_present(page)
            self._prefill_credentials_if_provided(page)

        print("\n" + "=" * 72, flush=True)
        if reason == "session_expired":
            print("SESSION EXPIRED / सेशन समाप्त हो गया है।", flush=True)
        print("कृपया ब्राउज़र में लॉगिन करें:", flush=True)
        print("  1. यदि 'Login Portal' दिखे तो 'MIS DATA ENTRY -> Login' चुनें", flush=True)
        print("  2. User ID, Password, Financial Year और CAPTCHA स्वयं भरें", flush=True)
        print("  3. Login बटन दबाएं और डैशबोर्ड (AwaasPlus 2024) खुलने दें", flush=True)
        print("=" * 72, flush=True)

        deadline = time.monotonic() + self.cfg.login_timeout_sec
        while time.monotonic() < deadline:
            if self.stop_event.is_set():
                raise KeyboardInterrupt("Stopped by user")
            # Check all open tabs in case login opened in a new tab/window.
            pages = list(self._context.pages) if self._context else [page]
            for candidate in pages:
                if candidate.is_closed():
                    continue
                if self._is_dashboard_ready(candidate):
                    try:
                        candidate.wait_for_load_state("domcontentloaded", timeout=10_000)
                    except PlaywrightTimeoutError:
                        pass
                    candidate.wait_for_timeout(1200)
                    self.page = candidate
                    print(f"[OK] Login detected: {self._get_live_url(candidate)}", flush=True)
                    return candidate
            # IMPORTANT: pump Playwright sync event loop while waiting.
            target = pages[0] if pages and not pages[0].is_closed() else page
            target.wait_for_timeout(1000)

        raise TimeoutError(
            f"Manual login was not completed within {self.cfg.login_timeout_sec}s."
        )

    def _check_session_alive(self, page: Page) -> None:
        if "login" in self._get_live_url(page).lower():
            raise SessionExpiredError("Redirected to login page")

    # ------------------------------------------------------------------
    # Navigation & inspection
    # ------------------------------------------------------------------
    def navigate_to_sanction_page(self, page: Page) -> Page:
        """From dashboard, click AwaasPlus 2024 -> Sanction (NEW)."""
        if "awaasplus-sanction.aspx" in self._get_live_url(page).lower():
            return page

        # Search main page and any embedded frames/iframes (e.g. dpcindexframe2.aspx).
        prev_pages = len(self._context.pages) if self._context else 1
        for scope in [page, *page.frames]:
            for pattern in sel.SANCTION_LINK_PATTERNS:
                rx = re.compile(pattern, re.IGNORECASE)
                link = scope.locator("a").filter(has_text=rx).first
                try:
                    if link.count() > 0 and link.is_visible():
                        print("[INFO] Clicking AwaasPlus 2024 -> Sanction link...", flush=True)
                        link.click()
                        page.wait_for_timeout(2000)
                        if self._context and len(self._context.pages) > prev_pages:
                            new_page = self._context.pages[-1]
                            new_page.wait_for_load_state("domcontentloaded")
                            new_page.wait_for_timeout(1500)
                            self.page = new_page
                            self._check_session_alive(new_page)
                            return new_page
                        page.wait_for_load_state("domcontentloaded")
                        self._check_session_alive(page)
                        if "awaasplus-sanction.aspx" in self._get_live_url(page).lower():
                            return page
                except Exception:  # noqa: BLE001
                    continue

        # Fallback: direct navigation after authenticated session is established.
        print(f"[INFO] Navigating directly to {SANCTION_URL}", flush=True)
        page.goto(SANCTION_URL, wait_until="domcontentloaded")
        page.wait_for_timeout(1500)
        self._check_session_alive(page)
        return page

    def dump_inspect_snapshot(self, page: Page, tag: str = "snapshot") -> Path:
        """Save a screenshot and sanitized DOM summary into debug/ for selector tuning."""
        self.cfg.debug_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        png_path = self.cfg.debug_dir / f"{tag}_{ts}.png"
        json_path = self.cfg.debug_dir / f"{tag}_{ts}.json"

        page.screenshot(path=str(png_path), full_page=True)
        summary = page.evaluate(
            """() => {
                const text = (el) => (el?.innerText || el?.textContent || '').trim().replace(/\\s+/g, ' ').slice(0, 120);
                const selects = Array.from(document.querySelectorAll('select')).map(s => ({
                    id: s.id,
                    name: s.name,
                    ariaLabel: s.getAttribute('aria-label'),
                    visible: s.offsetParent !== null,
                    labelText: text(s.closest('div')?.querySelector('label') || document.querySelector(`label[for="${s.id}"]`)),
                    optionsCount: s.options.length,
                    sampleOptions: Array.from(s.options).slice(0, 15).map(o => ({ value: o.value, text: o.text.trim() })),
                }));
                const buttons = Array.from(document.querySelectorAll('button, input[type="submit"], input[type="button"], a[role="button"]'))
                    .filter(b => b.offsetParent !== null)
                    .slice(0, 40)
                    .map(b => ({ tag: b.tagName, id: b.id, className: b.className, text: text(b) || b.value || '' }));
                const tables = Array.from(document.querySelectorAll('table')).map(t => ({
                    id: t.id,
                    className: t.className,
                    visible: t.offsetParent !== null,
                    headers: Array.from(t.querySelectorAll('thead th, tr:first-child th')).map(th => text(th)),
                    rowCount: t.querySelectorAll('tbody tr').length,
                }));
                return { url: location.href, title: document.title, selects, buttons, tables };
            }"""
        )
        json_path.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"[INSPECT] Saved screenshot: {png_path}")
        print(f"[INSPECT] Saved DOM summary: {json_path}")
        return json_path

    # ------------------------------------------------------------------
    # Dropdown / Add Preferences helpers
    # ------------------------------------------------------------------
    def _ensure_preferences_open(self, page: Page) -> None:
        """Ensure the 'Add Preferences' modal/filters are visible on screen."""
        self._check_session_alive(page)
        if self._find_dropdown(page, "block", required=False) is not None:
            return

        # Prefer exact #addFiltersBtn observed on awaasplus-sanction.aspx
        add_btn = page.locator(sel.OPEN_FILTERS_BUTTON_ID).first
        if add_btn.count() > 0 and add_btn.is_visible():
            add_btn.click()
            page.wait_for_timeout(800)
            if self._find_dropdown(page, "block", required=False) is not None:
                return

        # Try clicking a button that re-opens Add Preferences.
        for pattern in sel.OPEN_PREFERENCES_BUTTON_PATTERNS:
            rx = re.compile(pattern, re.IGNORECASE)
            btn = page.locator("button, a").filter(has_text=rx).first
            if btn.count() > 0 and btn.is_visible():
                btn.click()
                page.wait_for_timeout(800)
                if self._find_dropdown(page, "block", required=False) is not None:
                    return

        # Reload sanction page to bring back the initial Add Preferences modal.
        page.goto(SANCTION_URL, wait_until="domcontentloaded")
        page.wait_for_timeout(1500)
        self._check_session_alive(page)

    def _find_dropdown(
        self, page: Page, field_name: str, required: bool = True
    ) -> Locator | None:
        """Find a visible <select> element, prioritizing exact Add Preferences modal IDs."""
        exact_id = sel.PREF_DROPDOWN_IDS.get(field_name)
        if exact_id:
            loc = page.locator(exact_id).first
            if loc.count() > 0 and loc.is_visible():
                return loc

        hints = sel.DROPDOWN_LABELS[field_name]
        selects = page.locator("select")
        count = selects.count()

        # Pass 1: match via associated <label>, container label, id, name, or aria-label.
        for idx in range(count):
            s = selects.nth(idx)
            if not s.is_visible():
                continue
            meta = s.evaluate(
                """(el) => {
                    const id = el.id || '';
                    const name = el.name || '';
                    const aria = el.getAttribute('aria-label') || '';
                    const explicitLabel = id ? (document.querySelector(`label[for="${id}"]`)?.innerText || '') : '';
                    const parentLabel = el.closest('div')?.querySelector('label')?.innerText || '';
                    const grandLabel = el.closest('div')?.parentElement?.querySelector('label')?.innerText || '';
                    const firstOpt = el.options[0]?.text || '';
                    return [id, name, aria, explicitLabel, parentLabel, grandLabel, firstOpt].join(' | ');
                }"""
            )
            meta_low = meta.lower()
            for hint in hints:
                if hint.lower() in meta_low:
                    return s

        if required:
            raise RuntimeError(
                f"Could not find visible '{field_name}' dropdown on {page.url}. "
                "Run `python main.py --inspect` to inspect the DOM and update portal_selectors.py."
            )
        return None

    def _get_select_options(self, select: Locator) -> list[SelectOption]:
        raw_options: list[dict[str, str]] = select.evaluate(
            """(el) => Array.from(el.options).map(o => ({ value: o.value, label: (o.text || '').trim() }))"""
        )
        options: list[SelectOption] = []
        for opt in raw_options:
            label = opt["label"]
            value = opt["value"]
            if not value or value in {"0", "-1"}:
                continue
            if any(re.search(pat, label, re.IGNORECASE) for pat in sel.PLACEHOLDER_OPTION_PATTERNS):
                continue
            options.append(SelectOption(value=value, label=label))
        return options

    def _wait_for_dependent_options(
        self, page: Page, field_name: str, timeout_sec: float = 10.0
    ) -> list[SelectOption]:
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() < deadline:
            dd = self._find_dropdown(page, field_name, required=False)
            if dd is not None:
                opts = self._get_select_options(dd)
                if opts:
                    return opts
            page.wait_for_timeout(400)
        dd = self._find_dropdown(page, field_name, required=False)
        return self._get_select_options(dd) if dd is not None else []

    def _select_by_option(self, page: Page, select: Locator, option: SelectOption) -> None:
        select.select_option(value=option.value)
        # Wait briefly for ASP.NET postback / JS state updates / cascading dropdowns.
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(900)

    def _filter_options(
        self, options: list[SelectOption], wanted: list[str]
    ) -> list[SelectOption]:
        if not wanted:
            return options
        wanted_low = {w.strip().lower() for w in wanted if w.strip()}
        matched = [
            o
            for o in options
            if o.label.lower() in wanted_low
            or any(w in o.label.lower() for w in wanted_low)
        ]
        return matched

    def _click_proceed(self, page: Page) -> None:
        exact_btn = page.locator(sel.PREF_PROCEED_BUTTON_ID).first
        if exact_btn.count() > 0 and exact_btn.is_visible():
            exact_btn.click()
            page.wait_for_load_state("domcontentloaded")
            page.wait_for_timeout(2000)
            return

        for pattern in sel.PROCEED_BUTTON_PATTERNS:
            rx = re.compile(pattern, re.IGNORECASE)
            btn = page.locator("button, input[type='submit'], input[type='button']").filter(has_text=rx).first
            if btn.count() > 0 and btn.is_visible():
                btn.click()
                page.wait_for_load_state("domcontentloaded")
                page.wait_for_timeout(2000)
                return
        # Fallback for <input type="submit" value="Proceed">
        inp = page.locator("input[value*='Proceed' i], input[value*='Submit' i]").first
        if inp.count() > 0 and inp.is_visible():
            inp.click()
            page.wait_for_load_state("domcontentloaded")
            page.wait_for_timeout(2000)
            return
        raise RuntimeError(
            "Could not find Proceed button. Run `python main.py --inspect` to update portal_selectors.py."
        )

    # ------------------------------------------------------------------
    # Table & View Details modal extraction
    # ------------------------------------------------------------------
    def _find_beneficiary_table(self, page: Page) -> tuple[Locator | None, dict[str, int]]:
        """Locate the main beneficiary report table and map column names to indices."""
        tables = page.locator("table")
        for idx in range(tables.count()):
            tbl = tables.nth(idx)
            if not tbl.is_visible():
                continue
            headers: list[str] = tbl.evaluate(
                """(t) => {
                    let ths = Array.from(t.querySelectorAll('thead th'));
                    if (ths.length === 0) {
                        const firstRow = t.querySelector('tr');
                        ths = firstRow ? Array.from(firstRow.querySelectorAll('th, td')) : [];
                    }
                    return ths.map(el => (el.innerText || el.textContent || '').trim().replace(/\\s+/g, ' '));
                }"""
            )
            if len(headers) < 3:
                continue
            col_map: dict[str, int] = {}
            for key, pats in sel.TABLE_COLUMN_PATTERNS.items():
                for c_idx, htext in enumerate(headers):
                    if any(re.search(pat, htext, re.IGNORECASE) for pat in pats):
                        col_map[key] = c_idx
                        break
            if "reg_id" in col_map or ("beneficiary_name" in col_map and "category" in col_map):
                return tbl, col_map
        return None, {}

    def _extract_modal_kv_and_text(self, target: Page | Locator) -> tuple[list[tuple[str, str]], str]:
        """Extract key-value pairs and plain text from a View Details modal or page."""
        data: dict[str, Any] = target.evaluate(
            """(root) => {
                const container = root instanceof Document ? root.body : root;
                const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
                const pairs = [];

                // 1. Table rows (th/td or 2-column td/td, or multi-pair rows)
                container.querySelectorAll('tr').forEach(tr => {
                    const cells = Array.from(tr.querySelectorAll('th, td')).map(c => clean(c.innerText));
                    if (cells.length === 2 && cells[0]) {
                        pairs.push([cells[0], cells[1]]);
                    } else if (cells.length >= 4 && cells.length % 2 === 0) {
                        for (let i = 0; i < cells.length; i += 2) {
                            if (cells[i]) pairs.push([cells[i], cells[i + 1]]);
                        }
                    } else if (cells.length === 3 && cells[0]) {
                        // e.g. Sr | Parameter | Status
                        pairs.push([cells[1], cells[2]]);
                    }
                });

                // 2. Definition lists (<dt>/<dd>)
                container.querySelectorAll('dt').forEach(dt => {
                    const dd = dt.nextElementSibling;
                    if (dd && dd.tagName.toLowerCase() === 'dd') {
                        pairs.push([clean(dt.innerText), clean(dd.innerText)]);
                    }
                });

                // 3. Two-column flex/grid cards or label+span pairs
                container.querySelectorAll('div, li, p').forEach(el => {
                    if (el.children.length === 2) {
                        const a = clean(el.children[0].innerText);
                        const b = clean(el.children[1].innerText);
                        if (a && b && a.length <= 120 && b.length <= 160 && !a.includes('\\n')) {
                            pairs.push([a, b]);
                        }
                    }
                });

                return {
                    pairs,
                    text: (container.innerText || '').trim(),
                };
            }"""
        )
        kv_pairs = [(str(k), str(v)) for k, v in data.get("pairs", []) if k]
        raw_text = str(data.get("text", ""))
        return kv_pairs, raw_text

    def _find_visible_modal(self, page: Page) -> Locator | None:
        for css in sel.MODAL_CONTAINER_SELECTORS:
            loc = page.locator(css).last
            if loc.count() > 0:
                try:
                    if loc.is_visible():
                        return loc
                except PlaywrightTimeoutError:
                    continue
        return None

    def _close_modal(self, page: Page) -> None:
        for css in sel.CLOSE_MODAL_SELECTORS:
            btn = page.locator(css).last
            if btn.count() > 0:
                try:
                    if btn.is_visible():
                        btn.click()
                        time.sleep(0.4)
                        return
                except PlaywrightTimeoutError:
                    continue
        page.keyboard.press("Escape")
        time.sleep(0.4)

    def _scrape_current_table_slice(
        self,
        page: Page,
        block_name: str,
        gp_name: str,
        scheme_name: str,
        category_name: str,
    ) -> int:
        saved_count = 0
        page_num = 1

        while True:
            self._check_session_alive(page)
            table, col_map = self._find_beneficiary_table(page)
            if table is None:
                # Check if page clearly shows "no record" message
                body_low = page.inner_text("body").lower()
                if any(k in body_low for k in ("no record", "no data", "not found", "0 entries")):
                    print(
                        f"  [INFO] No records for {block_name} / {gp_name} / "
                        f"{scheme_name} / {category_name}"
                    )
                    return 0
                print(
                    f"  [WARN] Could not locate report table for {block_name} / {gp_name}. "
                    "Saving inspect snapshot to debug/."
                )
                self.dump_inspect_snapshot(page, tag="missing_table")
                return saved_count

            rows = table.locator("tbody tr")
            row_count = rows.count()
            if row_count == 0:
                rows = table.locator("tr")
                row_count = rows.count()

            print(
                f"  [PAGE {page_num}] {block_name} | {gp_name} | {scheme_name} | "
                f"{category_name} — {row_count} rows"
            )

            for r_idx in range(row_count):
                if self.stop_event.is_set():
                    raise KeyboardInterrupt("Stopped by user")
                row = rows.nth(r_idx)
                cells = row.evaluate(
                    """(tr) => Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim().replace(/\\s+/g, ' '))"""
                )
                if not cells or len(cells) < 3:
                    continue

                def _col(key: str) -> str:
                    c_idx = col_map.get(key)
                    if c_idx is not None and c_idx < len(cells):
                        return cells[c_idx]
                    return ""

                reg_id = _col("reg_id")
                if not reg_id:
                    # Fallback regex for Chhattisgarh PMAYG registration IDs (e.g. CH200693361)
                    for val in cells:
                        if re.fullmatch(r"[A-Z]{2}\d{6,12}", val.strip()):
                            reg_id = val.strip()
                            break
                if not reg_id:
                    continue

                if not self.cfg.force_rescrape and self.store.has_record(
                    block_name, gp_name, reg_id
                ):
                    continue

                ben_name = _col("beneficiary_name")
                father_name = _col("father_name")
                cat_val = _col("category") or category_name
                priority_val = _col("priority")

                # Click "View Details" inside this row (retry up to max_retries).
                detail_kv: list[tuple[str, str]] = []
                detail_text = ""
                for attempt in range(1, self.cfg.max_retries + 1):
                    try:
                        view_btn = None
                        for pat in sel.VIEW_DETAILS_PATTERNS:
                            rx = re.compile(pat, re.IGNORECASE)
                            cand = row.locator("a, button").filter(has_text=rx).first
                            if cand.count() > 0 and cand.is_visible():
                                view_btn = cand
                                break
                        if view_btn is None:
                            print(f"    [WARN] No 'View Details' button for {reg_id}")
                            break

                        # Handle either in-page modal OR newly opened browser tab.
                        prev_pages = len(self._context.pages) if self._context else 1
                        view_btn.click()
                        time.sleep(max(0.6, self.cfg.action_delay_sec))
                        self._check_session_alive(page)

                        if self._context and len(self._context.pages) > prev_pages:
                            popup = self._context.pages[-1]
                            popup.wait_for_load_state("domcontentloaded")
                            time.sleep(0.6)
                            detail_kv, detail_text = self._extract_modal_kv_and_text(popup)
                            popup.close()
                        else:
                            modal = self._find_visible_modal(page)
                            if modal is not None:
                                detail_kv, detail_text = self._extract_modal_kv_and_text(modal)
                                self._close_modal(page)
                            else:
                                # Fallback: check if details expanded/navigated inline.
                                detail_kv, detail_text = self._extract_modal_kv_and_text(page)
                                if "awaasplus-sanction.aspx" not in page.url.lower():
                                    page.go_back(wait_until="domcontentloaded")
                                    time.sleep(1.0)
                        break
                    except SessionExpiredError:
                        raise
                    except Exception as exc:  # noqa: BLE001
                        if attempt == self.cfg.max_retries:
                            print(f"    [ERROR] Failed View Details for {reg_id}: {exc}")
                        else:
                            time.sleep(1.0)

                statuses = extract_status_fields(detail_kv, detail_text)
                meta = extract_detail_metadata(detail_kv)

                record = BeneficiaryRecord(
                    block_name=normalize_block_name(block_name),
                    gram_panchayat=meta.get("gram_panchayat") or gp_name,
                    reg_id=meta.get("reg_id") or reg_id,
                    beneficiary_name=meta.get("beneficiary_name") or ben_name,
                    father_name=meta.get("father_name") or father_name,
                    category=meta.get("category") or cat_val,
                    scheme=scheme_name,
                    priority=priority_val,
                    village=meta.get("village", ""),
                    reason_summary=meta.get("reason_summary", ""),
                    geo_tagged=statuses["geo_tagged"],
                    job_card_verified=statuses["job_card_verified"],
                    aadhaar_seeding=statuses["aadhaar_seeding"],
                    aadhaar_matched_vbgramg=statuses["aadhaar_matched_vbgramg"],
                    aadhaar_not_dup_pmayg=statuses["aadhaar_not_dup_pmayg"],
                    aadhaar_not_dup_pmayu=statuses["aadhaar_not_dup_pmayu"],
                    ekyc_done=statuses["ekyc_done"],
                    ai_validation=statuses["ai_validation"],
                    raw_details={k: v for k, v in detail_kv[:50]},
                )
                self.store.save_record(record)
                saved_count += 1
                print(
                    f"    [+] {record.reg_id} | {record.beneficiary_name} | "
                    f"Geo:{record.geo_tagged or '?'} JC:{record.job_card_verified or '?'} "
                    f"Seed:{record.aadhaar_seeding or '?'} eKYC:{record.ekyc_done or '?'}"
                )

            # Check for pagination "Next" button.
            next_btn = None
            for css in sel.NEXT_PAGE_SELECTORS:
                cand = page.locator(css).first
                if cand.count() > 0:
                    try:
                        if cand.is_visible() and cand.is_enabled():
                            next_btn = cand
                            break
                    except PlaywrightTimeoutError:
                        continue
            if next_btn is None:
                break
            next_btn.click()
            page.wait_for_load_state("domcontentloaded")
            time.sleep(1.2)
            page_num += 1

        return saved_count

    # ------------------------------------------------------------------
    # Excel exports
    # ------------------------------------------------------------------
    def export_reports(self) -> None:
        grouped = self.store.records_by_block()
        master_path = export_master_workbook(grouped, self.cfg.output_xlsx)
        print(f"[EXPORT] Master Excel updated: {master_path} ({len(self.store.all_records())} records)")
        if self.cfg.export_by_block:
            block_dir = self.cfg.output_xlsx.parent / "by_block"
            paths = export_per_block_workbooks(grouped, block_dir)
            if paths:
                print(f"[EXPORT] Per-block Excel files updated in {block_dir}/ ({len(paths)} files)")
        if self.cfg.export_by_gp:
            gp_dir = self.cfg.output_xlsx.parent / "by_gp"
            paths = export_per_gp_workbooks(grouped, gp_dir)
            if paths:
                print(f"[EXPORT] Per-GP Excel files updated in {gp_dir}/ ({len(paths)} files)")

    # ------------------------------------------------------------------
    # Main orchestration loop
    # ------------------------------------------------------------------
    def run(self) -> None:
        self.start()
        assert self.page is not None
        page = self.page

        try:
            page = self.wait_for_manual_login(page, reason="initial")
            if self.cfg.minimize_after_login and self._context is not None:
                try:
                    cdp = self._context.new_cdp_session(page)
                    win = cdp.send("Browser.getWindowForTarget")
                    cdp.send(
                        "Browser.setWindowBounds",
                        {
                            "windowId": win["windowId"],
                            "bounds": {"windowState": "minimized"},
                        },
                    )
                    print("[INFO] Browser minimized — running in background.", flush=True)
                except Exception:  # noqa: BLE001
                    pass
            page = self.navigate_to_sanction_page(page)

            if self.cfg.inspect_only:
                self.dump_inspect_snapshot(page, tag="sanction_page")
                input(
                    "\n[INSPECT] Open any dropdown/modal you want to inspect, "
                    "then press Enter to capture a second snapshot (or Ctrl+C to quit): "
                )
                self.dump_inspect_snapshot(page, tag="sanction_modal")
                return

            self._run_extraction_loop(page)
            self.export_reports()
            print("\n[DONE] All requested slices processed.")
        except KeyboardInterrupt:
            print("\n[INTERRUPTED] Saving partial Excel report before exit...")
            self.export_reports()
        finally:
            self.stop()

    def _run_extraction_loop(self, page: Page) -> None:
        self._ensure_preferences_open(page)
        block_dd = self._find_dropdown(page, "block")
        assert block_dd is not None
        block_options = self._filter_options(
            self._get_select_options(block_dd), self.cfg.blocks
        )
        if not block_options:
            print("[WARN] No matching Block options found. Dumping inspect snapshot.")
            self.dump_inspect_snapshot(page, tag="no_blocks")
            return

        print(f"[INFO] Blocks to process: {[b.label for b in block_options]}")

        for block_opt in block_options:
            block_title = normalize_block_name(block_opt.label)
            print(f"\n=== BLOCK: {block_title} ===")

            self._ensure_preferences_open(page)
            self._select_by_option(page, self._find_dropdown(page, "block"), block_opt)  # type: ignore[arg-type]

            gp_opts_found = self._wait_for_dependent_options(
                page, "gram_panchayat", timeout_sec=6.0
            )
            if gp_opts_found:
                gp_options = self._filter_options(
                    gp_opts_found,
                    self.cfg.gram_panchayats,
                )
            else:
                # Some portal screens show Gram Panchayat only after clicking Proceed
                # or omit it when filtering block-wide.
                gp_options = [SelectOption(value="", label="ALL")]

            print(f"[INFO] Gram Panchayats in {block_title}: {len(gp_options)}")

            for gp_opt in gp_options:
                gp_label = gp_opt.label
                self._ensure_preferences_open(page)
                self._select_by_option(page, self._find_dropdown(page, "block"), block_opt)  # type: ignore[arg-type]

                if gp_opt.value:
                    gp_dd = self._find_dropdown(page, "gram_panchayat", required=False)
                    if gp_dd is not None:
                        self._select_by_option(page, gp_dd, gp_opt)

                scheme_opts = self._filter_options(
                    self._wait_for_dependent_options(page, "scheme", timeout_sec=6.0),
                    self.cfg.schemes,
                )
                if not scheme_opts:
                    scheme_opts = [SelectOption(value="", label="DEFAULT")]

                for scheme_opt in scheme_opts:
                    self._ensure_preferences_open(page)
                    self._select_by_option(page, self._find_dropdown(page, "block"), block_opt)  # type: ignore[arg-type]
                    if gp_opt.value:
                        gp_dd = self._find_dropdown(page, "gram_panchayat", required=False)
                        if gp_dd is not None:
                            self._select_by_option(page, gp_dd, gp_opt)
                    if scheme_opt.value:
                        sc_dd = self._find_dropdown(page, "scheme", required=False)
                        if sc_dd is not None:
                            self._select_by_option(page, sc_dd, scheme_opt)

                    cat_opts = self._filter_options(
                        self._wait_for_dependent_options(page, "category", timeout_sec=6.0),
                        self.cfg.categories,
                    )
                    if not cat_opts:
                        cat_opts = [SelectOption(value="", label="ALL")]

                    for cat_opt in cat_opts:
                        if not self.cfg.force_rescrape and self.store.is_slice_completed(
                            block_title, gp_label, scheme_opt.label, cat_opt.label
                        ):
                            print(
                                f"[SKIP] Already done: {block_title} / {gp_label} / "
                                f"{scheme_opt.label} / {cat_opt.label}"
                            )
                            continue

                        while True:
                            try:
                                self._ensure_preferences_open(page)
                                self._select_by_option(page, self._find_dropdown(page, "block"), block_opt)  # type: ignore[arg-type]
                                if gp_opt.value:
                                    gp_dd = self._find_dropdown(page, "gram_panchayat", required=False)
                                    if gp_dd is not None:
                                        self._select_by_option(page, gp_dd, gp_opt)
                                if scheme_opt.value:
                                    sc_dd = self._find_dropdown(page, "scheme", required=False)
                                    if sc_dd is not None:
                                        self._select_by_option(page, sc_dd, scheme_opt)
                                if cat_opt.value:
                                    ct_dd = self._find_dropdown(page, "category", required=False)
                                    if ct_dd is not None:
                                        self._select_by_option(page, ct_dd, cat_opt)

                                self._click_proceed(page)
                                count = self._scrape_current_table_slice(
                                    page,
                                    block_name=block_title,
                                    gp_name=gp_label,
                                    scheme_name=scheme_opt.label,
                                    category_name=cat_opt.label,
                                )
                                self.store.mark_slice_completed(
                                    block_title,
                                    gp_label,
                                    scheme_opt.label,
                                    cat_opt.label,
                                    count,
                                )
                                break
                            except SessionExpiredError:
                                self.export_reports()
                                page = self.wait_for_manual_login(page, reason="session_expired")
                                page = self.navigate_to_sanction_page(page)

                # Incrementally flush Excel after each Gram Panchayat finishes.
                if self.store.all_records():
                    self.export_reports()
