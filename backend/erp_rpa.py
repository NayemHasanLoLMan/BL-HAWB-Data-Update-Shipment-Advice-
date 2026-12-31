from pathlib import Path
import re
from playwright.sync_api import Page, sync_playwright

from backend.extractor import SHIPPING_FIELDS, build_output, load_config, load_env


class LoginRejectedError(RuntimeError):
    """Non-retryable EpicOMS login failure (prevents account lockout in watcher loops)."""


def sanitize_portal_url(url: str) -> str:
    # Strip any pasted ASP.NET cookieless session token /(S(...))/ so login always gets a fresh session.
    return re.sub(r"/\(S\([^)]+\)\)/", "/", url.strip())


def build_page_url(current_url: str, page_name: str) -> str:
    return f"{current_url.rsplit('/', 1)[0]}/{page_name}"


def extract_invoices_from_rows(rows: list[list[str]]) -> list[str]:
    if len(rows) < 2:
        return []
    header = [c.strip().lower() for c in rows[0]]
    if "invoiceno" not in header:
        return []
    idx = header.index("invoiceno")
    seen: list[str] = []
    for row in rows[1:]:
        if idx < len(row):
            val = row[idx].strip()
            if val and val not in seen:
                seen.append(val)
    return seen


def resolve_group_invoice(
    po_numbers: list[str], lookup_fn
) -> tuple[str | None, str | None, int, list[str]]:
    candidates: list[str] | None = None
    tried = 0
    for po in po_numbers:
        tried += 1
        found = lookup_fn(po)
        if not found:
            continue
        if len(found) == 1:
            return found[0], po, tried, found
        candidates = found if candidates is None else [inv for inv in candidates if inv in found] or candidates
        if len(candidates) == 1:
            return candidates[0], po, tried, candidates
    return None, None, tried, candidates or []


def find_exact_invoice_row_index(rows: list[list[str]], invoice_number: str) -> int | None:
    if len(rows) < 2:
        return None
    header = [c.strip().lower() for c in rows[0]]
    if "exportinvoiceno" not in header:
        return None
    col = header.index("exportinvoiceno")
    target = invoice_number.strip().upper()
    for data_idx, row in enumerate(rows[1:]):
        if col < len(row) and row[col].strip().upper() == target:
            return data_idx
    return None


def normalize_for_compare(field: str, value: str | None) -> str:
    val = (value or "").strip().upper()
    if field in ("feeder_vsl_voyage", "mother_vsl_voyage"):
        val = re.sub(r"\s*/\s*", " ", val)
        val = re.sub(r"\bV\s*-\s*", " ", val)
    elif field == "seal_number":
        val = re.sub(r"\s*,\s*", ",", val)
    return re.sub(r"\s+", " ", val).strip()


def compute_field_updates(
    current: dict[str, str], desired: dict[str, str | None], blank_only: bool = False
) -> dict[str, str]:
    updates: dict[str, str] = {}
    for key in SHIPPING_FIELDS:
        val = (desired.get(key) or "").strip()
        cur = (current.get(key) or "").strip()
        if not val or (blank_only and cur):
            continue
        if normalize_for_compare(key, val) != normalize_for_compare(key, cur):
            updates[key] = val
    return updates


class ERPPortalSession:
    def __init__(self, config: dict | None = None, headless: bool | None = None):
        self.config = config or load_config()
        self.erp_cfg = self.config["epicoms"]
        self.headless = bool(self.erp_cfg.get("headless", True)) if headless is None else headless
        self.timeout = int(self.erp_cfg.get("timeout_ms", 60000))
        self.capture_save_screenshot = bool(self.erp_cfg.get("capture_save_screenshot", True))
        self.sel = self.erp_cfg["selectors"]
        self._creds: tuple[str, str, str] | None = None
        self.pw = None
        self.browser = None
        self.page: Page | None = None

    def __enter__(self) -> "ERPPortalSession":
        env = load_env(
            required=(
                self.erp_cfg["portal_url_env_var"],
                self.erp_cfg["username_env_var"],
                self.erp_cfg["password_env_var"],
            )
        )
        self._creds = (
            sanitize_portal_url(env[self.erp_cfg["portal_url_env_var"]]),
            env[self.erp_cfg["username_env_var"]],
            env[self.erp_cfg["password_env_var"]],
        )
        self.pw = sync_playwright().start()
        slow_mo = 0 if self.headless else int(self.erp_cfg.get("slow_mo_ms", 150))
        # shortcut: ignores corporate self-signed TLS cert; trust corporate CA in OS store to remove
        channel = (self.erp_cfg.get("browser_channel") or "").strip()
        try:
            self.browser = self.pw.chromium.launch(
                **({"channel": channel} if channel else {}),
                headless=self.headless,
                slow_mo=slow_mo,
            )
        except Exception:
            if not channel:
                raise
            # Fallback to Playwright's bundled Chromium (e.g., on Linux servers without system Chrome).
            self.browser = self.pw.chromium.launch(headless=self.headless, slow_mo=slow_mo)
        context = self.browser.new_context(
            viewport={"width": 1366, "height": 850},
            ignore_https_errors=bool(self.erp_cfg.get("ignore_https_errors", True)),
        )
        self.page = context.new_page()
        try:
            self._login(*self._creds)
        except Exception:
            self.close()
            raise
        return self

    def __exit__(self, *_exc) -> None:
        self.close()

    def close(self) -> None:
        if self.browser and self.browser.is_connected():
            self.browser.close()
        if self.pw:
            self.pw.stop()
        self.browser = None
        self.pw = None
        self.page = None

    def _login(self, url: str, username: str, password: str) -> None:
        s = self.sel["login"]
        assert self.page is not None
        self.page.goto(url, wait_until="networkidle", timeout=self.timeout)
        self.page.fill(s["username_input"], username)
        self.page.fill(s["password_input"], password)
        if s.get("site_select") and s.get("site_value"):
            self.page.select_option(s["site_select"], value=s["site_value"])
        with self.page.expect_navigation(wait_until="networkidle", timeout=self.timeout):
            self.page.click(s["login_button"])
        if self.page.locator(s["username_input"]).is_visible():
            err = self.page.locator(s["error_indicator"]).all_inner_texts()
            detail = " | ".join(t.strip() for t in err if t.strip()) or "still on login page"
            raise LoginRejectedError(f"ERP login failed: {detail}")
        print(f"Login successful: {self.page.title()} ({self.page.url})", flush=True)

    def _ensure_page(self, page_name: str) -> None:
        assert self.page is not None
        if self.page.locator(self.sel["login"]["username_input"]).is_visible():
            assert self._creds is not None
            self._login(*self._creds)
        if page_name not in self.page.url:
            self.page.goto(build_page_url(self.page.url, page_name), wait_until="networkidle", timeout=self.timeout)
            # Re-authenticate once if an expired ASP.NET cookieless session redirected to login.
            if self.page.locator(self.sel["login"]["username_input"]).is_visible():
                assert self._creds is not None
                self._login(*self._creds)
                self.page.goto(build_page_url(self.page.url, page_name), wait_until="networkidle", timeout=self.timeout)

    def _postback_click(self, selector: str, page_name: str) -> None:
        assert self.page is not None
        with self.page.expect_response(
            lambda r: page_name in r.url and r.request.method == "POST",
            timeout=self.timeout,
        ):
            self.page.click(selector)
        self.page.wait_for_load_state("networkidle")

    def search_invoices_by_po(self, po: str) -> list[str]:
        assert self.page is not None
        page_name = self.erp_cfg["pages"]["po_search"]
        s = self.sel["po_search"]
        self._ensure_page(page_name)
        if not self.page.locator(s["value_input"]).is_visible():
            self.page.click(s["open_search_button"])
            self.page.wait_for_selector(s["value_input"], state="visible", timeout=15000)
        self.page.select_option(s["search_by_select"], value=s["search_by_value"])
        self.page.fill(s["value_input"], po)
        self._postback_click(s["view_button"], page_name)

        gv = self.page.locator(s["results_grid"])
        if gv.count() == 0 or not gv.is_visible():
            return []
        rows = gv.evaluate("t => Array.from(t.rows).map(r => Array.from(r.cells).map(c => c.innerText.trim()))")
        return extract_invoices_from_rows(rows)

    def resolve_missing_invoices(self, data: dict) -> dict:
        unresolved = data.get("unresolved", [])
        if not any(u.get("po_numbers") for u in unresolved):
            return data

        cache: dict[str, list[str]] = {}

        def cached_lookup(po: str) -> list[str]:
            if po not in cache:
                cache[po] = self.search_invoices_by_po(po)
            return cache[po]

        ready = [{"invoice_number": inv, **rec} for inv, rec in data.get("invoices", {}).items()]
        still_unresolved: list[dict] = []
        last_file = None

        for item in unresolved:
            pos = item.get("po_numbers", [])
            if not pos:
                still_unresolved.append(item)
                continue
            if item["source_file"] != last_file:
                last_file = item["source_file"]
                print(f"\n{last_file}", flush=True)

            inv, matched_po, tried, candidates = resolve_group_invoice(pos, cached_lookup)
            tag = f"[LOT {item['lot']}] " if item.get("lot") else ""
            if inv:
                ready.append({
                    "invoice_number": inv,
                    "invoice_source": "erp",
                    "source_file": item["source_file"],
                    "lot": item.get("lot"),
                    "po_numbers": pos,
                    "section_ii": item["section_ii"],
                    **({"warnings": item["warnings"]} if item.get("warnings") else {}),
                })
                print(f"  {tag}PO {matched_po} ({tried}/{len(pos)} PO searched) -> {inv}", flush=True)
            elif candidates:
                still_unresolved.append({**item, "reason": "ambiguous_in_erp", "invoice_candidates": candidates})
                print(f"  {tag}({tried}/{len(pos)} PO searched) -> AMBIGUOUS: {', '.join(candidates)}", flush=True)
            else:
                still_unresolved.append({**item, "reason": "not_found_in_erp"})
                print(f"  {tag}({tried}/{len(pos)} PO searched) -> NOT FOUND in ERP", flush=True)

        summary = data.get("summary", {})
        return build_output(
            ready,
            still_unresolved,
            total_files=summary.get("total_files", 0),
            duplicate_files=summary.get("duplicate_files_skipped", []),
        )

    def _open_invoice_section_ii(self, invoice_number: str) -> bool:
        assert self.page is not None
        page_name = self.erp_cfg["pages"]["invoice_register"]
        s = self.sel["invoice_register"]
        self._ensure_page(page_name)
        if not self.page.locator(s["value_input"]).is_visible():
            self._postback_click(s["edit_button"], page_name)

        self.page.select_option(s["search_by_select"], value=s["search_by_value"])
        self.page.fill(s["value_input"], invoice_number)
        self._postback_click(s["view_button"], page_name)

        gv = self.page.locator(s["results_grid"])
        if gv.count() == 0 or not gv.is_visible():
            return False
        rows = gv.evaluate("t => Array.from(t.rows).map(r => Array.from(r.cells).map(c => c.innerText.trim()))")
        row_idx = find_exact_invoice_row_index(rows, invoice_number)
        if row_idx is None:
            return False

        with self.page.expect_response(
            lambda r: page_name in r.url and r.request.method == "POST",
            timeout=self.timeout,
        ):
            gv.locator("a", has_text="Select").nth(row_idx).click()
        self.page.wait_for_load_state("networkidle")

        self.page.click(s["section_ii_tab"])
        self.page.wait_for_selector(s["section_ii_fields"]["etd"], state="visible", timeout=15000)
        return True

    def _capture_screenshot(self, invoice_number: str, field_sels: dict[str, str], screenshot_dir: Path) -> str:
        assert self.page is not None
        screenshot_dir.mkdir(parents=True, exist_ok=True)
        safe = "".join(c if c.isalnum() or c in "-_." else "_" for c in invoice_number)
        shot = screenshot_dir / f"{safe}.png"
        self.page.locator(field_sels["etd"]).scroll_into_view_if_needed()
        self.page.wait_for_timeout(150)
        self.page.screenshot(path=str(shot), full_page=True)
        return str(shot)

    def _read_visible_save_error(self) -> str:
        assert self.page is not None
        err_sel = self.sel["invoice_register"].get("save_error_indicator")
        if not err_sel:
            return ""
        msgs = [
            t.strip()
            for loc in self.page.locator(err_sel).all()
            if loc.is_visible() and (t := loc.inner_text().strip())
        ]
        return " | ".join(dict.fromkeys(msgs))

    def fill_invoice_section_ii(
        self,
        invoice_number: str,
        section_ii: dict,
        screenshot_dir: Path | None = None,
        blank_only: bool = False,
    ) -> dict:
        assert self.page is not None
        page_name = self.erp_cfg["pages"]["invoice_register"]
        s = self.sel["invoice_register"]
        field_sels = s["section_ii_fields"]

        if not self._open_invoice_section_ii(invoice_number):
            return {"invoice_number": invoice_number, "status": "not_found", "updated": {}}

        current = self.page.evaluate(
            "sels => Object.fromEntries(Object.entries(sels).map(([k, sel]) => [k, (document.querySelector(sel)?.value || '').trim()]))",
            field_sels,
        )
        updates = compute_field_updates(current, section_ii, blank_only=blank_only)

        if not updates:
            if self.page.locator(s["cancel_button"]).is_visible():
                self._postback_click(s["cancel_button"], page_name)
            return {
                "invoice_number": invoice_number,
                "status": "already_matches",
                "updated": {},
                "current_before": current,
            }

        for key, val in updates.items():
            self.page.fill(field_sels[key], val)

        # Dismiss ASP.NET AjaxControlToolkit calendar popup before screenshot and save.
        self.page.evaluate("() => document.activeElement && document.activeElement.blur()")
        self.page.keyboard.press("Escape")
        self.page.locator(s["section_ii_tab"]).click()
        try:
            self.page.wait_for_function(
                "() => !Array.from(document.querySelectorAll('[id*=\"Calendar\"], .ajax__calendar_container')).some(el => el.offsetParent !== null)",
                timeout=3000,
            )
        except Exception:
            pass

        screenshot_path: str | None = None
        if screenshot_dir is not None and self.capture_save_screenshot:
            self.page.wait_for_timeout(200)
            screenshot_path = self._capture_screenshot(invoice_number, field_sels, screenshot_dir)

        dialogs: list[str] = []

        def on_dialog(d):
            dialogs.append(d.message)
            d.accept()

        self.page.on("dialog", on_dialog)
        try:
            self._postback_click(s["save_button"], page_name)
        finally:
            self.page.remove_listener("dialog", on_dialog)

        save_err = self._read_visible_save_error()
        if save_err:
            return {
                "invoice_number": invoice_number,
                "status": "error",
                "updated": updates,
                "current_before": current,
                "error": f"ERP save rejected: {save_err}",
                **({"screenshot": screenshot_path} if screenshot_path else {}),
                **({"dialogs": dialogs} if dialogs else {}),
            }

        return {
            "invoice_number": invoice_number,
            "status": "saved",
            "updated": updates,
            "current_before": current,
            **({"screenshot": screenshot_path} if screenshot_path else {}),
            **({"dialogs": dialogs} if dialogs else {}),
        }
