import csv
from datetime import datetime, timezone
import io
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import signal
import time
from typing import Any

from backend.emailer import SMTPEmailNotifier
from backend.erp_rpa import ERPPortalSession, LoginRejectedError, build_page_url
from backend.extractor import build_output, extract_with_gpt, load_config, load_env, resolve_project_path
from backend.readers import SUPPORTED_EXTS, read_document
from backend.sharepoint import (
    SharePointAuthError,
    SharePointClient,
    SharePointLockedError,
    SharePointNotFoundError,
    SharePointPermissionError,
    create_sharepoint_client,
    join_rel_path,
    normalize_rel_path,
)

REPORT_FIELDS = [
    "timestamp_utc",
    "source_file",
    "outcome",
    "mode",
    "invoices_total",
    "invoices_ok",
    "invoices_not_found",
    "invoices_error",
    "unresolved_lots",
    "destination_path",
    "report_json_path",
    "reason",
]
MONTHLY_FIELDS = ["Month", "Total runs", "Successful", "Failed", "Invoices processed", "Hours saved"]


def _utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _update_csv_bytes(existing: bytes | None, fieldnames: list[str], new_row: dict[str, Any]) -> bytes:
    rows: list[dict[str, Any]] = []
    if existing:
        reader = csv.DictReader(io.StringIO(existing.decode("utf-8-sig", errors="replace")))
        rows = list(reader)
    rows.append({k: new_row.get(k, "") for k in fieldnames})
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(rows)
    return buf.getvalue().encode("utf-8-sig")


def _update_monthly_csv_bytes(
    existing: bytes | None,
    month_key: str,
    succeeded: bool,
    invoices_ok: int,
    minutes_per_invoice: float,
) -> bytes:
    by_month: dict[str, dict[str, Any]] = {}
    if existing:
        for row in csv.DictReader(io.StringIO(existing.decode("utf-8-sig", errors="replace"))):
            m = (row.get("Month") or "").strip()
            if m:
                by_month[m] = row

    cur = by_month.get(month_key) or {
        "Month": month_key,
        "Total runs": "0",
        "Successful": "0",
        "Failed": "0",
        "Invoices processed": "0",
        "Hours saved": "0.00",
    }
    total_runs = int(cur.get("Total runs") or 0) + 1
    ok_runs = int(cur.get("Successful") or 0) + (1 if succeeded else 0)
    fail_runs = int(cur.get("Failed") or 0) + (0 if succeeded else 1)
    inv_total = int(cur.get("Invoices processed") or 0) + max(0, invoices_ok)
    hours = round(inv_total * minutes_per_invoice / 60.0, 2)
    by_month[month_key] = {
        "Month": month_key,
        "Total runs": total_runs,
        "Successful": ok_runs,
        "Failed": fail_runs,
        "Invoices processed": inv_total,
        "Hours saved": f"{hours:.2f}",
    }

    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=MONTHLY_FIELDS)
    writer.writeheader()
    for m in sorted(by_month):
        writer.writerow(by_month[m])
    return buf.getvalue().encode("utf-8-sig")


class SharePointWatcher:
    """Production SharePoint background watcher for BL/HAWB Shipment Advice -> EpicOMS Section II RPA."""

    def __init__(
        self,
        config: dict[str, Any] | None = None,
        sharepoint: SharePointClient | None = None,
        *,
        blank_only: bool | None = None,
        headless: bool = True,
        scan_existing: bool | None = None,
        erp_session_factory=None,
    ) -> None:
        self.config = config or load_config()
        sp_folders = self.config.get("sharepoint", {}).get("folders", {})
        w_cfg = self.config.get("watcher", {})
        az_cfg = self.config.get("azure", {})
        erp_cfg = self.config.get("epicoms", {})

        # Top-level SharePoint folders: ONLY Input, Success, Fail + Project Configuration/
        self.input_folder = normalize_rel_path(sp_folders.get("input", "Input"))
        self.success_folder = normalize_rel_path(sp_folders.get("success", "Success"))
        self.fail_folder = normalize_rel_path(sp_folders.get("fail", "Fail"))
        self.config_root = normalize_rel_path(sp_folders.get("config_root", "Project Configuration"))
        self.archive_folder = normalize_rel_path(sp_folders.get("archive", f"{self.config_root}/Archive"))
        self.logs_folder = normalize_rel_path(sp_folders.get("logs", f"{self.config_root}/Logs"))
        self.screenshots_folder = normalize_rel_path(
            sp_folders.get("screenshots", f"{self.config_root}/Logs/rpa_screenshots")
        )
        self.output_folder = normalize_rel_path(sp_folders.get("output", f"{self.config_root}/Output"))
        self.monthly_folder = normalize_rel_path(
            sp_folders.get("monthly_report", f"{self.config_root}/MonthlyReport")
        )

        self.poll_interval = max(1.0, float(w_cfg.get("poll_interval_seconds", 10)))
        self.stability_wait = max(0.0, float(w_cfg.get("stability_wait_seconds", 2.0)))
        self.scan_existing = bool(w_cfg.get("scan_existing_on_start", True)) if scan_existing is None else scan_existing
        self.move_files = bool(w_cfg.get("move_files", True))
        self.blank_only = bool(w_cfg.get("blank_only", False)) if blank_only is None else blank_only
        self.rpa_retry_attempts = max(1, int(w_cfg.get("rpa_retry_attempts", 2)))
        self.idle_close_seconds = max(10.0, float(w_cfg.get("session_idle_close_seconds", 120)))
        self.minutes_per_invoice = float(w_cfg.get("estimated_minutes_saved_per_invoice", 5.0))
        self.capture_save_screenshot = bool(erp_cfg.get("capture_save_screenshot", True))
        self.headless = headless

        self.az_timeout = int(az_cfg.get("timeout_seconds", 120))
        self.az_max_chars = int(az_cfg.get("max_chars_per_chunk", 45000))
        self.az_max_retries = int(az_cfg.get("max_retries", 3))
        self.az_extra_rules = az_cfg.get("extra_prompt_rules") or []

        self.local_logs_dir = resolve_project_path(self.config.get("paths", {}).get("logs_dir", "Logs"))
        self.work_dir = self.local_logs_dir / ".sp_work"
        self.reports_fallback_dir = self.local_logs_dir / "reports_fallback"
        self.status_path = self.local_logs_dir / "watcher_status.json"
        self.stop_file = self.local_logs_dir / "watcher.stop"
        self.local_logs_dir.mkdir(parents=True, exist_ok=True)
        self.work_dir.mkdir(parents=True, exist_ok=True)

        self.sp = sharepoint or create_sharepoint_client(self.config)
        self.emailer = SMTPEmailNotifier(config=self.config)
        self._erp_factory = erp_session_factory or (lambda: ERPPortalSession(config=self.config, headless=self.headless))
        self._erp_session: ERPPortalSession | None = None
        self._erp_last_used: float = 0.0

        self._stop_requested = False
        self._seen_on_start: set[tuple[str, str, int]] = set()
        self._pending: dict[str, tuple[tuple[str, str, int], float]] = {}
        # Tracks files already processed whose move hit HTTP 423 (locked in Excel/SharePoint) so we only retry the move.
        self._deferred_moves: dict[str, tuple[tuple[str, str, int], str, str]] = {}
        self.stats = {"processed": 0, "succeeded": 0, "failed": 0, "invoices_ok": 0}
        self._logger = self._setup_logger()

    def _setup_logger(self) -> logging.Logger:
        logger = logging.getLogger(f"bl_hawb.watcher.{id(self)}")
        logger.setLevel(logging.INFO)
        logger.propagate = False
        fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
        fh = RotatingFileHandler(self.local_logs_dir / "watcher.log", maxBytes=5 * 1024 * 1024, backupCount=5, encoding="utf-8")
        fh.setFormatter(fmt)
        sh = logging.StreamHandler()
        sh.setFormatter(fmt)
        logger.addHandler(fh)
        logger.addHandler(sh)
        return logger

    def close(self) -> None:
        self._close_erp_session()
        for handler in list(self._logger.handlers):
            handler.close()
            self._logger.removeHandler(handler)

    @staticmethod
    def _fingerprint(item: dict[str, Any]) -> tuple[str, str, int]:
        return (item.get("id", ""), item.get("eTag", ""), int(item.get("size", 0)))

    def ensure_sharepoint_layout(self) -> list[str]:
        folders = [
            self.input_folder,
            self.success_folder,
            self.fail_folder,
            self.config_root,
            self.archive_folder,
            self.logs_folder,
            self.screenshots_folder,
            self.output_folder,
            self.monthly_folder,
        ]
        for folder in folders:
            self.sp.ensure_folder(folder)
        return folders

    def _write_status(self, state: str, last_file: str = "", last_error: str = "") -> None:
        payload = {
            "state": state,
            "pid": os.getpid(),
            "watch_folder": self.sp.display_path(self.input_folder),
            "mode": "LIVE_BLANK_ONLY" if self.blank_only else "LIVE",
            "updated_at": _utc_now(),
            "stats": dict(self.stats),
            "deferred_moves": len(self._deferred_moves),
            "last_file": last_file,
            "last_error": last_error,
        }
        self.status_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    def _get_erp_session(self) -> ERPPortalSession:
        if self._erp_session is None:
            self._logger.info("Opening EpicOMS RPA browser session (headless=%s)...", self.headless)
            sess = self._erp_factory()
            sess.__enter__()
            self._erp_session = sess
        self._erp_last_used = time.monotonic()
        return self._erp_session

    def _close_erp_session(self) -> None:
        if self._erp_session is not None:
            try:
                self._erp_session.__exit__(None, None, None)
            except Exception as exc:
                self._logger.warning("Error closing ERP session: %s", exc)
            finally:
                self._erp_session = None

    def _maybe_close_idle_erp(self) -> None:
        if self._erp_session is not None and (time.monotonic() - self._erp_last_used) >= self.idle_close_seconds:
            self._logger.info("Closing idle EpicOMS browser session after %.0fs.", self.idle_close_seconds)
            self._close_erp_session()

    def _flush_deferred_moves(self) -> None:
        for rel_path, (_, dest_folder, filename) in list(self._deferred_moves.items()):
            try:
                target_rel = self.sp.unique_remote_path(dest_folder, filename)
                moved = self.sp.move_item(rel_path, dest_folder, new_name=Path(target_rel).name)
                self._deferred_moves.pop(rel_path, None)
                self._logger.info("Completed deferred move: %s -> %s", rel_path, moved["path"])
            except SharePointNotFoundError:
                self._deferred_moves.pop(rel_path, None)
            except SharePointLockedError:
                self._logger.warning("Deferred move still locked (HTTP 423): %s (will retry next poll)", rel_path)

    def _collect_ready_files(self, now: float | None = None) -> list[dict[str, Any]]:
        now = time.monotonic() if now is None else now
        items = self.sp.list_files(self.input_folder, exts=SUPPORTED_EXTS, recursive=True)
        active_paths = {it["path"] for it in items}
        for stale in list(self._pending):
            if stale not in active_paths:
                self._pending.pop(stale, None)

        ready: list[dict[str, Any]] = []
        for it in items:
            fp = self._fingerprint(it)
            if fp in self._seen_on_start:
                continue
            deferred = self._deferred_moves.get(it["path"])
            if deferred and deferred[0] == fp:
                continue
            prev = self._pending.get(it["path"])
            if prev is None or prev[0] != fp:
                self._pending[it["path"]] = (fp, now)
                if self.stability_wait <= 0:
                    self._pending.pop(it["path"], None)
                    ready.append(it)
            elif (now - prev[1]) >= self.stability_wait:
                self._pending.pop(it["path"], None)
                ready.append(it)
        return ready

    def _extract_single_file(self, local_path: Path, rel_name: str, env: dict[str, str]) -> dict[str, Any]:
        doc = read_document(local_path)
        if doc.is_empty:
            reason = ", ".join(doc.warnings) if doc.warnings else "no_extractable_content"
            return build_output([], [{"source_file": rel_name, "reason": reason}], total_files=1)

        groups = extract_with_gpt(
            doc,
            rel_name,
            env,
            timeout=self.az_timeout,
            max_chars_per_chunk=self.az_max_chars,
            max_retries=self.az_max_retries,
            extra_prompt_rules=self.az_extra_rules,
        )
        ready_items: list[dict[str, Any]] = []
        unresolved_items: list[dict[str, Any]] = []
        for grp in groups:
            base = {
                "source_file": rel_name,
                "lot": grp["lot"],
                "po_numbers": grp["po_numbers"],
                "section_ii": grp["section_ii"],
                **({"warnings": grp["warnings"]} if grp.get("warnings") else {}),
            }
            if grp["invoice_number"]:
                ready_items.append({**base, "invoice_number": grp["invoice_number"], "invoice_source": "file"})
            else:
                unresolved_items.append({**base, "reason": "pending_erp_lookup"})
        return build_output(ready_items, unresolved_items, total_files=1)

    def _fill_invoice_with_retry(
        self, inv: str, section_ii: dict[str, Any], shot_dir: Path | None
    ) -> dict[str, Any]:
        last_err = ""
        for attempt in range(1, self.rpa_retry_attempts + 1):
            session = self._get_erp_session()
            try:
                res = session.fill_invoice_section_ii(
                    inv,
                    section_ii,
                    screenshot_dir=shot_dir,
                    blank_only=self.blank_only,
                )
                self._erp_last_used = time.monotonic()
                return res
            except LoginRejectedError:
                raise
            except Exception as exc:
                last_err = str(exc)
                self._logger.warning("ERP fill error on %s (attempt %d/%d): %s", inv, attempt, self.rpa_retry_attempts, exc)
                self._close_erp_session()
                if attempt < self.rpa_retry_attempts:
                    time.sleep(2.0)
        return {"invoice_number": inv, "status": "error", "updated": {}, "error": last_err}

    def _upload_csv_safe(self, remote_path: str, data: bytes, local_fallback_name: str) -> None:
        try:
            self.sp.upload_bytes(remote_path, data, content_type="text/csv")
        except SharePointLockedError as exc:
            self.reports_fallback_dir.mkdir(parents=True, exist_ok=True)
            fallback = self.reports_fallback_dir / local_fallback_name
            fallback.write_bytes(data)
            self._logger.warning("SharePoint CSV locked (%s); saved fallback copy to %s", exc, fallback)

    def _append_remote_reports(
        self,
        item_name: str,
        outcome: str,
        invoices_total: int,
        invoices_ok: int,
        invoices_not_found: int,
        invoices_error: int,
        unresolved_count: int,
        dest_path: str,
        report_json_path: str,
        reason: str,
    ) -> None:
        report_csv_path = join_rel_path(self.output_folder, "pipeline_report.csv")
        try:
            existing_csv = self.sp.download_bytes(report_csv_path)
        except SharePointNotFoundError:
            existing_csv = None
        updated_csv = _update_csv_bytes(
            existing_csv,
            REPORT_FIELDS,
            {
                "timestamp_utc": _utc_now(),
                "source_file": item_name,
                "outcome": outcome,
                "mode": "LIVE_BLANK_ONLY" if self.blank_only else "LIVE",
                "invoices_total": invoices_total,
                "invoices_ok": invoices_ok,
                "invoices_not_found": invoices_not_found,
                "invoices_error": invoices_error,
                "unresolved_lots": unresolved_count,
                "destination_path": dest_path,
                "report_json_path": report_json_path,
                "reason": reason,
            },
        )
        self._upload_csv_safe(report_csv_path, updated_csv, "pipeline_report.csv")

        monthly_csv_path = join_rel_path(self.monthly_folder, "monthly_summary.csv")
        try:
            existing_monthly = self.sp.download_bytes(monthly_csv_path)
        except SharePointNotFoundError:
            existing_monthly = None
        month_key = datetime.now(timezone.utc).strftime("%Y-%m")
        updated_monthly = _update_monthly_csv_bytes(
            existing_monthly,
            month_key,
            succeeded=(outcome == "success"),
            invoices_ok=invoices_ok,
            minutes_per_invoice=self.minutes_per_invoice,
        )
        self._upload_csv_safe(monthly_csv_path, updated_monthly, "monthly_summary.csv")

    def process_item(self, item: dict[str, Any], az_env: dict[str, str]) -> dict[str, Any]:
        rel_path = item["path"]
        filename = item["name"]
        fp = self._fingerprint(item)
        stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
        local_file = self.work_dir / f"{stamp}_{filename}"
        local_shot_dir = (self.work_dir / f"shots_{stamp}") if self.capture_save_screenshot else None

        self._logger.info("Processing SharePoint file: %s", rel_path)
        self.sp.download_to_file(rel_path, local_file)

        # Keep an untouched copy under Project Configuration/Archive/
        archive_target = self.sp.unique_remote_path(self.archive_folder, filename)
        self.sp.upload_file(local_file, archive_target)

        data: dict[str, Any] = {}
        outcome = "fail"
        reason = ""
        invoices_ok = invoices_not_found = invoices_error = 0

        try:
            data = self._extract_single_file(local_file, filename, az_env)
            need_erp = bool(data.get("invoices")) or any(u.get("po_numbers") for u in data.get("unresolved", []))
            if need_erp:
                session = self._get_erp_session()
                if any(u.get("po_numbers") for u in data.get("unresolved", [])):
                    data = session.resolve_missing_invoices(data)

                invoices_map = data.get("invoices", {})
                if invoices_map:
                    if getattr(session, "page", None) is not None:
                        reg_url = build_page_url(session.page.url, self.config["epicoms"]["pages"]["invoice_register"])
                        session.page.goto(reg_url, wait_until="networkidle", timeout=session.timeout)

                    for inv, rec in invoices_map.items():
                        res = self._fill_invoice_with_retry(inv, rec["section_ii"], local_shot_dir)
                        rec["rpa_status"] = res["status"]
                        if res.get("current_before") is not None:
                            rec["erp_before"] = res["current_before"]
                            rec["rpa_updates"] = res["updated"]
                        if res.get("error"):
                            rec["rpa_error"] = res["error"]

                        if res["status"] in ("saved", "already_matches"):
                            invoices_ok += 1
                        elif res["status"] == "not_found":
                            invoices_not_found += 1
                        else:
                            invoices_error += 1

                        if res.get("screenshot") and Path(res["screenshot"]).is_file():
                            shot_file = Path(res["screenshot"])
                            remote_shot = join_rel_path(self.screenshots_folder, f"{stamp}_{shot_file.name}")
                            self.sp.upload_file(shot_file, remote_shot, content_type="image/png")
                            rec["screenshot"] = remote_shot
                self._erp_last_used = time.monotonic()

            total_inv = len(data.get("invoices", {}))
            if invoices_ok > 0 and invoices_error == 0:
                outcome = "success"
                if invoices_not_found > 0:
                    reason = f"ok={invoices_ok}, external_or_not_found={invoices_not_found}"
            elif total_inv == 0:
                reason = "no_invoices_resolved"
            else:
                reason = f"ok={invoices_ok}, not_found={invoices_not_found}, errors={invoices_error}"
        except LoginRejectedError:
            self._close_erp_session()
            raise
        except Exception as exc:
            outcome = "fail"
            reason = str(exc)
            data = {"source_file": filename, "error": reason}
            self._logger.exception("Failed processing %s: %s", filename, exc)
            self._close_erp_session()
        finally:
            if local_file.exists():
                local_file.unlink()
            if local_shot_dir and local_shot_dir.exists():
                for p in local_shot_dir.glob("*"):
                    p.unlink(missing_ok=True)
                local_shot_dir.rmdir()

        # Upload per-file JSON report under Project Configuration/Output/
        report_name = f"{Path(filename).stem}_{stamp}.json"
        report_json_path = join_rel_path(self.output_folder, report_name)
        self.sp.upload_bytes(report_json_path, json.dumps(data, indent=2).encode("utf-8"), content_type="application/json")

        # Move source file out of Input/ into Success/ or Fail/
        dest_folder = self.success_folder if outcome == "success" else self.fail_folder
        dest_path = rel_path
        if self.move_files:
            try:
                target_rel = self.sp.unique_remote_path(dest_folder, filename)
                moved = self.sp.move_item(rel_path, dest_folder, new_name=Path(target_rel).name)
                dest_path = moved["path"]
            except SharePointNotFoundError:
                self._logger.warning("Source file %s was already moved out of Input/ by another process.", rel_path)
            except SharePointLockedError:
                self._deferred_moves[rel_path] = (fp, dest_folder, filename)
                self._logger.warning(
                    "Source file %s is locked (HTTP 423); deferred move to %s without reprocessing.",
                    rel_path,
                    dest_folder,
                )

        self._append_remote_reports(
            item_name=filename,
            outcome=outcome,
            invoices_total=len(data.get("invoices", {})) if isinstance(data.get("invoices"), dict) else 0,
            invoices_ok=invoices_ok,
            invoices_not_found=invoices_not_found,
            invoices_error=invoices_error,
            unresolved_count=len(data.get("unresolved", [])) if isinstance(data.get("unresolved"), list) else 0,
            dest_path=dest_path,
            report_json_path=report_json_path,
            reason=reason,
        )

        self.stats["processed"] += 1
        self.stats["succeeded" if outcome == "success" else "failed"] += 1
        self.stats["invoices_ok"] += invoices_ok
        self.emailer.notify_completed(
            filename=filename,
            outcome=outcome,
            dest_folder=dest_folder,
            data=data,
            reason=reason,
        )
        self._logger.info("Finished %s -> [%s] dest=%s (%s)", filename, outcome.upper(), dest_path, reason or "ok")
        self._write_status("RUNNING", last_file=filename, last_error="" if outcome == "success" else reason)
        return {"source_file": filename, "outcome": outcome, "dest_path": dest_path, "report_json_path": report_json_path}

    def run_once(self) -> list[dict[str, Any]]:
        az = self.config["azure"]
        az_env = load_env(required=(az["endpoint_env_var"], az["deployment_env_var"], az["api_key_env_var"]))
        self.ensure_sharepoint_layout()
        try:
            self._flush_deferred_moves()
            ready = self._collect_ready_files()
            if not ready and self._pending and self.stability_wait > 0:
                time.sleep(self.stability_wait + 0.1)
                ready = self._collect_ready_files()
            return [self.process_item(item, az_env) for item in ready]
        finally:
            self._close_erp_session()

    def run_forever(self) -> None:
        az = self.config["azure"]
        az_env = load_env(required=(az["endpoint_env_var"], az["deployment_env_var"], az["api_key_env_var"]))
        if self.stop_file.exists():
            self.stop_file.unlink()

        def _handle_stop(_signum, _frame):
            self._stop_requested = True

        for sig in (signal.SIGINT, signal.SIGTERM):
            try:
                signal.signal(sig, _handle_stop)
            except (ValueError, OSError):
                pass

        self.ensure_sharepoint_layout()
        if not self.scan_existing:
            for item in self.sp.list_files(self.input_folder, exts=SUPPORTED_EXTS, recursive=True):
                self._seen_on_start.add(self._fingerprint(item))

        self._logger.info(
            "SharePoint watcher started on %s (mode=%s, poll=%.1fs)",
            self.sp.display_path(self.input_folder),
            "LIVE_BLANK_ONLY" if self.blank_only else "LIVE",
            self.poll_interval,
        )
        self._write_status("RUNNING")

        try:
            while not self._stop_requested and not self.stop_file.exists():
                try:
                    self._flush_deferred_moves()
                    for item in self._collect_ready_files():
                        if self._stop_requested or self.stop_file.exists():
                            break
                        self.process_item(item, az_env)
                    self._maybe_close_idle_erp()
                    self._write_status("RUNNING")
                except (SharePointAuthError, SharePointPermissionError, LoginRejectedError) as exc:
                    self._logger.error("Authentication/permission failure — stopping watcher: %s", exc)
                    self._write_status("AUTH_ERROR", last_error=str(exc))
                    raise
                except Exception as exc:
                    self._logger.exception("Watcher poll error: %s", exc)
                    self._write_status("RUNNING", last_error=str(exc))

                deadline = time.monotonic() + self.poll_interval
                while time.monotonic() < deadline and not self._stop_requested and not self.stop_file.exists():
                    time.sleep(min(0.5, deadline - time.monotonic()))
        finally:
            self._close_erp_session()
            if self.stop_file.exists():
                self.stop_file.unlink(missing_ok=True)
            self._write_status("STOPPED")
            self._logger.info("SharePoint watcher stopped cleanly.")
