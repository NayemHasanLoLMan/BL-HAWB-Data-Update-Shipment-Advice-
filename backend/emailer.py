from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr
import html
import logging
import smtplib
from typing import Any

from backend.extractor import load_config, load_env

LOGGER = logging.getLogger("bl_hawb.emailer")


def collect_po_status_groups(data: dict[str, Any]) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """Split extracted/processed records into (updated_rows, not_updated_rows) organized by status."""
    updated: list[dict[str, str]] = []
    not_updated: list[dict[str, str]] = []

    invoices = data.get("invoices") if isinstance(data.get("invoices"), dict) else {}
    for inv, rec in invoices.items():
        status = rec.get("rpa_status", "pending")
        pos = ", ".join(rec.get("po_numbers") or []) or "-"
        lot = str(rec.get("lot") or "-")
        if status in ("saved", "already_matches"):
            updates = rec.get("rpa_updates") or {}
            before = rec.get("erp_before") or {}
            if status == "saved" and updates:
                changes = ", ".join(
                    f"{k}: {(before.get(k) or '(blank)')} -> {v}" for k, v in updates.items()
                )
                detail = f"Updated ({changes})"
            else:
                detail = "Already up to date in ERP"
            updated.append({"po": pos, "invoice": inv, "lot": lot, "status": "Updated" if status == "saved" else "Already Matched", "detail": detail})
        else:
            reason = rec.get("rpa_error") or ("Invoice not found in ERP" if status == "not_found" else status)
            not_updated.append({"po": pos, "invoice": inv, "lot": lot, "status": "Not Found" if status == "not_found" else "Error", "detail": str(reason)})

    for item in data.get("unresolved") or []:
        if not isinstance(item, dict):
            continue
        pos = ", ".join(item.get("po_numbers") or []) or "-"
        lot = str(item.get("lot") or "-")
        raw_reason = str(item.get("reason") or "not_found_in_erp")
        if raw_reason == "not_found_in_erp":
            detail = "PO not found in ERP"
        elif raw_reason == "ambiguous_in_erp":
            cands = ", ".join(item.get("invoice_candidates") or [])
            detail = f"Multiple invoices matched in ERP ({cands})"
        else:
            detail = raw_reason
        not_updated.append({"po": pos, "invoice": "-", "lot": lot, "status": "Not Found", "detail": detail})

    return updated, not_updated


def build_completion_email(
    *,
    filename: str,
    outcome: str,
    dest_folder: str,
    data: dict[str, Any],
    reason: str = "",
) -> tuple[str, str, str]:
    """Return (subject, plain_body, html_body) organized by update status."""
    updated, not_updated = collect_po_status_groups(data)
    if outcome == "success" and not not_updated:
        badge, color = "SUCCESS", "#1b7f3a"
    elif outcome == "success" and not_updated:
        badge, color = "PARTIAL UPDATE", "#b86e00"
    else:
        badge, color = "FAILED", "#c62828"

    ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    subject = f"[BL-HAWB RPA - {badge}] {filename}"

    plain_lines = [
        f"Status: {badge}",
        f"File: {filename}",
        f"Folder: {dest_folder}",
        f"Completed: {ts}",
    ]
    if reason:
        plain_lines.append(f"Note: {reason}")
    plain_lines.append("")
    plain_lines.append(f"=== UPDATED / VERIFIED IN ERP ({len(updated)}) ===")
    if updated:
        for r in updated:
            plain_lines.append(f"- PO: {r['po']} | Invoice: {r['invoice']} | {r['status']} — {r['detail']}")
    else:
        plain_lines.append("- None")

    plain_lines.append("")
    plain_lines.append(f"=== NOT FOUND / COULD NOT UPDATE ({len(not_updated)}) ===")
    if not_updated:
        for r in not_updated:
            plain_lines.append(f"- PO: {r['po']} | Invoice: {r['invoice']} | {r['status']} — {r['detail']}")
    else:
        plain_lines.append("- None")

    def _rows_html(rows: list[dict[str, str]], empty_msg: str) -> str:
        if not rows:
            return f"<tr><td colspan='4' style='padding:8px;color:#666;'>{html.escape(empty_msg)}</td></tr>"
        out = []
        for r in rows:
            out.append(
                "<tr>"
                f"<td style='padding:7px;border:1px solid #ddd;'>{html.escape(r['po'])}</td>"
                f"<td style='padding:7px;border:1px solid #ddd;'>{html.escape(r['invoice'])}</td>"
                f"<td style='padding:7px;border:1px solid #ddd;'>{html.escape(r['status'])}</td>"
                f"<td style='padding:7px;border:1px solid #ddd;'>{html.escape(r['detail'])}</td>"
                "</tr>"
            )
        return "".join(out)

    note_html = f"<p style='margin:4px 0;'><b>Note:</b> {html.escape(reason)}</p>" if reason else ""
    html_body = (
        "<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#222;'>"
        f"<div style='border-left:5px solid {color};padding:10px 14px;background:#f7f8fa;margin-bottom:14px;'>"
        f"<div style='font-size:15px;font-weight:700;color:{color};'>BL-HAWB RPA Process Completed — {badge}</div>"
        f"<p style='margin:6px 0 2px;'><b>File Executed:</b> {html.escape(filename)}</p>"
        f"<p style='margin:2px 0;'><b>Moved To:</b> {html.escape(dest_folder)} &nbsp;|&nbsp; <b>Completed:</b> {ts}</p>"
        f"{note_html}</div>"
        f"<h4 style='margin:14px 0 6px;color:#1b7f3a;'>Updated / Verified in ERP ({len(updated)})</h4>"
        "<table style='border-collapse:collapse;width:100%;font-size:12px;'>"
        "<tr style='background:#eef7f0;text-align:left;'>"
        "<th style='padding:7px;border:1px solid #ddd;'>PO Number(s)</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Invoice</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Status</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Details</th></tr>"
        f"{_rows_html(updated, 'No POs were updated.')}</table>"
        f"<h4 style='margin:16px 0 6px;color:#c62828;'>Not Found / Could Not Be Updated ({len(not_updated)})</h4>"
        "<table style='border-collapse:collapse;width:100%;font-size:12px;'>"
        "<tr style='background:#fdeeee;text-align:left;'>"
        "<th style='padding:7px;border:1px solid #ddd;'>PO Number(s)</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Invoice</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Status</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>Reason</th></tr>"
        f"{_rows_html(not_updated, 'None — all POs updated.')}</table>"
        "</body></html>"
    )
    return subject, "\n".join(plain_lines), html_body


class SMTPEmailNotifier:
    """Simple stdlib SMTP alert notifier (fires only when a file completes; never crashes pipeline)."""

    def __init__(self, config: dict[str, Any] | None = None) -> None:
        self.config = config or load_config()
        ecfg = self.config.get("email", {})
        env = load_env(required=())

        self.enabled = bool(ecfg.get("enabled", True))
        self.host = (env.get("SMTP_HOST") or str(ecfg.get("smtp_host", "smtp.office365.com"))).strip()
        self.port = int(env.get("SMTP_PORT") or ecfg.get("smtp_port", 587))
        self.use_tls = str(env.get("SMTP_USE_TLS", ecfg.get("use_tls", True))).strip().lower() not in ("0", "false", "no")
        self.from_name = (env.get("SMTP_FROM_NAME") or str(ecfg.get("from_name", ""))).strip()
        self.from_addr = (env.get("SMTP_FROM") or str(ecfg.get("from_address", "epic.bot@epichk.com"))).strip()
        self.username = (env.get("SMTP_USERNAME") or self.from_addr).strip()
        self.password = env.get("SMTP_PASSWORD", "").strip()
        self.timeout = max(5.0, float(ecfg.get("timeout_seconds", 20)))

        raw_to = env.get("SMTP_TO") or ",".join(ecfg.get("to_addresses") or [])
        raw_cc = env.get("SMTP_CC") or ",".join(ecfg.get("cc_addresses") or [])
        self.to_addrs = [a.strip() for a in raw_to.replace(";", ",").split(",") if a.strip()]
        self.cc_addrs = [a.strip() for a in raw_cc.replace(";", ",").split(",") if a.strip()]

    def send_email(
        self,
        subject: str,
        plain_body: str,
        html_body: str,
        to_addrs: list[str] | None = None,
        cc_addrs: list[str] | None = None,
    ) -> None:
        recipients = to_addrs if to_addrs is not None else self.to_addrs
        cc_recipients = cc_addrs if cc_addrs is not None else self.cc_addrs
        if not self.host or not self.from_addr or not recipients:
            raise RuntimeError("SMTP configuration incomplete (need smtp_host, from_address, and recipient).")
        if self.use_tls and not self.password:
            raise RuntimeError("SMTP_PASSWORD is missing in .env for authenticated SMTP.")

        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = formataddr((self.from_name, self.from_addr)) if self.from_name else self.from_addr
        msg["To"] = ", ".join(recipients)
        if cc_recipients:
            msg["Cc"] = ", ".join(cc_recipients)
        msg.set_content(plain_body)
        msg.add_alternative(html_body, subtype="html")

        if self.port == 465:
            with smtplib.SMTP_SSL(self.host, self.port, timeout=self.timeout) as server:
                if self.password:
                    server.login(self.username, self.password)
                server.send_message(msg)
        else:
            with smtplib.SMTP(self.host, self.port, timeout=self.timeout) as server:
                server.ehlo()
                if self.use_tls:
                    server.starttls()
                    server.ehlo()
                if self.password:
                    server.login(self.username, self.password)
                server.send_message(msg)

    def notify_completed(
        self,
        *,
        filename: str,
        outcome: str,
        dest_folder: str,
        data: dict[str, Any],
        reason: str = "",
    ) -> bool:
        if not self.enabled or not self.to_addrs:
            return False
        subject, plain_body, html_body = build_completion_email(
            filename=filename,
            outcome=outcome,
            dest_folder=dest_folder,
            data=data,
            reason=reason,
        )
        try:
            self.send_email(subject, plain_body, html_body)
            return True
        except Exception as exc:
            LOGGER.warning("SMTP completion alert failed (non-fatal): %s", exc)
            return False
