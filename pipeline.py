import argparse
import json
from pathlib import Path
import sys

from backend.emailer import SMTPEmailNotifier, build_completion_email
from backend.erp_rpa import ERPPortalSession, build_page_url
from backend.extractor import load_config, resolve_project_path, run_extraction
from backend.sharepoint import create_sharepoint_client
from backend.watcher import SharePointWatcher


def _write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")


def _load_json(path: Path) -> dict:
    if not path.is_file():
        raise SystemExit(f"{path} not found. Run `python pipeline.py extract` first.")
    return json.loads(path.read_text(encoding="utf-8-sig"))


def cmd_extract(cfg: dict, target: str | None, workers: int | None = None) -> Path:
    src = resolve_project_path(target or cfg["paths"]["input_dir"])
    if not src.exists():
        raise SystemExit(f"Input path not found: {src}")
    out_path = resolve_project_path(cfg["paths"]["output_json"])
    if out_path.exists():
        out_path.unlink()
    data = run_extraction(src, config=cfg, max_workers=workers)
    _write_json(out_path, data)
    print(f"\nSaved {out_path}: {data['summary']}", flush=True)
    return out_path


def cmd_resolve_po(cfg: dict, session: ERPPortalSession) -> dict:
    out_path = resolve_project_path(cfg["paths"]["output_json"])
    data = _load_json(out_path)
    updated = session.resolve_missing_invoices(data)
    _write_json(out_path, updated)
    print(f"\nUpdated {out_path}: {updated['summary']}", flush=True)
    return updated


def cmd_fill(
    cfg: dict,
    session: ERPPortalSession,
    only_inv: str | None = None,
    limit: int | None = None,
    blank_only: bool = False,
) -> dict:
    out_path = resolve_project_path(cfg["paths"]["output_json"])
    data = _load_json(out_path)
    invoices_map: dict[str, dict] = data.get("invoices", {})
    items = list(invoices_map.items())
    if only_inv:
        items = [(inv, rec) for inv, rec in items if inv.upper() == only_inv.upper()]
    if limit is not None:
        items = items[:limit]
    if not items:
        raise SystemExit(f"No matching invoices in {out_path}.")

    shot_dir = resolve_project_path(cfg["paths"]["screenshots_dir"]) if session.capture_save_screenshot else None
    mode = "LIVE (BLANK-ONLY)" if blank_only else "LIVE"
    print(f"\nStarting Section II RPA [{mode}] for {len(items)} invoice(s)...", flush=True)

    assert session.page is not None
    reg_url = build_page_url(session.page.url, cfg["epicoms"]["pages"]["invoice_register"])
    session.page.goto(reg_url, wait_until="networkidle", timeout=session.timeout)

    for inv, rec in items:
        try:
            res = session.fill_invoice_section_ii(
                inv, rec["section_ii"], screenshot_dir=shot_dir, blank_only=blank_only
            )
        except Exception as exc:
            res = {"invoice_number": inv, "status": "error", "updated": {}, "error": str(exc)}
            session.page.goto(reg_url, wait_until="networkidle", timeout=session.timeout)
        rec["rpa_status"] = res["status"]
        if res.get("current_before") is not None:
            rec["erp_before"] = res["current_before"]
            rec["rpa_updates"] = res["updated"]
        if res.get("screenshot"):
            rel_shot = Path(res["screenshot"])
            try:
                rec["screenshot"] = rel_shot.relative_to(resolve_project_path(".")).as_posix()
            except ValueError:
                rec["screenshot"] = str(rel_shot)
        if res.get("error"):
            rec["rpa_error"] = res["error"]
        else:
            rec.pop("rpa_error", None)
        changed = ", ".join(f"{k}={v}" for k, v in res["updated"].items()) or "no changes"
        shot_note = f" | shot={rec['screenshot']}" if rec.get("screenshot") else ""
        print(f"  {inv} -> [{res['status']}] {changed}{shot_note}", flush=True)

    _write_json(out_path, data)
    return data


def main() -> None:
    parser = argparse.ArgumentParser(description="BL-HAWB extraction, EpicOMS Section II RPA & SharePoint watcher")
    parser.add_argument(
        "step",
        choices=["extract", "resolve-po", "fill", "login", "all", "sp-check", "watch", "test-email"],
        help="Pipeline stage to execute",
    )
    parser.add_argument("--target", help="Single file or folder for `extract`/`all` (defaults to Config input_dir)")
    parser.add_argument("--workers", type=int, help="Parallel Azure GPT workers for `extract`/`all`")
    parser.add_argument("--invoice", help="Process only one invoice number in `fill`")
    parser.add_argument("--limit", type=int, help="Max invoices to process in `fill`")
    parser.add_argument("--blank-only", action="store_true", help="Only fill blank Section II fields in ERP")
    parser.add_argument("--headed", action="store_true", help="Show Chrome window instead of running headless")
    parser.add_argument("--close", action="store_true", help="Close Chrome automatically when finished in --headed mode")
    parser.add_argument("--once", action="store_true", help="For `watch`: process current SharePoint Input/ files once and exit")
    parser.add_argument("--to", help="Override To recipient(s) for `test-email` (comma-separated)")
    parser.add_argument("--cc", help="Override Cc recipient(s) for `test-email` (comma-separated)")
    args = parser.parse_args()

    cfg = load_config()
    headless = False if args.headed else bool(cfg["epicoms"].get("headless", True))

    if args.step == "test-email":
        emailer = SMTPEmailNotifier(cfg)
        recipients = [a.strip() for a in args.to.replace(";", ",").split(",") if a.strip()] if args.to else emailer.to_addrs
        cc_list = [a.strip() for a in args.cc.replace(";", ",").split(",") if a.strip()] if args.cc else emailer.cc_addrs
        sample_data = {
            "invoices": {
                "G2350UQ26TOR4308": {
                    "lot": "308",
                    "po_numbers": ["D1727-492813-002-01", "D1727-491739-002-01"],
                    "rpa_status": "saved",
                    "erp_before": {"etd": "", "seal_number": "ML-BD0342260"},
                    "rpa_updates": {"etd": "31-Dec-2026", "seal_number": "ML-BD0342267"},
                },
                "G2421UQ26TOR4307": {
                    "lot": "307",
                    "po_numbers": ["D1727-490945-001-01"],
                    "rpa_status": "already_matches",
                    "erp_before": {},
                    "rpa_updates": {},
                },
                "PKL262700152": {
                    "lot": "152",
                    "po_numbers": ["D1727-489934-015-01"],
                    "rpa_status": "not_found",
                },
            },
            "unresolved": [
                {"lot": "99", "po_numbers": ["450209999900100"], "reason": "not_found_in_erp"},
            ],
        }
        subj, plain, html_body = build_completion_email(
            filename="TEST_LA-4845_ETD_31-12-2026_TORONTO.xlsx",
            outcome="success",
            dest_folder="Success",
            data=sample_data,
            reason="Test completion alert (sample data)",
        )
        emailer.send_email(subj, plain, html_body, to_addrs=recipients, cc_addrs=cc_list)
        cc_note = f" (cc: {', '.join(cc_list)})" if cc_list else ""
        print(f"Test email sent from {emailer.from_addr} to {', '.join(recipients)}{cc_note} via {emailer.host}:{emailer.port}", flush=True)
        return

    if args.step == "sp-check":
        sp = create_sharepoint_client(cfg)
        health = sp.health_check()
        watcher = SharePointWatcher(config=cfg, sharepoint=sp)
        try:
            folders = watcher.ensure_sharepoint_layout()
        finally:
            watcher.close()
        print(json.dumps({"health": health, "ensured_folders": folders}, indent=2), flush=True)
        return

    if args.step == "watch":
        watcher = SharePointWatcher(
            config=cfg,
            blank_only=True if args.blank_only else None,
            headless=True if not args.headed and (headless or not sys.stdin.isatty()) else False,
        )
        try:
            if args.once:
                results = watcher.run_once()
                print(json.dumps(results, indent=2), flush=True)
            else:
                watcher.run_forever()
        finally:
            watcher.close()
        return

    if args.step in ("extract", "all"):
        cmd_extract(cfg, args.target, workers=args.workers)
    if args.step == "extract":
        return

    with ERPPortalSession(config=cfg, headless=headless) as session:
        if args.step in ("resolve-po", "all"):
            cmd_resolve_po(cfg, session)
        if args.step in ("fill", "all"):
            cmd_fill(
                cfg,
                session,
                only_inv=args.invoice,
                limit=args.limit,
                blank_only=args.blank_only,
            )
        if not headless and not args.close:
            print("\nBrowser left open. Close Chrome when done.", flush=True)
            assert session.page is not None
            session.page.wait_for_event("close", timeout=0)


if __name__ == "__main__":
    main()
