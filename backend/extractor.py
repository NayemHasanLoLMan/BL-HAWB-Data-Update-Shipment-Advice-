from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

from backend.readers import (
    DocumentContent,
    SUPPORTED_EXTS,
    fmt_cell,
    read_document,
    read_file_text,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG_PATH = PROJECT_ROOT / "Config" / "config.json"
RETRYABLE_HTTP_CODES = {429, 500, 502, 503, 504}
SHIPPING_FIELDS = (
    "etd",
    "feeder_vsl_voyage",
    "mother_vsl_voyage",
    "seal_number",
    "obl_number",
    "hbl_fcr_number",
    "eta",
)
SYSTEM_PROMPT = """Extract invoice numbers, PO numbers, LOT numbers, and shipment details from ANY ocean or air shipping/logistics document (Loading Advice, Shipment Advice, Bill of Lading, B/L, Sea Waybill, Air Waybill / MAWB / HAWB, Notice of Shipment, FCR, email, or spreadsheet), grouped by invoice / LOT.
Return strict JSON only:
{"groups": [{
  "lot": "..." or null,
  "invoice_number": "..." or null,
  "po_numbers": ["..."],
  "etd": "dd-MMM-yyyy" or null,
  "feeder_vsl_voyage": "..." or null,
  "mother_vsl_voyage": "..." or null,
  "seal_number": "..." or null,
  "obl_number": "..." or null,
  "hbl_fcr_number": "..." or null,
  "eta": "dd-MMM-yyyy" or null
}]}

Rules:
- Adapt to any layout, table orientation, multi-sheet workbook, email body, or scanned image.
- Invoice numbers appear under labels/columns like INVOICE NO, INV. NO., INV, Commercial Invoice #, Com. Inv.
- PO numbers appear under labels/columns like PO, P.O.#, PO Number, PO No, PO/DO #, Order No.
- LOT numbers appear under columns/labels like LOT, Lot, LOT NO, DOCS QNT'Y (document carton count repeated per row of an invoice/shipment).
- When multiple PO numbers share the same LOT number (even across non-adjacent rows, containers, or sheets), group them into a single group under that LOT (they belong to the same invoice).
- When an invoice number applies to a block of rows (blank invoice cells below an invoice until the next invoice/subtotal), group all POs in that block under that invoice and carry its BL/seal values across the block.
- When a document has multiple invoices and no LOT column, emit one group per invoice (never drop or merge distinct invoices).
- Only include groups that have at least an invoice_number or one PO number (ignore summary sheets/totals without POs or invoices).
- Format etd and eta as dd-MMM-yyyy (e.g., 04-Dec-2026):
  - etd: departure date from origin load port/airport (ETD CGP / First ETD / ETD ORIGIN / ETD1 / ETD CHATTOGRAM / ETS / Flight Date / first Feeder leg ETD). Prefer the main/confirmed schedule over PROPOSED/side notes.
  - eta: arrival date at final discharge port/destination (Mother vessel ETA / ETA FINAL DEST / ETA2 / Third ETA / Second ETA / last sea/air-leg ETA). Ignore dummy placeholder dates (e.g., 10/10/30) and stale footnotes earlier than ETD; fix obvious year rollover typos where a Jan arrival after a Dec ETD is misprinted with the old year.
- feeder_vsl_voyage: origin feeder vessel name + voyage (or first flight number for air freight) combined cleanly without duplicating the voyage (e.g., "MTT PELEPAS 120S", "HAI YUN", "EK 585").
- mother_vsl_voyage: mother/ocean vessel name + voyage (or connecting flight for air freight) combined cleanly without duplicating the voyage; use null for DIRECT shipments with no mother vessel / second leg.
- seal_number: carrier container seal for that group (Seal / SEAL NO / SEAL Number-Carrier, NOT Cable Seal or Buyer Seal; null for air freight if absent). If a group spans multiple containers with different seals, join distinct seals with ", ".
- obl_number: ocean/master/carrier B/L or Master Air Waybill (OBL / OBL No / MBL / MBL NO. / MB/L # / CARRIER BL No. / BL / BL NO / MAWB / Master AWB). If a sheet has only HBL and FCR columns (no OBL/MBL column) and HBL holds a carrier ocean B/L (e.g., MEDU...), place that carrier B/L in obl_number and FCR in hbl_fcr_number.
- hbl_fcr_number: house B/L, FCR, or House Air Waybill (HBL / HBL # / HBL NO. / HB/L # / FCR / FCR NO / HAWB / House AWB).
- Preserve exact ID characters (leading zeros, hyphens). Deduplicate po_numbers within each group in order of appearance.
- Exclude dates (such as DT-01.11.2026), SB/Shipping Bill, SO/SBK/Booking, Container, Style/SKU/Item, EXP, SC, HS Code, Tracking, and Customer ID numbers from invoice_number and po_numbers."""


def load_config(config_path: Path = DEFAULT_CONFIG_PATH) -> dict:
    return json.loads(config_path.read_text(encoding="utf-8-sig"))


def resolve_project_path(raw: str | Path) -> Path:
    p = Path(raw)
    return p if p.is_absolute() else PROJECT_ROOT / p


def load_env(
    env_path: Path = PROJECT_ROOT / ".env",
    required: tuple[str, ...] = (
        "AZURE_OPENAI_ENDPOINT",
        "AZURE_OPENAI_DEPLOYMENT",
        "AZURE_OPENAI_API_KEY",
    ),
) -> dict[str, str]:
    values = dict(os.environ)
    if env_path.is_file():
        for raw in env_path.read_text(encoding="utf-8-sig").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            values.setdefault(key.strip(), val.strip().strip("\"'"))
    missing = [k for k in required if not values.get(k)]
    if missing:
        raise RuntimeError(f"Missing required .env settings: {', '.join(missing)}")
    return values


def _clean_opt(value: object) -> str | None:
    if value is None:
        return None
    val = str(value).strip()
    return None if not val or val.lower() in ("null", "none", "-", "n/a", "na") else val


def _merge_seals(existing: str | None, incoming: str | None) -> str | None:
    parts = [s.strip() for val in (existing, incoming) if val for s in val.split(",") if s.strip()]
    return ", ".join(dict.fromkeys(parts)) or None


_DATE_FMTS = (
    "%d-%b-%Y",
    "%d-%B-%Y",
    "%d-%b-%y",
    "%d-%B-%y",
    "%Y-%m-%d",
    "%d %b %Y",
    "%d %B %Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%d.%m.%Y",
    "%d.%m.%y",
)


def normalize_date(value: str | None) -> tuple[str | None, datetime | None, bool]:
    val = _clean_opt(value)
    if val is None:
        return None, None, True
    cleaned = re.sub(r"\s+", " ", val).replace("–", "-")
    for fmt in _DATE_FMTS:
        try:
            dt = datetime.strptime(cleaned, fmt)
            return dt.strftime("%d-%b-%Y"), dt, True
        except ValueError:
            continue
    # Unambiguous slash dates (e.g. 12/13/2026 or 13/12/2026)
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", cleaned)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        try:
            dt = datetime(y, a, b) if b > 12 else datetime(y, b, a) if a > 12 else None
            if dt is not None:
                return dt.strftime("%d-%b-%Y"), dt, True
        except ValueError:
            pass
    return val, None, False


def _validate_section_ii(sec: dict[str, str | None]) -> list[str]:
    warnings: list[str] = []
    etd_str, etd_dt, etd_ok = normalize_date(sec.get("etd"))
    eta_str, eta_dt, eta_ok = normalize_date(sec.get("eta"))
    sec["etd"] = etd_str
    sec["eta"] = eta_str
    if not etd_ok and etd_str:
        warnings.append(f"unparsed_etd:{etd_str}")
    if not eta_ok and eta_str:
        warnings.append(f"unparsed_eta:{eta_str}")
    if etd_dt and eta_dt and eta_dt < etd_dt:
        warnings.append(f"eta_before_etd:{eta_str}<{etd_str}")
    return warnings


def merge_groups(groups: list[dict]) -> list[dict]:
    merged: dict[tuple[str, str | None], dict] = {}
    for grp in groups:
        lot = _clean_opt(grp.get("lot"))
        inv = _clean_opt(grp.get("invoice_number"))
        pos = list(dict.fromkeys(v for item in grp.get("po_numbers", []) if (v := _clean_opt(item))))
        if inv is None and not pos:
            continue

        sec_in = grp.get("section_ii") or {k: grp.get(k) for k in SHIPPING_FIELDS}
        sec = {k: _clean_opt(sec_in.get(k)) for k in SHIPPING_FIELDS}
        sec["seal_number"] = _merge_seals(None, sec["seal_number"])
        warns = list(dict.fromkeys([*(grp.get("warnings") or []), *_validate_section_ii(sec)]))

        # Split comma/semicolon-joined invoice cells into separate invoice records.
        invs = [p.strip() for p in re.split(r"[,;]", inv) if p.strip()] if inv else [None]
        for single_inv in invs:
            key = ("inv", single_inv) if single_inv is not None else ("lot", lot) if lot is not None else ("none", None)
            if key not in merged:
                entry = {"lot": lot, "invoice_number": single_inv, "po_numbers": list(pos), "section_ii": dict(sec)}
                if warns:
                    entry["warnings"] = list(warns)
                merged[key] = entry
            else:
                dst = merged[key]
                if dst["lot"] is None and lot is not None:
                    dst["lot"] = lot
                for po in pos:
                    if po not in dst["po_numbers"]:
                        dst["po_numbers"].append(po)
                dst["section_ii"]["seal_number"] = _merge_seals(dst["section_ii"]["seal_number"], sec["seal_number"])
                for k in SHIPPING_FIELDS:
                    if k != "seal_number" and dst["section_ii"][k] is None and sec[k] is not None:
                        dst["section_ii"][k] = sec[k]
                if warns:
                    dst["warnings"] = list(dict.fromkeys([*dst.get("warnings", []), *warns]))
    return list(merged.values())


def parse_extraction_json(raw: str) -> list[dict]:
    data = json.loads(raw)
    if not isinstance(data, dict) or not isinstance(data.get("groups"), list):
        raise ValueError("Model response must be a JSON object with a 'groups' list")
    validated = []
    for entry in data["groups"]:
        if not isinstance(entry, dict):
            raise ValueError("Each group entry must be a JSON object")
        if not isinstance(entry.get("po_numbers", []), list):
            raise ValueError("Expected list for po_numbers")
        validated.append(entry)
    return merge_groups(validated)


def chunk_text(text: str, max_chars: int = 45000, header_lines: int = 25) -> list[str]:
    if len(text) <= max_chars:
        return [text]

    # Split per sheet/page section first so each continuation keeps its own header lines.
    sections = re.split(r"\n\n(?==== (?:Sheet:|Page ))", text)
    chunks: list[str] = []
    for section in sections:
        if len(section) <= max_chars:
            if chunks and len(chunks[-1]) + len(section) + 2 <= max_chars:
                chunks[-1] += "\n\n" + section
            else:
                chunks.append(section)
            continue

        lines = section.splitlines()
        prefix = "\n".join(lines[:header_lines])[:2500]
        cur = prefix
        for line in lines[header_lines:]:
            if len(cur) + len(line) + 1 > max_chars and cur != prefix:
                chunks.append(cur)
                cur = prefix + "\n[continued]\n" + line
            else:
                cur += "\n" + line
        if cur:
            chunks.append(cur)
    return chunks


def build_system_prompt(extra_rules: list[str] | None = None) -> str:
    if not extra_rules:
        return SYSTEM_PROMPT
    additions = "\n".join(f"- {rule.strip()}" for rule in extra_rules if rule and rule.strip())
    return f"{SYSTEM_PROMPT}\n\nAdditional workspace rules:\n{additions}" if additions else SYSTEM_PROMPT


def _post_chat_completion(payload: dict, env: dict[str, str], timeout: int, max_retries: int) -> str:
    url = env["AZURE_OPENAI_ENDPOINT"].rstrip("/") + "/chat/completions"
    body_bytes = json.dumps(payload).encode("utf-8")
    headers = {"Content-Type": "application/json", "api-key": env["AZURE_OPENAI_API_KEY"]}

    for attempt in range(max_retries):
        req = urllib.request.Request(url, data=body_bytes, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))["choices"][0]["message"]["content"]
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:300]
            if exc.code in RETRYABLE_HTTP_CODES and attempt + 1 < max_retries:
                time.sleep(2 ** attempt)
                continue
            raise RuntimeError(f"Azure OpenAI HTTP {exc.code}: {detail}") from exc
        except (urllib.error.URLError, TimeoutError) as exc:
            if attempt + 1 < max_retries:
                time.sleep(2 ** attempt)
                continue
            raise RuntimeError(f"Azure OpenAI network error: {exc}") from exc
    raise RuntimeError("Azure OpenAI request exhausted retries")


def extract_with_gpt(
    content: str | DocumentContent,
    filename: str,
    env: dict[str, str],
    timeout: int = 120,
    max_chars_per_chunk: int = 45000,
    max_retries: int = 3,
    extra_prompt_rules: list[str] | None = None,
) -> list[dict]:
    doc = DocumentContent(text=content) if isinstance(content, str) else content
    if doc.is_empty:
        return []

    sys_prompt = build_system_prompt(extra_prompt_rules)
    all_groups: list[dict] = []

    if doc.images:
        user_parts: list[dict] = [{"type": "text", "text": f"Filename: {filename}\n\n{doc.text}".strip()}]
        for img_url in doc.images:
            user_parts.append({"type": "image_url", "image_url": {"url": img_url}})
        payload = {
            "model": env["AZURE_OPENAI_DEPLOYMENT"],
            "response_format": {"type": "json_object"},
            "messages": [
                {"role": "system", "content": sys_prompt},
                {"role": "user", "content": user_parts},
            ],
        }
        raw = _post_chat_completion(payload, env, timeout=timeout, max_retries=max_retries)
        all_groups.extend(parse_extraction_json(raw))
    else:
        chunks = chunk_text(doc.text, max_chars=max_chars_per_chunk)
        total = len(chunks)
        for idx, chunk in enumerate(chunks, 1):
            label = f"Filename: {filename}" if total == 1 else f"Filename: {filename} (Part {idx}/{total})"
            payload = {
                "model": env["AZURE_OPENAI_DEPLOYMENT"],
                "response_format": {"type": "json_object"},
                "messages": [
                    {"role": "system", "content": sys_prompt},
                    {"role": "user", "content": f"{label}\n\n{chunk}"},
                ],
            }
            raw = _post_chat_completion(payload, env, timeout=timeout, max_retries=max_retries)
            all_groups.extend(parse_extraction_json(raw))

    merged = merge_groups(all_groups)
    if doc.warnings:
        for grp in merged:
            grp["warnings"] = list(dict.fromkeys([*doc.warnings, *grp.get("warnings", [])]))
    return merged


def build_output(
    ready_items: list[dict],
    unresolved_items: list[dict],
    total_files: int,
    duplicate_files: list[str] | None = None,
) -> dict:
    invoices: dict[str, dict] = {}
    dup_invoices = 0
    for item in ready_items:
        inv = item["invoice_number"]
        if inv in invoices:
            dup_invoices += 1
            continue
        sec = {k: item["section_ii"].get(k) for k in SHIPPING_FIELDS}
        missing = [k for k in SHIPPING_FIELDS if not sec.get(k)]
        rec = {
            "ready_to_submit": not missing,
            "missing_fields": missing,
            "rpa_status": item.get("rpa_status", "pending"),
            "invoice_source": item.get("invoice_source", "file"),
            "source_file": item["source_file"],
            "lot": item.get("lot"),
            "po_numbers": item.get("po_numbers", []),
            "section_ii": sec,
        }
        for extra in ("warnings", "erp_before", "rpa_updates", "screenshot", "rpa_error"):
            if item.get(extra) is not None and item.get(extra) != []:
                rec[extra] = item[extra]
        invoices[inv] = rec

    ordered = dict(sorted(invoices.items()))
    ready_count = sum(1 for r in ordered.values() if r["ready_to_submit"])
    return {
        "summary": {
            "total_files": total_files,
            "duplicate_files_skipped": duplicate_files or [],
            "total_invoices": len(ordered),
            "ready_to_submit": ready_count,
            "incomplete": len(ordered) - ready_count,
            "unresolved_no_invoice": len(unresolved_items),
            "duplicate_invoices_skipped": dup_invoices,
        },
        "invoices": ordered,
        "unresolved": unresolved_items,
    }


def _discover_files(target: Path) -> list[tuple[Path, str]]:
    if target.is_file():
        return [(target, target.name)]
    found: list[tuple[Path, str]] = []
    for path in target.rglob("*"):
        if not path.is_file():
            continue
        rel = path.relative_to(target)
        if any(part.startswith((".", "~$")) for part in rel.parts):
            continue
        found.append((path, rel.as_posix()))
    return sorted(found, key=lambda item: item[1].lower())


def run_extraction(target: Path, config: dict | None = None, max_workers: int | None = None) -> dict:
    cfg = config or load_config()
    az = cfg["azure"]
    env = load_env(
        required=(az["endpoint_env_var"], az["deployment_env_var"], az["api_key_env_var"])
    )
    timeout = int(az.get("timeout_seconds", 120))
    workers = max(1, int(max_workers if max_workers is not None else az.get("max_workers", 4)))
    max_chars = int(az.get("max_chars_per_chunk", 45000))
    max_retries = max(1, int(az.get("max_retries", 3)))
    extra_rules = az.get("extra_prompt_rules") or []

    ready_items: list[dict] = []
    unresolved_items: list[dict] = []
    seen_hashes: dict[str, str] = {}
    duplicate_files: list[str] = []
    unique_files: list[tuple[Path, str]] = []
    total_files = 0

    for path, rel_name in _discover_files(target):
        if path.suffix.lower() not in SUPPORTED_EXTS:
            print(f"[skip] {rel_name}", file=sys.stderr)
            continue
        total_files += 1
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest in seen_hashes:
            duplicate_files.append(rel_name)
            print(f"[dup] {rel_name} (identical to {seen_hashes[digest]})", flush=True)
            continue
        seen_hashes[digest] = rel_name
        unique_files.append((path, rel_name))

    def _process_file(item: tuple[Path, str]) -> tuple[str, list[dict] | None, list[str], str | None]:
        path, rel_name = item
        try:
            doc = read_document(path)
            if doc.is_empty:
                return rel_name, [], doc.warnings, None
            groups = extract_with_gpt(
                doc,
                rel_name,
                env,
                timeout=timeout,
                max_chars_per_chunk=max_chars,
                max_retries=max_retries,
                extra_prompt_rules=extra_rules,
            )
            return rel_name, groups, doc.warnings, None
        except Exception as exc:
            return rel_name, None, [], str(exc)

    if workers > 1 and len(unique_files) > 1:
        with ThreadPoolExecutor(max_workers=min(workers, len(unique_files))) as pool:
            results = list(pool.map(_process_file, unique_files))
    else:
        results = [_process_file(item) for item in unique_files]

    for rel_name, groups, doc_warns, error in results:
        if error is not None or groups is None:
            print(f"[error] {rel_name}: {error}", file=sys.stderr)
            unresolved_items.append({"source_file": rel_name, "reason": f"extract_error: {error}"})
            continue
        if not groups and doc_warns:
            print(f"[warn] {rel_name}: {', '.join(doc_warns)}", file=sys.stderr)
            unresolved_items.append({"source_file": rel_name, "reason": ", ".join(doc_warns)})
            continue

        print(f"{rel_name} ({len(groups)} groups)", flush=True)
        for grp in groups:
            base = {
                "source_file": rel_name,
                "lot": grp["lot"],
                "po_numbers": grp["po_numbers"],
                "section_ii": grp["section_ii"],
            }
            if grp.get("warnings"):
                base["warnings"] = grp["warnings"]
            if grp["invoice_number"]:
                ready_items.append({**base, "invoice_number": grp["invoice_number"], "invoice_source": "file"})
            else:
                unresolved_items.append({**base, "reason": "pending_erp_lookup"})

            tag = f"[LOT {grp['lot']}] " if grp["lot"] else ""
            inv = grp["invoice_number"] or "PENDING_ERP"
            po = ", ".join(grp["po_numbers"]) or "-"
            sec = grp["section_ii"]
            warn_str = f" | WARN: {', '.join(grp['warnings'])}" if grp.get("warnings") else ""
            print(
                f"  {tag}Invoice: {inv} | PO: {po} | ETD: {sec['etd'] or '-'} | ETA: {sec['eta'] or '-'}{warn_str}",
                flush=True,
            )

    return build_output(ready_items, unresolved_items, total_files, duplicate_files)
