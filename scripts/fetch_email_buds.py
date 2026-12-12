import email
import hashlib
import imaplib
import json
import os
import re
from datetime import datetime, timezone
from email.header import decode_header
from io import BytesIO
from pathlib import Path

import openpyxl

IMAP_HOST = (os.environ.get("IMAP_HOST") or "imap.gmail.com").strip()
IMAP_PORT = int(os.environ.get("IMAP_PORT") or "993")
EMAIL_USER = (os.environ.get("EMAIL_USER") or os.environ.get("IMAP_USER") or "").strip()
EMAIL_PASS = (os.environ.get("EMAIL_PASS") or os.environ.get("IMAP_PASS") or "").strip().replace(" ", "")
SUBJECT_FILTER = (os.environ.get("BUDS_SUBJECT_FILTER") or os.environ.get("MAIL_SUBJECT_FILTER") or "").strip()
SENDER_FILTER = (os.environ.get("BUDS_SENDER_FILTER") or os.environ.get("MAIL_SENDER_FILTER") or "").strip()
FEED_PATH = Path("data/buds_feed.json")


def decode_mime(val: str) -> str:
    if not val:
        return ""
    parts = []
    for chunk, enc in decode_header(val):
        if isinstance(chunk, bytes):
            parts.append(chunk.decode(enc or "utf-8", errors="replace"))
        else:
            parts.append(str(chunk))
    return "".join(parts)


def norm_str(v) -> str:
    return "" if v is None else str(v).strip()


def norm_line(v) -> str:
    s = norm_str(v).upper()
    s = re.sub(r"^L-?0*", "", s)
    return s or norm_str(v)


def norm_category(v) -> str:
    s = norm_str(v).lower()
    if not s:
        return ""
    if "no rejection" in s:
        return "NO Rejection"
    if s in ("process", "procees"):
        return "Process"
    if s == "rmd":
        return "RMD"
    if s == "smt":
        return "SMT"
    return norm_str(v)


def parse_date(v) -> str:
    if v is None or v == "":
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    s = norm_str(v)
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return s[:10]
    m = re.match(r"^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$", s)
    if m:
        return f"{m.group(3)}-{m.group(2).zfill(2)}-{m.group(1).zfill(2)}"
    return ""


def to_num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^0-9.\-]", "", str(v))
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def parse_buds_workbook(raw_bytes: bytes) -> list[dict]:
    wb = openpyxl.load_workbook(BytesIO(raw_bytes), data_only=True, read_only=True)
    sheet_name = next((n for n in wb.sheetnames if n.strip().lower() == "buds"), None)
    if not sheet_name:
        print(f"  -> Skipped workbook (no 'Buds' sheet; found: {wb.sheetnames})")
        return []
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header_idx = next(
        (
            i for i, r in enumerate(rows)
            if any(norm_str(c).lower() == "date" for c in r)
            and any(norm_str(c).lower() == "model" for c in r)
        ),
        -1,
    )
    if header_idx < 0:
        print("  -> Header row not found in Buds sheet")
        return []

    headers = [norm_str(h).lower() for h in rows[header_idx]]

    def col(prefix: str) -> int:
        for idx, h in enumerate(headers):
            if h == prefix or h.startswith(prefix):
                return idx
        return -1

    c_date, c_shift, c_model, c_col = col("date"), col("shift"), col("model"), col("colour")
    c_line, c_def, c_iss, c_stg = col("line"), col("defect"), col("issue"), col("stage")
    c_act, c_in, c_out, c_input = col("action"), col("in"), col("out"), col("input")
    c_pend = col("panding") if col("panding") >= 0 else col("pending")
    c_cat, c_wip = col("category"), col("wip")

    def get(r, idx):
        return r[idx] if 0 <= idx < len(r) else None

    out = []
    dup_counter = {}
    for r in rows[header_idx + 1:]:
        date = parse_date(get(r, c_date))
        model = norm_str(get(r, c_model))
        line = norm_line(get(r, c_line))
        if not date or not model or not line:
            continue

        in_qty = to_num(get(r, c_in))
        out_qty = to_num(get(r, c_out))
        input_qty = to_num(get(r, c_input))
        pend_raw = get(r, c_pend)
        pending_qty = to_num(pend_raw) if pend_raw not in (None, "") else max(0.0, in_qty - out_qty)
        wip = norm_str(get(r, c_wip)).upper() == "WIP"

        rec = {
            "date": date,
            "shift": norm_str(get(r, c_shift)) or "DAY",
            "model": model,
            "colour": norm_str(get(r, c_col)),
            "line": line,
            "defect": norm_str(get(r, c_def)),
            "issue": norm_str(get(r, c_iss)),
            "stage": norm_str(get(r, c_stg)).upper(),
            "action": norm_str(get(r, c_act)),
            "inQty": int(in_qty) if in_qty.is_integer() else in_qty,
            "outQty": int(out_qty) if out_qty.is_integer() else out_qty,
            "pendingQty": int(pending_qty) if pending_qty.is_integer() else pending_qty,
            "inputQty": int(input_qty) if input_qty.is_integer() else input_qty,
            "category": norm_category(get(r, c_cat)),
            "wip": wip,
            "source": "email",
        }
        base_key = "|".join([
            rec["date"], rec["shift"], rec["model"], rec["colour"], rec["line"],
            rec["defect"], rec["issue"], rec["stage"], rec["action"],
            str(rec["inQty"]), str(rec["outQty"]), str(rec["inputQty"]),
            rec["category"], "WIP" if wip else ""
        ])
        dup_counter[base_key] = dup_counter.get(base_key, 0) + 1
        rec["sig"] = f"{base_key}|{dup_counter[base_key]}"
        out.append(rec)
    return out


def main():
    print(
        f"Secret check -> IMAP_HOST: {IMAP_HOST} | USER set: {bool(EMAIL_USER)} | "
        f"PASS set: {bool(EMAIL_PASS)} | SUBJECT_FILTER: '{SUBJECT_FILTER}' | SENDER_FILTER: '{SENDER_FILTER}'"
    )
    if not EMAIL_USER or not EMAIL_PASS:
        raise RuntimeError(f"Missing secret -> USER empty: {not EMAIL_USER}, PASS empty: {not EMAIL_PASS}")

    existing = {"records": [], "processed_hashes": []}
    if FEED_PATH.exists():
        existing = json.loads(FEED_PATH.read_text(encoding="utf-8"))

    processed_hashes = set(existing.get("processed_hashes", []))
    by_date_records: dict[str, list[dict]] = {}
    for r in existing.get("records", []):
        by_date_records.setdefault(r["date"], []).append(r)

    print(f"Connecting to {IMAP_HOST}:{IMAP_PORT} as {EMAIL_USER}...")
    mail = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
    mail.login(EMAIL_USER, EMAIL_PASS)
    mail.select("INBOX")
    print("Login successful! Checking recent emails...")

    status, msg_nums = mail.search(None, "ALL")
    if status != "OK":
        raise RuntimeError("IMAP search failed")

    ids = msg_nums[0].split()[-100:]
    matched_emails = 0
    new_files = 0

    for num in ids:
        _, hdr_data = mail.fetch(num, "(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM)])")
        hdr_msg = email.message_from_bytes(hdr_data[0][1])
        subj = decode_mime(hdr_msg.get("Subject", ""))
        sender = decode_mime(hdr_msg.get("From", ""))

        if SUBJECT_FILTER and SUBJECT_FILTER.lower() not in subj.lower():
            continue
        if SENDER_FILTER and SENDER_FILTER.lower() not in sender.lower():
            continue

        matched_emails += 1
        print(f"Matched Email -> From: {sender} | Subject: {subj}")
        _, data = mail.fetch(num, "(RFC822)")
        msg = email.message_from_bytes(data[0][1])

        for part in msg.walk():
            fname = decode_mime(part.get_filename() or "")
            if not fname.lower().endswith((".xlsx", ".xlsm")):
                continue
            payload = part.get_payload(decode=True)
            if not payload:
                continue
            fhash = hashlib.sha256(payload).hexdigest()
            if fhash in processed_hashes:
                print(f"  -> Already processed {fname} (skipping duplicate)")
                continue

            parsed = parse_buds_workbook(payload)
            if not parsed:
                continue

            dates_in_file = {r["date"] for r in parsed}
            for d in dates_in_file:
                by_date_records[d] = [r for r in parsed if r["date"] == d]

            processed_hashes.add(fhash)
            new_files += 1
            print(f"  -> Processed {fname}: {len(parsed)} rows across {len(dates_in_file)} dates")

    mail.logout()
    print(f"Scanned {len(ids)} recent emails | Matched filter: {matched_emails} | New files parsed: {new_files}")

    merged = []
    for d in sorted(by_date_records.keys()):
        merged.extend(by_date_records[d])

    FEED_PATH.parent.mkdir(parents=True, exist_ok=True)
    FEED_PATH.write_text(
        json.dumps(
            {
                "updated_at": datetime.now(timezone.utc).isoformat(),
                "new_files_processed": new_files,
                "processed_hashes": sorted(processed_hashes)[-200:],
                "records": merged,
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    print(f"Saved {len(merged)} total records to {FEED_PATH}")


if __name__ == "__main__":
    main()
