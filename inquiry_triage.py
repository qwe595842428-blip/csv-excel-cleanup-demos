#!/usr/bin/env python3
"""
B2B Export Inquiry Triage CLI (Zero-Dependency Python 3)
Reads an exported CSV of incoming B2B inquiries, scores each lead A / B / C,
identifies missing commercial fields (quantity, destination, Incoterms, timeline),
flags generic/spam risks, and generates both a clean CSV and a Markdown action brief.
"""

import argparse
import csv
import os
import re
from collections import Counter
from datetime import datetime

FREE_EMAIL_DOMAINS = {
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com",
    "qq.com", "163.com", "126.com", "icloud.com", "aol.com", "mail.ru"
}

SPAM_PATTERNS = [
    r"\burgent\b.*\bkindly\b",
    r"\bsend catalog\b.*\bprice list\b",
    r"\bdear sir/madam\b",
    r"\bwhatsapp me\b",
    r"\bbest price asap\b",
]

INCOTERMS = ["fob", "cif", "exw", "ddp", "dap", "fca", "cfr", "cnf"]


def score_inquiry(row: dict) -> dict:
    email = (row.get("email") or "").strip().lower()
    company = (row.get("company") or "").strip()
    subject = (row.get("subject") or "").strip()
    message = (row.get("message") or "").strip()
    text = f"{subject} {message}".lower()

    score = 0
    signals = []
    missing = []
    risks = []

    # 1. Domain & company check
    domain = email.split("@")[-1] if "@" in email else ""
    if domain and domain not in FREE_EMAIL_DOMAINS:
        score += 20
        signals.append("corporate_email_domain")
    elif domain:
        risks.append("free_webmail_domain")

    if company:
        score += 10
        signals.append("company_named")
    else:
        missing.append("company_name")

    # 2. Specific quantity / MOQ / volume
    has_qty = bool(re.search(r"\b\d[\d,\.]*\s*(pcs|units|sets|tons|kg|mt|containers|fcl|lcl|cartons|boxes)\b", text))
    if has_qty:
        score += 25
        signals.append("explicit_quantity")
    else:
        missing.append("order_quantity")

    # 3. Product / SKU / specs mentioned
    has_specs = bool(re.search(r"\b(sku|model|spec|dimensions|material|voltage|oem|odm|hs code|drawing|tolerance|vin|engine)\b", text)) or len(message) > 180
    if has_specs:
        score += 20
        signals.append("specific_product_or_specs")
    else:
        missing.append("product_specifications")

    # 4. Destination / Incoterms / Timeline
    has_incoterm = any(re.search(rf"\b{term}\b", text) for term in INCOTERMS)
    has_dest = bool(re.search(r"\b(port|ship to|delivery to|destination|usa|uk|eu|europe|germany|netherlands|russia|australia|canada|dubai|uae)\b", text))
    if has_incoterm or has_dest:
        score += 15
        signals.append("destination_or_incoterms")
    else:
        missing.append("destination_port_and_incoterms")

    has_timeline = bool(re.search(r"\b(q[1-4]|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|week|month|deadline|lead time|target date)\b", text))
    if has_timeline:
        score += 10
        signals.append("timeline_stated")
    else:
        missing.append("target_delivery_timeline")

    # 5. Generic / spam deductions
    for pat in SPAM_PATTERNS:
        if re.search(pat, text):
            score -= 15
            risks.append(f"generic_phrase:{pat}")

    if len(message) < 60:
        score -= 10
        risks.append("very_short_inquiry")

    score = max(0, min(100, score))

    if score >= 65:
        grade = "A (High Intent - Reply First)"
    elif score >= 35:
        grade = "B (Clarify Missing Specs)"
    else:
        grade = "C (Low Signal / Template Reply)"

    return {
        **row,
        "score": score,
        "grade": grade,
        "positive_signals": "; ".join(signals) if signals else "none",
        "missing_fields": "; ".join(missing) if missing else "none",
        "risk_flags": "; ".join(risks) if risks else "none",
    }


def main():
    parser = argparse.ArgumentParser(description="Triage B2B export inquiries from CSV.")
    parser.add_argument("input_csv", help="Path to input inquiries CSV")
    parser.add_argument("--out-dir", default=".", help="Directory for output files")
    args = parser.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    with open(args.input_csv, mode="r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        results = [score_inquiry(r) for r in reader]

    results.sort(key=lambda x: x["score"], reverse=True)

    out_csv = os.path.join(args.out_dir, "triaged_inquiries.csv")
    if results:
        fieldnames = list(results[0].keys())
        with open(out_csv, mode="w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(results)

    grade_counts = Counter(r["grade"].split(" ")[0] for r in results)
    out_md = os.path.join(args.out_dir, "triage_report.md")
    with open(out_md, mode="w", encoding="utf-8") as f:
        f.write(f"# B2B Export Inquiry Triage Report\n\n")
        f.write(f"- Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}\n")
        f.write(f"- Total Inquiries: **{len(results)}** (Grade A: {grade_counts['A']}, Grade B: {grade_counts['B']}, Grade C: {grade_counts['C']})\n\n")
        f.write("## Ranked Action Queue\n\n")
        for idx, r in enumerate(results, 1):
            f.write(f"### {idx}. [{r['grade']}] Score {r['score']}/100 — {r.get('company') or r.get('sender_name') or 'Unknown'}\n")
            f.write(f"- **Email:** {r.get('email', '')}\n")
            f.write(f"- **Subject:** {r.get('subject', '')}\n")
            f.write(f"- **Positive Signals:** {r['positive_signals']}\n")
            f.write(f"- **Missing Fields to Ask:** {r['missing_fields']}\n")
            f.write(f"- **Risk Flags:** {r['risk_flags']}\n\n")

    print(f"Processed {len(results)} inquiries -> {out_csv} and {out_md}")


if __name__ == "__main__":
    main()
