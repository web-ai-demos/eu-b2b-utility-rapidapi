# -*- coding: utf-8 -*-
"""
AI_Ops_Bot/ops_engine.py
Core deterministic engine for:
1. Multimodal Invoice / Receipt OCR (Image & PDF) -> Reconciled Accounting JSON
2. Cumulative Two-Sheet Excel (.xlsx) Export with dynamic =SUM(...) and line formulas
3. Instant Corporate A4 PDF Quote / Estimate Generator (Unicode Romanian + English)
"""

from __future__ import annotations

import json
import os
import re
import time
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

MODULE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = MODULE_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

try:
    from b2b_common import (
        PREFERRED_GEMINI_MODELS as _REPO_MODELS,
        call_gemini as _repo_call_gemini,
        extract_json_object as _repo_extract_json,
        get_gemini_api_key as _repo_get_key,
    )
except Exception:
    _REPO_MODELS = []
    _repo_call_gemini = None
    _repo_extract_json = None
    _repo_get_key = None

CROSS_GEN_MODELS: List[str] = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-3.8-flash-lite",
    "gemini-3.8-flash",
    "gemini-2.5-flash",
]

MAX_DOCUMENT_BYTES = 15 * 1024 * 1024
SUPPORTED_MIMES = {
    "image/jpeg",
    "image/jpg",
    "image/png",
    "image/webp",
    "application/pdf",
}

_FONT_REGISTERED: Optional[Tuple[str, str]] = None


def _get_api_key() -> str:
    if _repo_get_key is not None:
        return _repo_get_key()
    key = (os.getenv("GEMINI_API_KEY") or "").strip()
    if not key:
        raise RuntimeError("Missing GEMINI_API_KEY in environment or .env file.")
    return key


def _get_model_candidates() -> List[str]:
    custom = (os.getenv("GEMINI_MODEL") or "").strip()
    base = list(_REPO_MODELS) if _REPO_MODELS else []
    ordered: List[str] = []
    for m in ([custom] if custom else []) + base + CROSS_GEN_MODELS:
        if m and m not in ordered:
            ordered.append(m)
    return ordered


def _parse_json_dict(raw_text: str) -> Dict[str, Any]:
    if _repo_extract_json is not None:
        parsed = _repo_extract_json(raw_text)
        if isinstance(parsed, dict):
            return parsed
    txt = (raw_text or "").strip()
    if "```json" in txt:
        txt = txt.split("```json", 1)[1].split("```", 1)[0].strip()
    elif "```" in txt:
        txt = txt.split("```", 1)[1].split("```", 1)[0].strip()
    start = txt.find("{")
    end = txt.rfind("}")
    if start != -1 and end > start:
        txt = txt[start : end + 1]
    obj = json.loads(txt)
    if not isinstance(obj, dict):
        raise ValueError("Expected JSON object from model.")
    return obj


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    s = re.sub(r"[^0-9,.\-]", "", s)
    if not s or s in ("-", ".", ","):
        return default
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) in (1, 2):
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return default


def reconcile_invoice_dict(raw: Dict[str, Any]) -> Dict[str, Any]:
    """Deterministically computes line totals, subtotal, and grand total; flags OCR mismatches."""
    doc_type = str(raw.get("document_type") or "INVOICE").upper().strip()
    if doc_type not in ("INVOICE", "RECEIPT"):
        doc_type = "INVOICE"

    currency = re.sub(r"[^A-Z]", "", str(raw.get("currency") or "RON").upper())[:3] or "RON"
    raw_items = raw.get("line_items") if isinstance(raw.get("line_items"), list) else []

    clean_items: List[Dict[str, Any]] = []
    computed_subtotal = 0.0
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        desc = str(item.get("description") or "Item").strip()[:160]
        qty = _to_float(item.get("quantity"), 1.0)
        if qty <= 0:
            qty = 1.0
        unit_p = _to_float(item.get("unit_price"), 0.0)
        if unit_p == 0.0 and item.get("line_total") is not None:
            unit_p = round(_to_float(item.get("line_total"), 0.0) / qty, 4)
        line_tot = round(qty * unit_p, 2)
        computed_subtotal = round(computed_subtotal + line_tot, 2)
        clean_items.append(
            {
                "description": desc,
                "quantity": round(qty, 3),
                "unit_price": round(unit_p, 2),
                "line_total": line_tot,
            }
        )

    ocr_subtotal = round(_to_float(raw.get("subtotal"), computed_subtotal), 2)
    tax_amount = round(_to_float(raw.get("tax_amount"), 0.0), 2)
    ocr_grand = _to_float(raw.get("grand_total"), -1.0)

    if clean_items:
        subtotal = computed_subtotal
    else:
        subtotal = ocr_subtotal if ocr_subtotal > 0 else max(0.0, round(ocr_grand - tax_amount, 2))
        if subtotal > 0:
            clean_items.append(
                {
                    "description": str(raw.get("vendor_name") or "General Purchase").strip(),
                    "quantity": 1.0,
                    "unit_price": subtotal,
                    "line_total": subtotal,
                }
            )

    computed_grand = round(subtotal + tax_amount, 2)
    discrepancy = False
    if ocr_grand >= 0 and abs(computed_grand - round(ocr_grand, 2)) > 0.05:
        discrepancy = True

    issue_date = str(raw.get("issue_date") or "").strip()
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", issue_date):
        issue_date = datetime.now().strftime("%Y-%m-%d")

    return {
        "document_type": doc_type,
        "invoice_number": str(raw.get("invoice_number") or "N/A").strip()[:50],
        "issue_date": issue_date,
        "vendor_name": str(raw.get("vendor_name") or "Unknown Vendor").strip()[:120],
        "vendor_tax_id": str(raw.get("vendor_tax_id") or "").strip()[:40],
        "buyer_name": str(raw.get("buyer_name") or "").strip()[:120],
        "currency": currency,
        "category": str(raw.get("category") or "General").strip()[:45],
        "line_items": clean_items,
        "subtotal": subtotal,
        "tax_amount": tax_amount,
        "grand_total": computed_grand,
        "ocr_reported_total": round(ocr_grand, 2) if ocr_grand >= 0 else computed_grand,
        "ocr_discrepancy_flagged": discrepancy,
    }


def extract_invoice_or_receipt(
    file_bytes: bytes,
    mime_type: str,
    lang: str = "en",
) -> Dict[str, Any]:
    """Extracts structured accounting fields from an invoice/receipt photo or PDF via Gemini multimodal."""
    if not file_bytes:
        raise ValueError("Uploaded document is empty.")
    if len(file_bytes) > MAX_DOCUMENT_BYTES:
        raise ValueError("Document exceeds maximum size of 15 MB.")

    norm_mime = (mime_type or "image/jpeg").lower().strip()
    if norm_mime == "image/jpg":
        norm_mime = "image/jpeg"
    if norm_mime not in SUPPORTED_MIMES:
        raise ValueError(f"Unsupported document format: {norm_mime}. Send JPG, PNG, WEBP, or PDF.")

    prompt = (
        "Extract every accounting detail from this invoice or receipt with 100% precision.\n"
        "Return ONLY a valid JSON object matching this exact schema:\n"
        "{\n"
        '  "document_type": "INVOICE" or "RECEIPT",\n'
        '  "invoice_number": "string",\n'
        '  "issue_date": "YYYY-MM-DD",\n'
        '  "vendor_name": "string",\n'
        '  "vendor_tax_id": "CUI / CIF / VAT ID string or empty",\n'
        '  "buyer_name": "string or empty",\n'
        '  "currency": "3-letter ISO code like RON, EUR, USD, GBP",\n'
        '  "category": "Equipment | Software | Utilities | Fuel | Office | Inventory | Services | Food",\n'
        '  "line_items": [\n'
        '    {"description": "item name", "quantity": 1, "unit_price": 0.00}\n'
        "  ],\n"
        '  "subtotal": 0.00,\n'
        '  "tax_amount": 0.00,\n'
        '  "grand_total": 0.00\n'
        "}\n"
        "Rules: unit_price must be pre-tax net unit price if VAT/tax is shown separately; otherwise net=gross and tax_amount=0."
    )

    client = genai.Client(
        api_key=_get_api_key(),
        http_options=types.HttpOptions(timeout=35_000, retry_options=types.HttpRetryOptions(attempts=1)),
    )
    part_doc = types.Part.from_bytes(data=file_bytes, mime_type=norm_mime)

    last_err: Optional[Exception] = None
    for model_name in _get_model_candidates():
        try:
            resp = client.models.generate_content(
                model=model_name,
                contents=[part_doc, prompt],
                config=types.GenerateContentConfig(
                    temperature=0.1,
                    response_mime_type="application/json",
                ),
            )
            raw_dict = _parse_json_dict(resp.text or "")
            return reconcile_invoice_dict(raw_dict)
        except Exception as exc:
            last_err = exc
            continue

    raise RuntimeError(f"Could not extract invoice details via Gemini: {last_err}")


def export_invoices_to_excel(records: List[Dict[str, Any]], output_path: str | Path) -> Path:
    """Exports one or multiple reconciled invoice records into a clean 2-sheet accounting .xlsx file."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Invoices_Summary"
    ws_lines = wb.create_sheet(title="Line_Items")

    header_fill = PatternFill("solid", fgColor="0F172A")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    total_fill = PatternFill("solid", fgColor="ECFDF5")
    total_font = Font(name="Calibri", size=11, bold=True, color="065F46")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin_border = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )

    sum_headers = [
        "Issue Date",
        "Type",
        "Invoice #",
        "Vendor Name",
        "Vendor Tax ID",
        "Category",
        "Currency",
        "Subtotal",
        "Tax / VAT",
        "Grand Total",
        "Math Status",
    ]
    ws_sum.append(sum_headers)
    for col_idx in range(1, len(sum_headers) + 1):
        cell = ws_sum.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.freeze_panes = "A2"

    line_headers = [
        "Invoice #",
        "Issue Date",
        "Vendor Name",
        "Quantity",
        "Unit Price",
        "Line Total",
        "Currency",
        "Item Description",
    ]
    ws_lines.append(line_headers)
    for col_idx in range(1, len(line_headers) + 1):
        cell = ws_lines.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_lines.freeze_panes = "A2"

    line_row_idx = 2
    for idx, rec in enumerate(records, start=2):
        status_txt = "VERIFY_OCR_DIFF" if rec.get("ocr_discrepancy_flagged") else "VERIFIED_OK"
        ws_sum.append(
            [
                rec.get("issue_date", ""),
                rec.get("document_type", "INVOICE"),
                rec.get("invoice_number", "N/A"),
                rec.get("vendor_name", ""),
                rec.get("vendor_tax_id", ""),
                rec.get("category", "General"),
                rec.get("currency", "RON"),
                float(rec.get("subtotal", 0.0)),
                float(rec.get("tax_amount", 0.0)),
                float(rec.get("grand_total", 0.0)),
                status_txt,
            ]
        )
        for c in range(1, len(sum_headers) + 1):
            cell = ws_sum.cell(row=idx, column=c)
            cell.font = body_font
            cell.border = thin_border
            if c in (8, 9, 10):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

        for item in rec.get("line_items") or []:
            ws_lines.append(
                [
                    rec.get("invoice_number", "N/A"),
                    rec.get("issue_date", ""),
                    rec.get("vendor_name", ""),
                    float(item.get("quantity", 1.0)),
                    float(item.get("unit_price", 0.0)),
                    f"=D{line_row_idx}*E{line_row_idx}",
                    rec.get("currency", "RON"),
                    item.get("description", ""),
                ]
            )
            for c in range(1, len(line_headers) + 1):
                lcell = ws_lines.cell(row=line_row_idx, column=c)
                lcell.font = body_font
                lcell.border = thin_border
                if c in (4, 5, 6):
                    lcell.number_format = "#,##0.00"
                    lcell.alignment = Alignment(horizontal="right")
            line_row_idx += 1

    last_data_row = max(2, len(records) + 1)
    tot_row = len(records) + 2
    ws_sum.cell(row=tot_row, column=4, value="TOTAL CUMULAT").font = total_font
    ws_sum.cell(row=tot_row, column=8, value=f"=SUM(H2:H{last_data_row})")
    ws_sum.cell(row=tot_row, column=9, value=f"=SUM(I2:I{last_data_row})")
    ws_sum.cell(row=tot_row, column=10, value=f"=SUM(J2:J{last_data_row})")
    for c in range(1, len(sum_headers) + 1):
        tcell = ws_sum.cell(row=tot_row, column=c)
        tcell.fill = total_fill
        tcell.font = total_font
        tcell.border = thin_border
        if c in (8, 9, 10):
            tcell.number_format = "#,##0.00"
            tcell.alignment = Alignment(horizontal="right")

    for sheet in (ws_sum, ws_lines):
        for col in sheet.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            sheet.column_dimensions[col_letter].width = min(44, max(13, max_len + 4))

    wb.save(out)
    return out


def _ensure_unicode_pdf_fonts() -> Tuple[str, str]:
    """Registers a Unicode TrueType font pair (Regular, Bold) so Romanian diacritics render cleanly."""
    global _FONT_REGISTERED
    if _FONT_REGISTERED is not None:
        return _FONT_REGISTERED

    candidates = [
        (Path(r"C:\Windows\Fonts\segoeui.ttf"), Path(r"C:\Windows\Fonts\segoeuib.ttf")),
        (Path(r"C:\Windows\Fonts\arial.ttf"), Path(r"C:\Windows\Fonts\arialbd.ttf")),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
        (Path("/System/Library/Fonts/Supplemental/Arial.ttf"), Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf")),
    ]
    for reg_path, bold_path in candidates:
        if reg_path.is_file() and bold_path.is_file():
            try:
                pdfmetrics.registerFont(TTFont("OpsUnicode", str(reg_path)))
                pdfmetrics.registerFont(TTFont("OpsUnicode-Bold", str(bold_path)))
                _FONT_REGISTERED = ("OpsUnicode", "OpsUnicode-Bold")
                return _FONT_REGISTERED
            except Exception:
                continue

    _FONT_REGISTERED = ("Helvetica", "Helvetica-Bold")
    return _FONT_REGISTERED


def _safe_pdf_text(text: str, font_name: str) -> str:
    if font_name.startswith("OpsUnicode"):
        return text
    repl = str.maketrans("ăâîșțĂÂÎȘȚ", "aaistAAIST")
    return (text or "").translate(repl)


def _parse_quote_spec_with_gemini(spec_text: str) -> Dict[str, Any]:
    prompt = (
        f"Convert this quote/estimate request into structured JSON:\n\"\"\"{spec_text}\"\"\"\n\n"
        "Detect language automatically (Romanian if input is Romanian, else English) and return ONLY JSON:\n"
        "{\n"
        '  "lang": "ro" or "en",\n'
        '  "client_name": "Client / Company Name",\n'
        '  "currency": "RON | EUR | USD | GBP",\n'
        '  "tax_rate_percent": 19.0,\n'
        '  "valid_days": 14,\n'
        '  "notes": "Short professional warranty/payment note in same language",\n'
        '  "items": [\n'
        '    {"description": "Clear service/product line", "quantity": 1, "unit_price": 100.0}\n'
        "  ]\n"
        "}"
    )
    if _repo_call_gemini is not None:
        raw = _repo_call_gemini(prompt, json_mode=True, temperature=0.2, module="AI-OPS-QUOTE")
        return _parse_json_dict(raw)

    client = genai.Client(api_key=_get_api_key())
    last_err: Optional[Exception] = None
    for m in _get_model_candidates():
        try:
            r = client.models.generate_content(
                model=m,
                contents=prompt,
                config=types.GenerateContentConfig(temperature=0.2, response_mime_type="application/json"),
            )
            return _parse_json_dict(r.text or "")
        except Exception as e:
            last_err = e
    raise RuntimeError(f"Failed to parse quote specification: {last_err}")


def generate_pdf_quote(
    spec_text: str,
    seller_profile: Optional[Dict[str, str]] = None,
    output_path: Optional[str | Path] = None,
    pre_parsed: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Generates a polished A4 PDF Quote / Estimate with deterministic Python totals and Unicode fonts."""
    data = dict(pre_parsed) if isinstance(pre_parsed, dict) else _parse_quote_spec_with_gemini(spec_text)

    has_ro_chars = any(c in (spec_text or "").lower() for c in "ăâîșț")
    lang = str(data.get("lang") or ("ro" if has_ro_chars else "en")).lower()
    is_ro = lang.startswith("ro")
    quote_no = str(data.get("quote_number") or f"Q-{datetime.now().strftime('%Y%m%d')}-{int(time.time()) % 1000:03d}")
    client_name = str(data.get("client_name") or ("Client Beneficiar" if is_ro else "Valued Client")).strip()
    currency = re.sub(r"[^A-Z]", "", str(data.get("currency") or ("RON" if is_ro else "EUR")).upper())[:3] or "EUR"
    tax_rate = max(0.0, min(50.0, _to_float(data.get("tax_rate_percent"), 0.0)))
    valid_days = max(1, int(_to_float(data.get("valid_days"), 14)))

    seller = seller_profile or {}
    seller_name = str(seller.get("name") or ("Furnizor Servicii" if is_ro else "Professional Services Provider")).strip()
    seller_contact = str(seller.get("email") or seller.get("contact") or "").strip()

    raw_items = data.get("items") if isinstance(data.get("items"), list) else []
    items: List[Dict[str, Any]] = []
    subtotal = 0.0
    for it in raw_items:
        if not isinstance(it, dict):
            continue
        qty = max(0.01, _to_float(it.get("quantity"), 1.0))
        up = _to_float(it.get("unit_price"), 0.0)
        lt = round(qty * up, 2)
        subtotal = round(subtotal + lt, 2)
        items.append(
            {
                "description": str(it.get("description") or "Service").strip()[:95],
                "quantity": qty,
                "unit_price": round(up, 2),
                "line_total": lt,
            }
        )

    tax_amount = round(subtotal * (tax_rate / 100.0), 2)
    grand_total = round(subtotal + tax_amount, 2)

    out_pdf = Path(output_path) if output_path else (OUTPUT_DIR / f"{quote_no.lower()}_{int(time.time())}.pdf")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    f_reg, f_bold = _ensure_unicode_pdf_fonts()
    c = canvas.Canvas(str(out_pdf), pagesize=A4)
    w, h = A4

    # Top dark header banner
    c.setFillColor(colors.HexColor("#0F172A"))
    c.rect(0, h - 98, w, 98, stroke=0, fill=1)

    c.setFillColor(colors.HexColor("#34D399"))
    c.setFont(f_bold, 10)
    badge = "DEVIZ / OFERTĂ COMERCIALĂ" if is_ro else "COMMERCIAL QUOTE / ESTIMATE"
    c.drawString(42, h - 36, _safe_pdf_text(badge, f_bold))

    c.setFillColor(colors.white)
    c.setFont(f_bold, 20)
    c.drawString(42, h - 62, _safe_pdf_text(seller_name[:46], f_bold))
    if seller_contact:
        c.setFont(f_reg, 9.5)
        c.setFillColor(colors.HexColor("#CBD5E1"))
        c.drawString(42, h - 80, _safe_pdf_text(seller_contact[:70], f_reg))

    c.setFillColor(colors.white)
    c.setFont(f_bold, 12)
    c.drawRightString(w - 42, h - 46, _safe_pdf_text(f"#{quote_no}", f_bold))
    c.setFont(f_reg, 9.5)
    issue_dt = datetime.now().strftime("%Y-%m-%d")
    exp_dt = (datetime.now() + timedelta(days=valid_days)).strftime("%Y-%m-%d")
    dt_lbl = f"Data: {issue_dt}  |  Valabil: {exp_dt}" if is_ro else f"Issued: {issue_dt}  |  Valid until: {exp_dt}"
    c.drawRightString(w - 42, h - 66, _safe_pdf_text(dt_lbl, f_reg))

    # Client card
    y = h - 132
    c.setFillColor(colors.HexColor("#F1F5F9"))
    c.roundRect(42, y - 42, w - 84, 52, 6, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#64748B"))
    c.setFont(f_bold, 9)
    c.drawString(56, y - 8, _safe_pdf_text("BENEFICIAR / CLIENT:" if is_ro else "PREPARED FOR:", f_bold))
    c.setFillColor(colors.HexColor("#0F172A"))
    c.setFont(f_bold, 13)
    c.drawString(56, y - 28, _safe_pdf_text(client_name[:68], f_bold))

    # Table header
    y -= 74
    c.setFillColor(colors.HexColor("#1E293B"))
    c.rect(42, y, w - 84, 24, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont(f_bold, 9.5)
    c.drawString(52, y + 8, _safe_pdf_text("Descriere Serviciu / Produs" if is_ro else "Description", f_bold))
    c.drawRightString(w - 210, y + 8, _safe_pdf_text("Cant." if is_ro else "Qty", f_bold))
    c.drawRightString(w - 125, y + 8, _safe_pdf_text("Preț Unitar" if is_ro else "Unit Price", f_bold))
    c.drawRightString(w - 52, y + 8, "Total")

    y -= 24
    c.setFont(f_reg, 10)
    for idx_i, it in enumerate(items[:14]):
        if idx_i % 2 == 1:
            c.setFillColor(colors.HexColor("#F8FAFC"))
            c.rect(42, y, w - 84, 24, stroke=0, fill=1)
        c.setFillColor(colors.HexColor("#0F172A"))
        c.drawString(52, y + 7, _safe_pdf_text(it["description"][:58], f_reg))
        qty_str = f"{it['quantity']:g}"
        c.drawRightString(w - 210, y + 7, qty_str)
        c.drawRightString(w - 125, y + 7, f"{it['unit_price']:,.2f} {currency}")
        c.drawRightString(w - 52, y + 7, f"{it['line_total']:,.2f} {currency}")
        c.setStrokeColor(colors.HexColor("#E2E8F0"))
        c.line(42, y, w - 42, y)
        y -= 24

    # Totals box
    y -= 16
    c.setFont(f_reg, 10.5)
    c.setFillColor(colors.HexColor("#334155"))
    c.drawRightString(w - 145, y, "Subtotal:")
    c.drawRightString(w - 52, y, f"{subtotal:,.2f} {currency}")

    if tax_rate > 0:
        y -= 20
        tax_lbl = f"TVA ({tax_rate:g}%):" if is_ro else f"Tax / VAT ({tax_rate:g}%):"
        c.drawRightString(w - 145, y, _safe_pdf_text(tax_lbl, f_reg))
        c.drawRightString(w - 52, y, f"{tax_amount:,.2f} {currency}")

    y -= 30
    c.setFillColor(colors.HexColor("#0F172A"))
    c.roundRect(w - 265, y - 8, 223, 28, 5, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont(f_bold, 11.5)
    c.drawString(w - 253, y + 2, "TOTAL:")
    c.drawRightString(w - 52, y + 2, f"{grand_total:,.2f} {currency}")

    notes = str(data.get("notes") or "").strip()
    if notes:
        y -= 48
        c.setFillColor(colors.HexColor("#475569"))
        c.setFont(f_bold, 9.5)
        c.drawString(42, y, _safe_pdf_text("Note & Condiții:" if is_ro else "Notes & Terms:", f_bold))
        c.setFont(f_reg, 9.5)
        c.drawString(42, y - 16, _safe_pdf_text(notes[:105], f_reg))

    c.showPage()
    c.save()

    return {
        "pdf_path": str(out_pdf),
        "quote_number": quote_no,
        "client_name": client_name,
        "currency": currency,
        "subtotal": subtotal,
        "tax_amount": tax_amount,
        "grand_total": grand_total,
        "items_count": len(items),
    }
