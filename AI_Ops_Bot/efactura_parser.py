# -*- coding: utf-8 -*-
"""
AI_Ops_Bot/efactura_parser.py
100% Pure-Python Romanian ANAF e-Factura (UBL 2.1 XML / SPV ZIP) Parser + A4 PDF Renderer.
Zero LLM API cost; handles both standalone .xml files and ANAF SPV .zip archives
(skipping semnatura_*.xml automatically) and returns the same normalized dict schema
accepted by `export_invoices_to_excel`.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional
from xml.etree import ElementTree as ET

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

from AI_Ops_Bot.ops_engine import (
    _ensure_unicode_pdf_fonts,
    _safe_pdf_text,
    _to_float,
    reconcile_invoice_dict,
)


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _find_child(parent: Optional[ET.Element], name: str) -> Optional[ET.Element]:
    if parent is None:
        return None
    for ch in parent:
        if _local(ch.tag) == name:
            return ch
    return None


def _find_children(parent: Optional[ET.Element], name: str) -> List[ET.Element]:
    if parent is None:
        return []
    return [ch for ch in parent if _local(ch.tag) == name]


def _find_text(parent: Optional[ET.Element], path: str, default: str = "") -> str:
    cur = parent
    for seg in path.split("/"):
        cur = _find_child(cur, seg)
        if cur is None:
            return default
    return (cur.text or "").strip() or default


def _extract_xml_from_bytes(raw_bytes: bytes, filename: str = "") -> bytes:
    if raw_bytes[:2] == b"PK" or (filename or "").lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            xml_names = [n for n in zf.namelist() if n.lower().endswith(".xml")]
            # ANAF SPV archives include semnatura_*.xml alongside the actual UBL invoice XML
            candidates = [n for n in xml_names if "semnatura" not in n.lower()]
            ordered = candidates + [n for n in xml_names if n not in candidates]
            for name in ordered:
                data = zf.read(name)
                if b"Invoice" in data or b"CreditNote" in data:
                    return data
            if ordered:
                return zf.read(ordered[0])
        raise ValueError("Arhiva ZIP nu conține niciun fișier XML e-Factura valid.")
    return raw_bytes


def parse_efactura_bytes(raw_bytes: bytes, filename: str = "") -> Dict[str, Any]:
    """Parses a Romanian ANAF e-Factura UBL 2.1 XML or SPV .zip into a normalized accounting dict."""
    xml_bytes = _extract_xml_from_bytes(raw_bytes, filename=filename)
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise ValueError(f"Fișier XML invalid: {exc}") from exc

    root_name = _local(root.tag)
    if root_name not in ("Invoice", "CreditNote"):
        raise ValueError(f"XML-ul nu este o factură UBL 2.1 (rădăcină: {root_name}).")

    inv_id = _find_text(root, "ID", "N/A")
    issue_date = _find_text(root, "IssueDate")
    due_date = _find_text(root, "DueDate")
    currency = _find_text(root, "DocumentCurrencyCode", "RON")

    sup_party = _find_child(_find_child(root, "AccountingSupplierParty"), "Party")
    sup_name = (
        _find_text(sup_party, "PartyLegalEntity/RegistrationName")
        or _find_text(sup_party, "PartyName/Name")
        or "Furnizor Necunoscut"
    )
    sup_tax = _find_text(sup_party, "PartyTaxScheme/CompanyID") or _find_text(sup_party, "PartyLegalEntity/CompanyID")
    sup_addr_parts = [
        _find_text(sup_party, "PostalAddress/StreetName"),
        _find_text(sup_party, "PostalAddress/CityName"),
        _find_text(sup_party, "PostalAddress/CountrySubentity"),
    ]
    sup_address = ", ".join(p for p in sup_addr_parts if p)

    cust_party = _find_child(_find_child(root, "AccountingCustomerParty"), "Party")
    cust_name = (
        _find_text(cust_party, "PartyLegalEntity/RegistrationName")
        or _find_text(cust_party, "PartyName/Name")
        or ""
    )
    cust_tax = _find_text(cust_party, "PartyTaxScheme/CompanyID") or _find_text(cust_party, "PartyLegalEntity/CompanyID")
    cust_addr_parts = [
        _find_text(cust_party, "PostalAddress/StreetName"),
        _find_text(cust_party, "PostalAddress/CityName"),
    ]
    cust_address = ", ".join(p for p in cust_addr_parts if p)

    iban = _find_text(root, "PaymentMeans/PayeeFinancialAccount/ID")

    tax_amount = _to_float(_find_text(root, "TaxTotal/TaxAmount"), 0.0)
    subtotal_xml = _to_float(_find_text(root, "LegalMonetaryTotal/TaxExclusiveAmount"), 0.0)
    payable_xml = _to_float(
        _find_text(root, "LegalMonetaryTotal/PayableAmount")
        or _find_text(root, "LegalMonetaryTotal/TaxInclusiveAmount"),
        0.0,
    )

    line_tag = "CreditNoteLine" if root_name == "CreditNote" else "InvoiceLine"
    qty_tag = "CreditedQuantity" if root_name == "CreditNote" else "InvoicedQuantity"

    line_items: List[Dict[str, Any]] = []
    for ln in _find_children(root, line_tag):
        item_name = _find_text(ln, "Item/Name") or _find_text(ln, "Item/Description") or "Articol"
        qty_el = _find_child(ln, qty_tag)
        qty = _to_float(qty_el.text if qty_el is not None else "1", 1.0)
        unit_price = _to_float(_find_text(ln, "Price/PriceAmount"), 0.0)
        line_ext = _to_float(_find_text(ln, "LineExtensionAmount"), 0.0)
        if unit_price == 0.0 and qty > 0 and line_ext > 0:
            unit_price = round(line_ext / qty, 4)
        line_items.append(
            {
                "description": item_name,
                "quantity": qty,
                "unit_price": unit_price,
                "line_total": line_ext if line_ext > 0 else round(qty * unit_price, 2),
            }
        )

    rec = reconcile_invoice_dict(
        {
            "document_type": "INVOICE",
            "invoice_number": inv_id,
            "issue_date": issue_date,
            "vendor_name": sup_name,
            "vendor_tax_id": sup_tax,
            "buyer_name": cust_name,
            "currency": currency,
            "category": "e-Factura ANAF",
            "line_items": line_items,
            "subtotal": subtotal_xml,
            "tax_amount": tax_amount,
            "grand_total": payable_xml,
        }
    )
    rec["due_date"] = due_date
    rec["supplier_address"] = sup_address
    rec["buyer_tax_id"] = cust_tax
    rec["buyer_address"] = cust_address
    rec["supplier_iban"] = iban
    rec["source_format"] = "EFACTURA_UBL_2_1"
    return rec


def render_efactura_pdf(rec: Dict[str, Any], output_path: str | Path) -> Path:
    """Renders a clean, print-ready A4 Romanian invoice PDF from a parsed e-Factura record."""
    out_pdf = Path(output_path)
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    f_reg, f_bold = _ensure_unicode_pdf_fonts()
    c = canvas.Canvas(str(out_pdf), pagesize=A4)
    w, h = A4

    # Header bar
    c.setFillColor(colors.HexColor("#0F172A"))
    c.rect(0, h - 86, w, 86, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#34D399"))
    c.setFont(f_bold, 10)
    c.drawString(40, h - 30, _safe_pdf_text("RO e-FACTURA (UBL 2.1) — VERSIUNE PRINTABILĂ PDF", f_bold))
    c.setFillColor(colors.white)
    c.setFont(f_bold, 18)
    c.drawString(40, h - 56, _safe_pdf_text(f"FACTURA #{rec.get('invoice_number', 'N/A')}", f_bold))

    c.setFont(f_reg, 9.5)
    c.drawRightString(w - 40, h - 36, _safe_pdf_text(f"Data emiterii: {rec.get('issue_date', '')}", f_reg))
    if rec.get("due_date"):
        c.drawRightString(w - 40, h - 54, _safe_pdf_text(f"Scadență: {rec.get('due_date')}", f_reg))
    c.drawRightString(w - 40, h - 72, _safe_pdf_text(f"Monedă: {rec.get('currency', 'RON')}", f_reg))

    # Supplier & Buyer two-column cards
    y = h - 110
    card_w = (w - 96) / 2
    for idx, (label, name, tax_id, addr, extra) in enumerate(
        [
            (
                "FURNIZOR",
                rec.get("vendor_name", ""),
                rec.get("vendor_tax_id", ""),
                rec.get("supplier_address", ""),
                f"IBAN: {rec.get('supplier_iban')}" if rec.get("supplier_iban") else "",
            ),
            (
                "CLIENT / BENEFICIAR",
                rec.get("buyer_name", ""),
                rec.get("buyer_tax_id", ""),
                rec.get("buyer_address", ""),
                "",
            ),
        ]
    ):
        x0 = 40 + idx * (card_w + 16)
        c.setFillColor(colors.HexColor("#F8FAFC"))
        c.setStrokeColor(colors.HexColor("#CBD5E1"))
        c.roundRect(x0, y - 76, card_w, 86, 6, stroke=1, fill=1)
        c.setFillColor(colors.HexColor("#64748B"))
        c.setFont(f_bold, 8.5)
        c.drawString(x0 + 12, y - 4, _safe_pdf_text(label, f_bold))
        c.setFillColor(colors.HexColor("#0F172A"))
        c.setFont(f_bold, 10.5)
        c.drawString(x0 + 12, y - 20, _safe_pdf_text(str(name)[:36], f_bold))
        c.setFont(f_reg, 8.8)
        c.setFillColor(colors.HexColor("#334155"))
        if tax_id:
            c.drawString(x0 + 12, y - 35, _safe_pdf_text(f"CUI / CIF: {tax_id}", f_reg))
        if addr:
            c.drawString(x0 + 12, y - 49, _safe_pdf_text(str(addr)[:44], f_reg))
        if extra:
            c.drawString(x0 + 12, y - 64, _safe_pdf_text(extra[:44], f_reg))

    # Items table
    y -= 108
    c.setFillColor(colors.HexColor("#1E293B"))
    c.rect(40, y, w - 80, 22, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont(f_bold, 9)
    c.drawString(48, y + 7, _safe_pdf_text("Denumire produs / serviciu", f_bold))
    c.drawRightString(w - 205, y + 7, "Cant.")
    c.drawRightString(w - 125, y + 7, _safe_pdf_text("Preț Unitar", f_bold))
    c.drawRightString(w - 48, y + 7, "Valoare Netă")

    y -= 22
    cur = rec.get("currency", "RON")
    c.setFont(f_reg, 9.2)
    for i, it in enumerate((rec.get("line_items") or [])[:18]):
        if i % 2 == 1:
            c.setFillColor(colors.HexColor("#F8FAFC"))
            c.rect(40, y, w - 80, 22, stroke=0, fill=1)
        c.setFillColor(colors.HexColor("#0F172A"))
        c.drawString(48, y + 6, _safe_pdf_text(str(it.get("description", ""))[:54], f_reg))
        c.drawRightString(w - 205, y + 6, f"{float(it.get('quantity', 1)):g}")
        c.drawRightString(w - 125, y + 6, f"{float(it.get('unit_price', 0)):,.2f} {cur}")
        c.drawRightString(w - 48, y + 6, f"{float(it.get('line_total', 0)):,.2f} {cur}")
        c.setStrokeColor(colors.HexColor("#E2E8F0"))
        c.line(40, y, w - 40, y)
        y -= 22

    # Totals summary
    y -= 18
    c.setFont(f_reg, 10)
    c.setFillColor(colors.HexColor("#334155"))
    c.drawRightString(w - 145, y, _safe_pdf_text("Total fără TVA:", f_reg))
    c.drawRightString(w - 48, y, f"{float(rec.get('subtotal', 0)):,.2f} {cur}")
    y -= 18
    c.drawRightString(w - 145, y, "Total TVA:")
    c.drawRightString(w - 48, y, f"{float(rec.get('tax_amount', 0)):,.2f} {cur}")
    y -= 28
    c.setFillColor(colors.HexColor("#0F172A"))
    c.roundRect(w - 260, y - 7, 220, 26, 5, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont(f_bold, 11)
    c.drawString(w - 248, y + 2, _safe_pdf_text("TOTAL DE PLATĂ:", f_bold))
    c.drawRightString(w - 48, y + 2, f"{float(rec.get('grand_total', 0)):,.2f} {cur}")

    c.showPage()
    c.save()
    return out_pdf
