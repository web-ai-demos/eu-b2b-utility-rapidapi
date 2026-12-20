# -*- coding: utf-8 -*-
"""Actor #4: EU Accessibility (EAA), GDPR Cookie & Impressum Compliance Auditor."""

from __future__ import annotations

import re
from typing import Any, Dict, List
from urllib.parse import urlparse

from bs4 import BeautifulSoup

try:
    from .charge_helper import charge_and_check_limit
except ImportError:
    import sys as _sys
    from pathlib import Path as _Path
    _sys.path.insert(0, str(_Path(__file__).resolve().parent))
    from charge_helper import charge_and_check_limit

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
CMP_SIGNATURES = (
    "cookiebot", "onetrust", "usercentrics", "complianz", "borlabs",
    "cookieyes", "iubenda", "didomi", "quantcast", "trustarc",
    "cookie-consent", "cookieconsent", "gdpr-cookie", "cc-window", "tarteaucitron",
)
PRIVACY_HINTS = ("privacy", "datenschutz", "confidentialitate", "confidentialite", "privacidad", "gdpr", "rgpd")
LEGAL_HINTS = ("impressum", "mentions-legales", "mentions légales", "legal-notice", "legal notice", "aviso-legal", "termeni", "anpc")


def audit_eu_compliance_html(url: str, html_text: str, is_https: bool = True) -> Dict[str, Any]:
    soup = BeautifulSoup(html_text or "", "html.parser")
    html_low = (html_text or "").lower()

    html_tag = soup.find("html")
    has_html_lang = bool(html_tag and (html_tag.get("lang") or "").strip())
    has_main_landmark = bool(soup.find("main") or soup.find(attrs={"role": "main"}))

    imgs = soup.find_all("img")
    images_missing_alt = sum(1 for im in imgs if im.get("alt") is None)

    label_fors = {lb.get("for") for lb in soup.find_all("label") if lb.get("for")}
    inputs_missing_label = 0
    for inp in soup.find_all(["input", "select", "textarea"]):
        itype = (inp.get("type") or "text").lower()
        if itype in ("hidden", "submit", "button", "reset"):
            continue
        has_lbl = (
            (inp.get("id") in label_fors)
            or bool(inp.get("aria-label") or inp.get("aria-labelledby"))
            or (inp.find_parent("label") is not None)
        )
        if not has_lbl:
            inputs_missing_label += 1

    has_cookie_consent = any(sig in html_low for sig in CMP_SIGNATURES)

    links_blob = " ".join(
        f"{a.get('href', '')} {a.get_text(' ', strip=True)}" for a in soup.find_all("a", href=True)
    ).lower()
    has_privacy_policy = any(h in links_blob for h in PRIVACY_HINTS)
    has_impressum_or_legal = any(h in links_blob for h in LEGAL_HINTS)

    issues: List[str] = []
    risk = 0
    if not is_https:
        issues.append("Missing HTTPS encryption (GDPR Art. 32 technical safeguard gap)")
        risk += 20
    if not has_cookie_consent:
        issues.append("No detectable GDPR Cookie Consent banner / CMP")
        risk += 20
    if not has_privacy_policy:
        issues.append("Missing visible Privacy Policy / Datenschutzerklärung link")
        risk += 20
    if not has_impressum_or_legal:
        issues.append("Missing Impressum / EU Legal Notice link")
        risk += 15
    if not has_html_lang:
        issues.append("EAA / WCAG 3.1.1 failure: missing <html lang> attribute")
        risk += 10
    if not has_main_landmark:
        issues.append("EAA / WCAG landmark gap: missing <main> landmark")
        risk += 5
    if images_missing_alt > 0:
        issues.append(f"EAA / WCAG 1.1.1 failure: {images_missing_alt} image(s) missing alt attribute")
        risk += min(15, 5 + images_missing_alt * 2)
    if inputs_missing_label > 0:
        issues.append(f"EAA / WCAG 3.3.2 failure: {inputs_missing_label} form input(s) missing accessible label")
        risk += min(15, 5 + inputs_missing_label * 3)

    risk = min(100, risk)

    emails = []
    for e in EMAIL_RE.findall(html_text or ""):
        el = e.lower().strip(".,;:")
        if el.endswith((".png", ".jpg", ".svg", ".webp")) or any(b in el for b in ("wixpress", "sentry", "example.com")):
            continue
        if el not in emails:
            emails.append(el)

    return {
        "url": url,
        "domain": urlparse(url).netloc.lower().replace("www.", ""),
        "is_https": is_https,
        "has_html_lang": has_html_lang,
        "has_main_landmark": has_main_landmark,
        "images_missing_alt": images_missing_alt,
        "inputs_missing_label": inputs_missing_label,
        "has_cookie_consent": has_cookie_consent,
        "has_privacy_policy": has_privacy_policy,
        "has_impressum_or_legal": has_impressum_or_legal,
        "compliance_risk_score": risk,
        "b2b_emails": emails[:8],
        "issues": issues,
    }


async def main() -> None:
    import httpx
    from apify import Actor

    async with Actor:
        inp = await Actor.get_input() or {}
        raw_urls = inp.get("urls") or []
        urls = [u["url"] if isinstance(u, dict) else str(u) for u in raw_urls][:500]
        timeout_secs = max(3, min(30, int(inp.get("timeoutSecs") or 12)))

        headers = {"User-Agent": "Mozilla/5.0 (compatible; EUComplianceAuditor/1.0)"}
        async with httpx.AsyncClient(timeout=timeout_secs, verify=False, follow_redirects=True, headers=headers) as client:
            for raw_u in urls:
                u = raw_u.strip()
                if not re.match(r"^https?://", u, re.I):
                    u = "https://" + u
                try:
                    resp = await client.get(u)
                    final_u = str(resp.url)
                    rec = audit_eu_compliance_html(final_u, resp.text, is_https=final_u.lower().startswith("https://"))
                except Exception as err:
                    rec = {
                        "url": u,
                        "domain": urlparse(u).netloc.lower().replace("www.", ""),
                        "is_https": False,
                        "has_html_lang": False,
                        "has_main_landmark": False,
                        "images_missing_alt": 0,
                        "inputs_missing_label": 0,
                        "has_cookie_consent": False,
                        "has_privacy_policy": False,
                        "has_impressum_or_legal": False,
                        "compliance_risk_score": 90,
                        "b2b_emails": [],
                        "issues": [f"Unreachable or broken SSL: {str(err)[:120]}"],
                    }
                await Actor.push_data(rec)
                if await charge_and_check_limit(Actor, "site-audited", count=1):
                    Actor.log.info("Pay-Per-Event spend cap reached — stopping gracefully.")
                    break
