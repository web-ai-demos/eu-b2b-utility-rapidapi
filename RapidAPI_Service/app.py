# -*- coding: utf-8 -*-
"""
RapidAPI_Service/app.py
Production FastAPI Micro-API exposing 3 zero-support B2B endpoints for RapidAPI Hub:
  1. POST /v1/efactura/parse        -> RO ANAF UBL 2.1 XML -> Normalized JSON Invoice
  2. POST /v1/audit/eu-compliance   -> EU EAA Accessibility + GDPR Cookie + Impressum Auditor
  3. POST /v1/audit/ai-visibility   -> 2026 GEO / llms.txt & AI-Crawler Visibility Auditor

Free cloud deploy ready (`Dockerfile` + `render.yaml`). Protects access with optional
`RAPIDAPI_PROXY_SECRET` env var matching RapidAPI's `X-RapidAPI-Proxy-Secret` header.
"""

from __future__ import annotations

import importlib.util
import os
import re
from pathlib import Path
from typing import Any, Dict, Optional
from urllib.parse import urlparse

import requests

try:
    from pydantic import BaseModel

    class EFacturaReq(BaseModel):
        xml: str

    class UrlAuditReq(BaseModel):
        url: str
        html: Optional[str] = None
except ImportError:
    EFacturaReq = Any  # type: ignore[misc,assignment]
    UrlAuditReq = Any  # type: ignore[misc,assignment]

ROOT_DIR = Path(__file__).resolve().parent.parent


def _load_helper(mod_name: str, rel_path: str):
    fp = ROOT_DIR / rel_path
    spec = importlib.util.spec_from_file_location(mod_name, str(fp))
    mod = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    spec.loader.exec_module(mod)
    return mod


def verify_rapidapi_secret(provided_secret: Optional[str], expected_secret: Optional[str] = None) -> bool:
    exp = (expected_secret if expected_secret is not None else os.getenv("RAPIDAPI_PROXY_SECRET", "")).strip()
    if not exp:
        return True
    return (provided_secret or "").strip() == exp


def handle_efactura_parse(xml_content: str) -> Dict[str, Any]:
    if not (xml_content or "").strip():
        raise ValueError("Field 'xml' is required and must contain UBL 2.1 XML.")
    import sys
    if str(ROOT_DIR) not in sys.path:
        sys.path.insert(0, str(ROOT_DIR))
    from AI_Ops_Bot.efactura_parser import parse_efactura_bytes

    return parse_efactura_bytes(xml_content.encode("utf-8"), filename="invoice.xml")


def handle_eu_compliance_audit(url: str, html_override: Optional[str] = None) -> Dict[str, Any]:
    mod = _load_helper("rapid_actor4", "Apify_Actors/4_eu_eaa_gdpr_compliance_auditor/src/main.py")
    norm_u = url.strip()
    if not re.match(r"^https?://", norm_u, re.I):
        norm_u = "https://" + norm_u
    if html_override is not None:
        return mod.audit_eu_compliance_html(norm_u, html_override, is_https=norm_u.lower().startswith("https://"))
    resp = requests.get(norm_u, timeout=12, headers={"User-Agent": "Mozilla/5.0 (compatible; EUComplianceAPI/1.0)"})
    final_u = str(resp.url)
    return mod.audit_eu_compliance_html(final_u, resp.text, is_https=final_u.lower().startswith("https://"))


def handle_ai_visibility_audit(
    url: str,
    html_override: Optional[str] = None,
    robots_override: Optional[str] = None,
    has_llms_override: Optional[bool] = None,
) -> Dict[str, Any]:
    mod = _load_helper("rapid_actor5", "Apify_Actors/5_ai_search_visibility_geo_auditor/src/main.py")
    norm_u = url.strip()
    if not re.match(r"^https?://", norm_u, re.I):
        norm_u = "https://" + norm_u
    if html_override is not None:
        return mod.audit_ai_visibility_html(
            norm_u,
            html_override,
            robots_txt=robots_override or "",
            has_llms_txt=bool(has_llms_override),
        )
    parsed = urlparse(norm_u)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    hdrs = {"User-Agent": "Mozilla/5.0 (compatible; AISearchVisibilityAPI/1.0)"}
    r_home = requests.get(norm_u, timeout=12, headers=hdrs)
    robots_txt, has_llms = "", False
    try:
        r_rob = requests.get(f"{origin}/robots.txt", timeout=8, headers=hdrs)
        if r_rob.status_code == 200:
            robots_txt = r_rob.text
    except Exception:
        pass
    try:
        r_llms = requests.get(f"{origin}/llms.txt", timeout=8, headers=hdrs)
        if r_llms.status_code == 200 and len(r_llms.text.strip()) >= 20 and "<html" not in r_llms.text[:200].lower():
            has_llms = True
    except Exception:
        pass
    return mod.audit_ai_visibility_html(str(r_home.url), r_home.text, robots_txt=robots_txt, has_llms_txt=has_llms)


def create_fastapi_app():
    from fastapi import FastAPI, Header, HTTPException

    app = FastAPI(
        title="EU Compliance, AI Search (GEO) & e-Factura Utility API",
        version="1.0.0",
        description="Deterministic B2B API for EU Accessibility (EAA)/GDPR auditing, ChatGPT/Perplexity llms.txt GEO scoring, and Romanian ANAF UBL 2.1 e-Factura XML parsing.",
    )

    def _guard(x_rapidapi_proxy_secret: Optional[str]) -> None:
        if not verify_rapidapi_secret(x_rapidapi_proxy_secret):
            raise HTTPException(status_code=403, detail="Invalid X-RapidAPI-Proxy-Secret")

    @app.get("/health")
    def health():
        return {"status": "ok", "service": "eu-b2b-utility-api"}

    @app.post("/v1/efactura/parse")
    def api_efactura(req: EFacturaReq, x_rapidapi_proxy_secret: Optional[str] = Header(default=None)):
        _guard(x_rapidapi_proxy_secret)
        try:
            return handle_efactura_parse(req.xml)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc))

    @app.post("/v1/audit/eu-compliance")
    def api_eu_compliance(req: UrlAuditReq, x_rapidapi_proxy_secret: Optional[str] = Header(default=None)):
        _guard(x_rapidapi_proxy_secret)
        try:
            return handle_eu_compliance_audit(req.url, html_override=req.html)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc))

    @app.post("/v1/audit/ai-visibility")
    def api_ai_visibility(req: UrlAuditReq, x_rapidapi_proxy_secret: Optional[str] = Header(default=None)):
        _guard(x_rapidapi_proxy_secret)
        try:
            return handle_ai_visibility_audit(req.url, html_override=req.html)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc))

    return app


try:
    app = create_fastapi_app()
except ImportError:
    app = None
