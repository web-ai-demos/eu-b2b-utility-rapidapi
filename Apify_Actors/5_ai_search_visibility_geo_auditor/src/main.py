# -*- coding: utf-8 -*-
"""Actor #5: AI Search Visibility (GEO), llms.txt & AI Crawler Auditor."""

from __future__ import annotations

import json
import re
from typing import Any, Dict, List
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup

try:
    from .charge_helper import charge_and_check_limit
except ImportError:
    import sys as _sys
    from pathlib import Path as _Path
    _sys.path.insert(0, str(_Path(__file__).resolve().parent))
    from charge_helper import charge_and_check_limit

AI_CRAWLERS = ("gptbot", "oai-searchbot", "chatgpt-user", "perplexitybot", "claudebot", "google-extended")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")


def detect_blocked_ai_bots(robots_txt: str) -> List[str]:
    """Parses robots.txt groups and returns AI crawlers blocked via `Disallow: /`."""
    blocked: List[str] = []
    if not robots_txt:
        return blocked
    current_agents: List[str] = []
    for raw_line in robots_txt.splitlines():
        line = raw_line.split("#", 1)[0].strip()
        if not line or ":" not in line:
            if not line:
                current_agents = []
            continue
        key, val = [p.strip() for p in line.split(":", 1)]
        kl = key.lower()
        vl = val.lower()
        if kl == "user-agent":
            current_agents.append(vl)
        elif kl == "disallow" and vl == "/":
            for ag in current_agents:
                for bot in AI_CRAWLERS:
                    if ag == bot or ag == "*":
                        if bot not in blocked:
                            blocked.append(bot)
    return blocked


def audit_ai_visibility_html(
    url: str,
    html_text: str,
    robots_txt: str = "",
    has_llms_txt: bool = False,
) -> Dict[str, Any]:
    soup = BeautifulSoup(html_text or "", "html.parser")
    dom = urlparse(url).netloc.lower().replace("www.", "")
    title = soup.title.get_text(" ", strip=True)[:120] if soup.title else dom
    meta_desc_tag = soup.find("meta", attrs={"name": re.compile(r"^description$", re.I)})
    meta_desc = (meta_desc_tag.get("content") or "").strip()[:240] if meta_desc_tag else ""
    h1_tag = soup.find("h1")
    h1_text = h1_tag.get_text(" ", strip=True)[:120] if h1_tag else ""
    has_canonical = soup.find("link", attrs={"rel": re.compile(r"canonical", re.I)}) is not None
    has_sitemap = "sitemap:" in (robots_txt or "").lower()

    # Extract JSON-LD Schema.org types
    schema_types: List[str] = []
    for sc in soup.find_all("script", attrs={"type": re.compile(r"ld\+json", re.I)}):
        try:
            data = json.loads((sc.string or sc.get_text() or "").strip())
            q = data if isinstance(data, list) else [data]
            while q:
                cur = q.pop(0)
                if isinstance(cur, dict):
                    if "@graph" in cur and isinstance(cur["@graph"], list):
                        q.extend(cur["@graph"])
                    t = cur.get("@type")
                    if isinstance(t, list):
                        for x in t:
                            if str(x) not in schema_types:
                                schema_types.append(str(x))
                    elif t and str(t) not in schema_types:
                        schema_types.append(str(t))
        except Exception:
            continue

    blocked_bots = detect_blocked_ai_bots(robots_txt)

    # Score AI Search Visibility (0 = invisible, 100 = fully GEO-ready)
    score = 100
    issues: List[str] = []
    if blocked_bots:
        issues.append(f"robots.txt blocks AI search crawlers: {', '.join(blocked_bots)}")
        score -= min(35, 10 + 5 * len(blocked_bots))
    if not has_llms_txt:
        issues.append("Missing /llms.txt machine-readable site summary for LLMs")
        score -= 20
    if not schema_types:
        issues.append("Missing Schema.org JSON-LD (LocalBusiness / Product / FAQPage)")
        score -= 20
    elif not any(t.lower() in ("faqpage", "localbusiness", "product", "organization", "article") for t in schema_types):
        issues.append("Weak Schema.org coverage (add Organization/LocalBusiness & FAQPage)")
        score -= 10
    if not meta_desc:
        issues.append("Missing meta description (reduces AI answer snippet accuracy)")
        score -= 10
    if not h1_text:
        issues.append("Missing primary <h1> heading")
        score -= 10
    if not has_canonical:
        issues.append("Missing canonical link tag")
        score -= 5
    if not has_sitemap:
        issues.append("No Sitemap directive in robots.txt")
        score -= 5

    score = max(0, min(100, score))

    # Build key internal links for generated llms.txt
    nav_links: List[str] = []
    for a in soup.find_all("a", href=True):
        txt = " ".join(a.get_text(" ", strip=True).split())
        href = urljoin(url, a["href"].strip())
        if len(txt) < 3 or len(txt) > 55:
            continue
        if urlparse(href).netloc.lower().replace("www.", "") == dom and href != url:
            entry = f"- [{txt}]({href})"
            if entry not in nav_links:
                nav_links.append(entry)
            if len(nav_links) >= 8:
                break

    llms_lines = [
        f"# {h1_text or title}",
        "",
        f"> {meta_desc or f'Official website for {dom}.'}",
        "",
        "## Core Pages",
        f"- [Homepage]({url})",
        *nav_links,
    ]
    generated_llms_txt = "\n".join(llms_lines)

    emails = []
    for e in EMAIL_RE.findall(html_text or ""):
        el = e.lower().strip(".,;:")
        if el.endswith((".png", ".jpg", ".svg", ".webp")) or any(b in el for b in ("wixpress", "sentry", "example.com")):
            continue
        if el not in emails:
            emails.append(el)

    return {
        "url": url,
        "domain": dom,
        "ai_visibility_score": score,
        "has_llms_txt": has_llms_txt,
        "blocked_ai_bots": blocked_bots,
        "schema_types": schema_types,
        "has_meta_description": bool(meta_desc),
        "has_sitemap_in_robots": has_sitemap,
        "b2b_emails": emails[:8],
        "issues": issues,
        "generated_llms_txt": generated_llms_txt,
    }


async def main() -> None:
    import httpx
    from apify import Actor

    async with Actor:
        inp = await Actor.get_input() or {}
        raw_urls = inp.get("urls") or []
        urls = [u["url"] if isinstance(u, dict) else str(u) for u in raw_urls][:500]
        timeout_secs = max(3, min(30, int(inp.get("timeoutSecs") or 12)))

        headers = {"User-Agent": "Mozilla/5.0 (compatible; AISearchVisibilityAuditor/1.0)"}
        async with httpx.AsyncClient(timeout=timeout_secs, verify=False, follow_redirects=True, headers=headers) as client:
            for raw_u in urls:
                u = raw_u.strip()
                if not re.match(r"^https?://", u, re.I):
                    u = "https://" + u
                parsed = urlparse(u)
                origin = f"{parsed.scheme}://{parsed.netloc}"
                html_txt, robots_txt, has_llms = "", "", False
                final_u = u
                try:
                    r_home = await client.get(u)
                    final_u = str(r_home.url)
                    html_txt = r_home.text
                except Exception:
                    pass
                try:
                    r_rob = await client.get(f"{origin}/robots.txt")
                    if r_rob.status_code == 200:
                        robots_txt = r_rob.text
                except Exception:
                    pass
                try:
                    r_llms = await client.get(f"{origin}/llms.txt")
                    if r_llms.status_code == 200 and len(r_llms.text.strip()) >= 20 and "<html" not in r_llms.text[:200].lower():
                        has_llms = True
                except Exception:
                    pass

                rec = audit_ai_visibility_html(final_u, html_txt, robots_txt=robots_txt, has_llms_txt=has_llms)
                await Actor.push_data(rec)
                if await charge_and_check_limit(Actor, "geo-audited", count=1):
                    Actor.log.info("Pay-Per-Event spend cap reached — stopping gracefully.")
                    break
