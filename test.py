from __future__ import annotations

import asyncio
import argparse
import re
from datetime import datetime
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import pandas as pd
from playwright.async_api import Browser, Page, TimeoutError, async_playwright


@dataclass
class Config:
    # Advanced-search URL with filters already applied
    start_url: str = "https://guidestarindia.org/search?AdvancedSearch=%7B%22state%22%3A%22Delhi%20%28NCT%29%22%7D&advancedSearchMiniTab=%7B%22State%22%3Atrue%7D"
    output_file: str = "guidestar_scraped_data.xlsx"
    headless: bool = False
    timeout_ms: int = 35000
    max_retries: int = 1
    open_hard_retries: int = 1
    page_read_retries: int = 3
    fast_skip_on_miss: bool = False
    next_page_retries: int = 3
    max_pages: int | None = None
    start_page: int = 1
    end_page: int | None = None
    resume_from_output: bool = True
    wait_between_cards: float = 0.0
    debug: bool = False


OUTPUT_COLUMNS = [
    "gsn",
    "organisation name",
    "registered_as",
    "city/Area",
    "head of organisation",
    "role",
    "phone no.",
    "email",
    "website",
    "facebook",
    "instagram",
    "linkedin",
    "contact source",
    "status",
]


def row_status(row: dict[str, str]) -> str:
    must_have = ["organisation name", "registered_as", "city/Area", "phone no.", "email", "website"]
    filled = sum(1 for k in must_have if clean_text(str(row.get(k, ""))))
    if filled >= 5:
        return "complete"
    if filled >= 2:
        return "partial"
    return "minimal"


def gsn_from_source(value: str) -> str:
    m = re.search(r"GSN[-/]?(\d+)", clean_text(value), flags=re.IGNORECASE)
    return m.group(1) if m else ""


def merge_rows_by_gsn(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    # Keep one best row per GSN and fill blanks from other duplicates.
    by_gsn: dict[str, dict[str, str]] = {}
    ordered_no_gsn: list[dict[str, str]] = []
    for row in rows:
        gsn = clean_text(str(row.get("gsn", ""))) or gsn_from_source(str(row.get("contact source", "")))
        if not gsn:
            ordered_no_gsn.append(row)
            continue
        if gsn not in by_gsn:
            by_gsn[gsn] = dict(row)
            continue
        cur = by_gsn[gsn]
        for col in OUTPUT_COLUMNS:
            old_v = clean_text(str(cur.get(col, "")))
            new_v = clean_text(str(row.get(col, "")))
            if not old_v and new_v:
                cur[col] = new_v
        cur["status"] = row_status(cur)
        by_gsn[gsn] = cur
    merged = list(by_gsn.values()) + ordered_no_gsn
    for r in merged:
        r["status"] = row_status(r)
    return merged


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", (value or "")).strip()


def norm_key(s: str) -> str:
    return clean_text(s).lower().strip(":")


def norm_phone(s: str) -> str:
    return clean_text(s).strip(" .,-")


def looks_like_placeholder(value: str) -> bool:
    v = clean_text(value).lower()
    if not v:
        return True
    bad_tokens = {
        "programm",
        "program",
        "/search",
        "search",
        "na",
        "n/a",
        "not available",
        "none",
        "-",
    }
    return v in bad_tokens


def valid_email(value: str) -> str:
    v = clean_text(value)
    if looks_like_placeholder(v):
        return ""
    return v if re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", v) else ""


def valid_phone(value: str) -> str:
    v = norm_phone(value)
    if looks_like_placeholder(v):
        return ""
    # Reject date-like values mistakenly captured as phone numbers.
    if re.fullmatch(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}", v):
        return ""
    if re.fullmatch(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", v):
        return ""
    digits = re.sub(r"\D", "", v)
    return v if len(digits) >= 8 else ""


def valid_url(value: str) -> str:
    v = clean_text(value)
    if looks_like_placeholder(v):
        return ""
    if v.startswith("//"):
        v = "https:" + v
    if re.match(r"^www\.", v, flags=re.IGNORECASE):
        v = "https://" + v
    if not re.match(r"^https?://", v, flags=re.IGNORECASE):
        if re.match(r"^[A-Za-z0-9][A-Za-z0-9.-]*\.[A-Za-z]{2,}([/?#].*)?$", v):
            v = "https://" + v
        else:
            return ""
    return v


def valid_text(value: str) -> str:
    v = clean_text(value)
    return "" if looks_like_placeholder(v) else v


def sanitize_role(value: str) -> str:
    v = clean_text(value)
    low = v.lower()
    bad = {"summary", "programmes & results", "governance", "financials", "operations", "get involved"}
    if low in bad:
        return ""
    # Discard menu/text bleed that often lands in role by mistake.
    if any(tok in low for tok in ["programmes", "results", "governance", "financials", "operations", "get involved", "compensation per month"]):
        return ""
    # Keep compact designation-like values only.
    if len(v) > 80:
        return ""
    return v


def normalize_registered_as(value: str) -> str:
    v = clean_text(value)
    if not v:
        return ""
    low = v.lower()
    if "society" in low:
        return "Society"
    if "trust" in low:
        return "Trust"
    if "section 8" in low or "section-8" in low:
        return "Section 8 Company"
    if "company" in low:
        return "Company"
    if "ngo" in low:
        return "NGO"
    if "foundation" in low:
        return "Foundation"
    if "association" in low:
        return "Association"
    return v if len(v) <= 40 else ""


def normalize_city_area(value: str) -> str:
    v = clean_text(value)
    if not v:
        return ""
    lv = v.lower()
    if any(tok in lv for tok in ["programmes", "results", "governance", "financials", "operations", "compensation"]):
        return ""
    # Keep direct city-like values as-is.
    if len(v) <= 40 and "," not in v and not re.search(r"\d{6}", v):
        return v

    # Split composite strings and pick the most city-like token.
    parts = [clean_text(p) for p in re.split(r"[,/|]", v) if clean_text(p)]
    stop = {
        "india",
        "address",
        "registered address",
        "correspondence address",
        "state",
        "district",
        "village",
        "taluka",
        "talukha",
        "town",
        "city",
    }
    candidates: list[str] = []
    for p in parts:
        pl = p.lower()
        if pl in stop:
            continue
        if re.search(r"\d{6}", p):
            continue
        if re.search(r"\b\d+\b", p) and len(p) > 18:
            continue
        if any(ch.isalpha() for ch in p):
            candidates.append(p)

    # Prefer "New Delhi", "Delhi", etc. when present.
    priority = ["new delhi", "delhi", "mumbai", "bengaluru", "bangalore", "kolkata", "chennai", "hyderabad", "pune"]
    for key in priority:
        for c in candidates:
            if key in c.lower():
                return c

    if candidates:
        # Choose shortest meaningful token to avoid full address leakage.
        candidates.sort(key=lambda x: (len(x), x))
        return candidates[0]
    return v


def city_from_address(address: str) -> str:
    """Infer city from full address when city field is missing."""
    a = clean_text(address)
    if not a:
        return ""
    low = a.lower()
    # Priority city hits first.
    for c in ["new delhi", "delhi", "mumbai", "bengaluru", "bangalore", "kolkata", "chennai", "hyderabad", "pune", "gurugram", "gurgaon", "noida", "faridabad"]:
        if c in low:
            return c.title() if c != "new delhi" else "New Delhi"

    parts = [clean_text(p) for p in re.split(r"[,/|]", a) if clean_text(p)]
    stop = {"india", "address", "registered address", "correspondence address", "state", "district", "village", "taluka", "town", "city"}
    for p in parts:
        pl = p.lower()
        if pl in stop:
            continue
        if re.search(r"\d{6}", p):
            continue
        if any(ch.isalpha() for ch in p) and len(p) <= 30:
            return p
    return ""


def normalize_obfuscated_email(value: str) -> str:
    v = clean_text(value)
    if not v:
        return ""
    # Handles patterns like: kmurty73(at)gmail[dot]com
    v = re.sub(r"\(at\)|\[at\]|\sat\s", "@", v, flags=re.IGNORECASE)
    v = re.sub(r"\(dot\)|\[dot\]|\sdot\s", ".", v, flags=re.IGNORECASE)
    v = v.replace("{at}", "@").replace("{dot}", ".")
    v = re.sub(r"\s*@\s*", "@", v)
    v = re.sub(r"\s*\.\s*", ".", v)
    return clean_text(v)


def extract_first_email_from_text(text: str) -> str:
    if not text:
        return ""
    m = re.search(r"[A-Za-z0-9._%+-]+\s*(?:@|\(at\)|\[at\]|\{at\}|\sat\s)\s*[A-Za-z0-9.-]+\s*(?:\.|\(dot\)|\[dot\]|\{dot\}|\sdot\s)\s*[A-Za-z]{2,}", text, flags=re.IGNORECASE)
    if not m:
        return ""
    return normalize_obfuscated_email(m.group(0))


def extract_field_from_body_lines(body: str, label: str) -> str:
    lines = [clean_text(x) for x in (body or "").splitlines()]
    lines = [x for x in lines if x]
    lab = label.lower()
    for i, ln in enumerate(lines):
        ll = ln.lower()
        if ll.startswith(lab):
            # Label and value in same line.
            if ":" in ln:
                right = clean_text(ln.split(":", 1)[1])
                if right:
                    return right
            # Value may be on next line and sometimes prefixed by ":".
            if i + 1 < len(lines):
                nxt = clean_text(lines[i + 1]).lstrip(":").strip()
                if nxt:
                    return nxt
    return ""


def extract_label_value_regex(body: str, labels: list[str]) -> str:
    """Extract first value after a specific label using multiline-safe regex."""
    if not body:
        return ""
    for label in labels:
        # Some labels are rendered with a leading apostrophe in UI text.
        pat = rf"'?\s*{re.escape(label)}\s*:\s*(?:\n\s*)?([^\n]+)"
        m = re.search(pat, body, flags=re.IGNORECASE)
        if m:
            return clean_text(m.group(1))
    return ""


def extract_contact_numbers_block(body: str) -> str:
    """Extract only valid phone tokens around contact labels."""
    if not body:
        return ""
    m = re.search(
        r"(Organisation Contact Information|Organization Contact Information)(.*?)(Head Of Organization|Head of Organization|PAN|Darpan ID|FCRA Registration No)",
        body,
        flags=re.IGNORECASE | re.DOTALL,
    )
    seg = m.group(2) if m else body
    nums = re.findall(r"\+?\d[\d\s().-]{7,}\d", seg)
    vals: list[str] = []
    for n in nums:
        c = clean_text(n)
        if valid_phone(c) and c not in vals:
            vals.append(c)
    return ", ".join(vals[:3])


def extract_address_like_value(body: str, labels: list[str]) -> str:
    for lb in labels:
        v = extract_label_value_regex(body, [lb])
        if v:
            return v
        v = extract_field_from_body_lines(body, lb)
        if v:
            return v
    return ""


def slugify_org_name(name: str) -> str:
    # GuideStar detail URLs usually use compact alnum slug, e.g. CentreforSocialResponsibilityandLeadership
    return re.sub(r"[^A-Za-z0-9]+", "", clean_text(name))


def slug_hints_from_name(name: str) -> list[str]:
    raw = clean_text(name)
    if not raw:
        return []
    hints: list[str] = []
    compact = slugify_org_name(raw)
    if compact:
        hints.extend([compact, compact.upper(), compact.lower()])
        # Case variants: Cankids, CanKids, CANKids-style possibilities
        hints.append(compact[:1].upper() + compact[1:].lower())
        if len(compact) > 4:
            hints.append(compact[:3].upper() + compact[3:].lower())
            hints.append(compact[:4].upper() + compact[4:].lower())

    # Preserve hyphen style when names include separators like:
    # "DHRIITI- The Courage Within" -> "DHRIITI-TheCourageWithin"
    parts = [clean_text(p) for p in re.split(r"\s*-\s*", raw) if clean_text(p)]
    if len(parts) >= 2:
        left = re.sub(r"[^A-Za-z0-9]+", "", parts[0])
        right_words = [w for w in re.split(r"[^A-Za-z0-9]+", parts[1]) if w]
        if left and right_words:
            right_pascal = "".join(w[:1].upper() + w[1:] for w in right_words)
            hy = f"{left}-{right_pascal}"
            hints.extend([hy, hy.upper(), hy.lower()])

    # Add first token before dash/comma, useful for routes like /GSN-9568/KHUSHII
    first_part = re.split(r"[-,|/]", raw)[0].strip()
    first_token = clean_text(first_part.split(" ")[0] if first_part else "")
    short = slugify_org_name(first_token)
    if short:
        hints.extend([short, short.upper(), short.lower()])
        hints.append(short[:1].upper() + short[1:].lower())

    # Acronym hints: "Learning Links Foundation" -> "LLF"
    words = [w for w in re.split(r"[^A-Za-z]+", raw) if w]
    if len(words) >= 2:
        acro = "".join(w[0].upper() for w in words if w and w[0].isalpha())
        if 2 <= len(acro) <= 8:
            hints.extend([acro, acro.lower()])

    # Parenthetical abbreviations: "... (LLF)"
    for m in re.finditer(r"\(([A-Za-z]{2,10})\)", raw):
        ab = clean_text(m.group(1))
        if ab:
            hints.extend([ab.upper(), ab.lower()])

    # Unique preserve order.
    out: list[str] = []
    seen: set[str] = set()
    for h in hints:
        if h and h not in seen:
            out.append(h)
            seen.add(h)
    return out


def slug_hints_from_card_text(card_text: str) -> list[str]:
    """Extract abbreviation hints from full card text, e.g. 'Also known as: AFA'."""
    if not clean_text(card_text):
        return []
    hints: list[str] = []
    raw = clean_text(card_text)
    raw_multiline = card_text or ""

    alias_values: list[str] = []

    # 1) Line-wise parse (safer when UI breaks value into next line).
    lines = [clean_text(x) for x in (card_text or "").splitlines() if clean_text(x)]
    for i, ln in enumerate(lines):
        ll = ln.lower()
        if "also known as" not in ll and "abbreviation" not in ll:
            continue
        # Same-line value after colon, if present.
        same = ""
        if ":" in ln:
            same = clean_text(ln.split(":", 1)[1])
        if same and "pan verified" not in same.lower():
            alias_values.append(same)
        # Next-line value when label is on separate line.
        if i + 1 < len(lines):
            nxt = clean_text(lines[i + 1])
            nl = nxt.lower()
            if nxt and "pan verified" not in nl and "guidestar number" not in nl and "also known as" not in nl:
                alias_values.append(nxt)

    # 2) Whole-text regex fallback.
    for pat in [
        r"also known as[^:\n\r]*:\s*([^\n\r]{2,80})",
        r"abbreviation[^:\n\r]*:\s*([^\n\r]{2,80})",
    ]:
        m = re.search(pat, raw_multiline, flags=re.IGNORECASE)
        if m:
            val = clean_text(m.group(1))
            if val:
                alias_values.append(val)

    for val in alias_values:
        if not val:
            continue
        low_val = val.lower()
        if "pan verified" in low_val or low_val in {"pan", "verified", "gsn", "-", "na", "n/a"}:
            continue
        # Tokenize aliases (comma/space/slash separated), keep likely abbreviation tokens.
        alias_chunks = [clean_text(x) for x in re.split(r",", val) if clean_text(x)]
        for chunk in alias_chunks:
            # Full compact chunk: "YOUTH COLLECTIVE" -> "YOUTHCOLLECTIVE"
            compact = re.sub(r"[^A-Za-z0-9]+", "", chunk)
            if 3 <= len(compact) <= 40:
                hints.extend(
                    [
                        compact,
                        compact.upper(),
                        compact.lower(),
                        compact[:1].upper() + compact[1:].lower(),
                    ]
                )
            # Partial chunk forms: first two words joined.
            words = [w for w in re.split(r"[^A-Za-z0-9]+", chunk) if w]
            if len(words) >= 2:
                two = (words[0] + words[1]).strip()
                if 4 <= len(two) <= 30:
                    hints.extend([two, two.upper(), two.lower(), two[:1].upper() + two[1:].lower()])
                pascal = "".join(w[:1].upper() + w[1:] for w in words[:3])
                if 4 <= len(pascal) <= 36:
                    hints.extend([pascal, pascal.upper(), pascal.lower()])

        for tok in re.split(r"[,/| ]+", val):
            t = clean_text(tok).strip("()")
            if t.lower() in {"pan", "verified", "gsn", "na", "n/a"}:
                continue
            if 2 <= len(t) <= 12 and re.fullmatch(r"[A-Za-z0-9\-]+", t):
                hints.extend([t, t.upper(), t.lower(), t[:1].upper() + t[1:].lower()])

    # Any bracket abbreviation in text.
    for m in re.finditer(r"\(([A-Za-z]{2,10})\)", raw):
        ab = clean_text(m.group(1))
        if ab.lower() in {"gsn", "pan", "nct", "fy", "ngo", "india"}:
            continue
        if ab:
            hints.extend([ab.upper(), ab.lower()])

    out: list[str] = []
    seen: set[str] = set()
    for h in hints:
        if h and h not in seen:
            out.append(h)
            seen.add(h)
    return out


def org_name_from_card_text(card_text: str) -> str:
    lines = [clean_text(x) for x in (card_text or "").splitlines()]
    lines = [x for x in lines if x]
    for i, ln in enumerate(lines):
        if "guidestar number" in ln.lower() and i + 1 < len(lines):
            nxt = lines[i + 1]
            if len(nxt) > 2:
                return nxt
    # fallback: first non-meta line
    for ln in lines:
        l = ln.lower()
        if "guidestar number" in l or "pan verified" in l or "also known as" in l:
            continue
        if len(ln) > 3:
            return ln
    return ""


def is_profile_url(url: str) -> bool:
    u = (url or "").lower()
    return bool(
        re.search(r"guidestarindia\.org/(?:gsn-\d+(?:/[a-z0-9]+)?|profile/gsn[-/]?\d+)", u)
        or re.search(r"/gsn-\d+(?:/[a-z0-9]+)?", u)
    )


async def is_real_detail_page(page: Page) -> bool:
    body = (await get_all_text(page)).lower()
    if "this page may not be the exact page you were looking for" in body:
        return False
    if "discover nonprofits by using the search field above" in body:
        return False
    if "advanced search filters" in body and "sign in/ register for free for better search experience" in body:
        return False
    # Never treat search listing as detail page.
    if "/search" in (page.url or "").lower():
        return False
    has_gsn = "guidestar number" in body or bool(re.search(r"\bgsn\D{0,5}\d{2,}\b", body, flags=re.IGNORECASE))
    has_title = bool(re.search(r"\bguidestar number\s*:\s*\d{2,}\b", body, flags=re.IGNORECASE))
    has_profile_labels = (
        "registered as:" in body
        or "city/ town/ taluka/ village, district" in body
        or "head of organization" in body
        or "head of organisation" in body
        or "organisation contact information" in body
    )
    has_back = await page.locator("text=Back to Advanced Search").count() > 0
    has_tabs = (
        await page.locator("text=Summary").count() > 0
        and await page.locator("text=Programmes & Results").count() > 0
        and await page.locator("text=Governance").count() > 0
    )
    # Accept canonical GSN profile pages even if some tabs/sections are missing.
    if is_profile_url(page.url) and (has_gsn or has_title or has_profile_labels or has_tabs):
        return True
    return (has_back and has_gsn) or (has_tabs and has_profile_labels)


async def wait_ready(page: Page) -> None:
    await page.wait_for_load_state("domcontentloaded")
    await page.wait_for_load_state("networkidle")


async def scroll_page_for_lazy_sections(page: Page) -> None:
    """Force lazy sections to render by scrolling through full page."""
    try:
        await page.evaluate(
            """async () => {
                const step = Math.max(500, Math.floor(window.innerHeight * 0.9));
                const maxY = Math.max(
                    document.body.scrollHeight,
                    document.documentElement.scrollHeight
                );
                for (let y = 0; y <= maxY; y += step) {
                    window.scrollTo(0, y);
                    await new Promise(r => setTimeout(r, 120));
                }
                window.scrollTo(0, 0);
            }"""
        )
        await asyncio.sleep(0.4)
    except Exception:
        pass


async def with_retry(coro_factory, retries: int, label: str) -> Any:
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            return await coro_factory()
        except Exception as ex:
            last_err = ex
            if attempt == retries:
                raise
            await asyncio.sleep(1.2 * attempt)
    raise last_err  # pragma: no cover


async def get_all_text(page: Page) -> str:
    raw = await page.inner_text("body")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in (raw or "").splitlines()]
    return "\n".join([ln for ln in lines if ln])


async def extract_first_match(text: str, pattern: str) -> str:
    m = re.search(pattern, text, flags=re.IGNORECASE)
    return clean_text(m.group(0)) if m else ""


async def find_value_by_labels(page: Page, labels: list[str]) -> str:
    # Reads from visible page text blocks and tries label:value parsing.
    chunks = await page.locator("body *").all_inner_texts()
    label_set = [norm_key(x) for x in labels]
    for raw in chunks:
        t = clean_text(raw)
        if not t or len(t) > 300:
            continue
        tl = t.lower()
        for label in label_set:
            if tl.startswith(label + ":") or tl.startswith(label + " :"):
                val = clean_text(t.split(":", 1)[1] if ":" in t else "")
                if val:
                    return val
    return ""


async def value_from_label_xpath(page: Page, labels: list[str]) -> str:
    # Handles structures where label/value are in separate sibling elements.
    for label in labels:
        label_l = label.lower()
        loc = page.locator(
            "xpath=//*[self::div or self::span or self::td or self::p or self::strong or self::b]"
            f"[contains(translate(normalize-space(.),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'{label_l}')]"
        )
        count = await loc.count()
        for i in range(min(count, 10)):
            node = loc.nth(i)
            try:
                txt = clean_text(await node.inner_text())
                if ":" in txt:
                    left, right = txt.split(":", 1)
                    if label_l in left.lower() and clean_text(right):
                        return clean_text(right)
                sib = node.locator("xpath=following-sibling::*[1]")
                if await sib.count():
                    sib_txt = clean_text(await sib.first.inner_text())
                    if sib_txt and sib_txt != txt and len(sib_txt) < 250:
                        return sib_txt
            except Exception:
                continue
    return ""


async def extract_social_links(page: Page) -> tuple[str, str, str]:
    fb = ""
    ig = ""
    li = ""
    anchors = page.locator("a[href]")
    n = await anchors.count()
    for i in range(n):
        href = clean_text(await anchors.nth(i).get_attribute("href") or "")
        if not href:
            continue
        if href.startswith("//"):
            href = "https:" + href
        hl = href.lower()
        # Ignore in-site share wrappers and generic internal links.
        if "guidestarindia.org" in hl:
            continue
        if any(x in hl for x in ["/share", "sharer.php", "intent/tweet", "wa.me", "api.whatsapp"]):
            continue
        if not fb and ("facebook.com" in hl or "fb.com" in hl):
            fb = href
        if not ig and "instagram.com" in hl:
            ig = href
        if not li and "linkedin.com" in hl:
            li = href
    return fb, ig, li


async def crawl_website_for_contacts(page: Page, website_url: str) -> dict[str, str]:
    out = {"email": "", "phone": "", "facebook": "", "instagram": "", "linkedin": ""}
    w = valid_url(website_url)
    if not w:
        return out
    p = await page.context.new_page()
    try:
        await p.goto(w, wait_until="domcontentloaded", timeout=25000)
        try:
            await p.wait_for_load_state("networkidle", timeout=6000)
        except Exception:
            pass
        body = await get_all_text(p)
        # mailto/tel first
        mail_links = p.locator("a[href^='mailto:']")
        for i in range(await mail_links.count()):
            href = clean_text(await mail_links.nth(i).get_attribute("href") or "")
            em = normalize_obfuscated_email(href.replace("mailto:", "").strip())
            if valid_email(em):
                out["email"] = em
                break
        tel_links = p.locator("a[href^='tel:']")
        vals: list[str] = []
        for i in range(await tel_links.count()):
            href = clean_text(await tel_links.nth(i).get_attribute("href") or "")
            v = href.replace("tel:", "").strip()
            if valid_phone(v):
                vals.append(v)
        if vals:
            out["phone"] = ", ".join(vals[:2])
        if not out["email"]:
            em = extract_first_email_from_text(body)
            if valid_email(em):
                out["email"] = em
        if not out["phone"]:
            nums = re.findall(r"\+?\d[\d\s().-]{7,}\d", body)
            good = [clean_text(x) for x in nums if valid_phone(clean_text(x))]
            if good:
                out["phone"] = ", ".join(good[:2])
        fb, ig, li = await extract_social_links(p)
        out["facebook"] = valid_url(fb)
        out["instagram"] = valid_url(ig)
        out["linkedin"] = valid_url(li)
    except Exception:
        pass
    finally:
        await p.close()
    return out


async def reveal_and_extract_email(page: Page) -> str:
    # Click "View" links near Email labels and read revealed email.
    before = await get_all_text(page)
    view_candidates = page.locator(
        "xpath=//a[contains(translate(normalize-space(.),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'view')]"
    )
    count = await view_candidates.count()
    for i in range(min(count, 12)):
        try:
            v = view_candidates.nth(i)
            txt = clean_text(await v.inner_text())
            if txt.lower() != "view":
                continue
            await v.scroll_into_view_if_needed()
            try:
                await v.click(timeout=3000)
            except Exception:
                await v.evaluate("(el) => el.click()")
            await asyncio.sleep(0.5)
            after = await get_all_text(page)
            blob = f"{before}\n{after}"
            em = extract_first_email_from_text(blob)
            if em and valid_email(em):
                return em
            # Try nearest container text after click.
            try:
                local = clean_text(await v.locator("xpath=ancestor::*[self::div or self::section][1]").inner_text())
                em2 = extract_first_email_from_text(local)
                if em2 and valid_email(em2):
                    return em2
            except Exception:
                pass
        except Exception:
            continue
    return ""


async def extract_management_team_head_role(page: Page) -> tuple[str, str]:
    """Extract head name + role from Operations > Management Team first data row."""
    try:
        await click_tab_if_present(page, "Operations")
        await asyncio.sleep(0.5)
    except Exception:
        pass
    rows = page.locator(
        "xpath=//h2[contains(translate(.,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'management team')]"
        "/following::*[self::table or self::div][1]//tr"
    )
    n = await rows.count()
    for i in range(min(n, 8)):
        try:
            txt = clean_text(await rows.nth(i).inner_text())
            if not txt:
                continue
            low = txt.lower()
            if "name" in low and "designation" in low:
                continue
            cols = [clean_text(x) for x in txt.split("\n") if clean_text(x)]
            if len(cols) >= 2:
                nm, desig = cols[0], cols[1]
                if nm and desig and "view" not in nm.lower():
                    return nm, desig
        except Exception:
            continue
    return "", ""


async def extract_kv_from_dom(page: Page) -> dict[str, str]:
    """
    Read label/value pairs from profile sections where label is on left and value on right.
    Works when plain body regex misses values due complex nested markup.
    """
    out: dict[str, str] = {}
    try:
        data = await page.evaluate(
            """() => {
                const rows = [];
                const labels = Array.from(document.querySelectorAll('div,span,p,strong,b,td,th,h5'));
                for (const el of labels) {
                    const t = (el.textContent || '').replace(/\\s+/g, ' ').trim();
                    if (!t || t.length > 120) continue;
                    if (!t.includes(':')) continue;
                    // same-line label:value
                    const i = t.indexOf(':');
                    const left = t.slice(0, i).trim();
                    const right = t.slice(i + 1).trim();
                    if (left && right) rows.push([left, right]);

                    // sibling label -> value
                    const next = el.nextElementSibling;
                    if (next) {
                        const nt = (next.textContent || '').replace(/\\s+/g, ' ').trim();
                        if (nt && nt.length <= 220) rows.push([left || t, nt]);
                    }
                }
                return rows;
            }"""
        )
        for pair in data or []:
            if not isinstance(pair, list) or len(pair) < 2:
                continue
            k = clean_text(str(pair[0])).lower().strip(":")
            v = clean_text(str(pair[1]))
            if not k or not v or v == ":":
                continue
            if "registered as" in k and "registered_as" not in out:
                out["registered_as"] = v
            if ("city/ town/ taluka/ village, district" in k or "city/town/taluka/village" in k) and "city" not in out:
                out["city"] = v
            if ("head of organization" in k or "head of organisation" in k) and "head" not in out:
                out["head"] = v
            if "website" in k and "website" not in out:
                out["website"] = v
            if "contact number" in k and "phone" not in out:
                out["phone"] = v
    except Exception:
        return out
    return out


async def extract_profile_fields_in_browser(page: Page) -> dict[str, str]:
    """Last-resort extraction done inside browser runtime from rendered text."""
    try:
        obj = await page.evaluate(
            """() => {
                const text = (document.body?.innerText || '').replace(/\\r/g, '');
                const norm = (s) => (s || '').replace(/\\s+/g, ' ').trim();
                const pick = (re) => {
                    const m = text.match(re);
                    return m && m[1] ? norm(m[1]) : '';
                };
                const out = {
                    registered_as: pick(/Registered\\s+as\\s*:\\s*([^\\n]+)/i),
                    city: pick(/City\\s*\\/\\s*Town\\s*\\/\\s*Taluka\\s*\\/\\s*Village,\\s*District\\s*:\\s*([^\\n]+)/i),
                    head: pick(/Head\\s+Of\\s+Organization\\s*:\\s*([^\\n]+)/i) || pick(/Head\\s+of\\s+Organisation\\s*:\\s*([^\\n]+)/i),
                    website: pick(/Website\\s*:\\s*([^\\n]+)/i),
                    phone: '',
                };
                const pm = text.match(/Contact\\s*Number\\s*:\\s*([^\\n]+(?:\\n\\s*[^\\n:]+)?)/i);
                if (pm && pm[1]) out.phone = norm(pm[1].replace(/\\n/g, ' '));
                return out;
            }"""
        )
        if isinstance(obj, dict):
            return {k: clean_text(str(v)) for k, v in obj.items()}
    except Exception:
        pass
    return {}


async def extract_email_from_dom(page: Page) -> str:
    # 1) direct mailto
    mail_links = page.locator("a[href^='mailto:']")
    if await mail_links.count():
        for i in range(await mail_links.count()):
            href = clean_text(await mail_links.nth(i).get_attribute("href") or "")
            em = normalize_obfuscated_email(href.replace("mailto:", "").strip())
            if valid_email(em):
                return em

    # 2) look into common data attributes on clickable email elements
    cand = page.locator("a,button,span,div")
    total = min(await cand.count(), 400)
    for i in range(total):
        try:
            el = cand.nth(i)
            attrs = []
            for key in ["data-email", "data-mail", "email", "title", "aria-label"]:
                val = await el.get_attribute(key)
                if val:
                    attrs.append(val)
            joined = " ".join(attrs)
            em = extract_first_email_from_text(joined)
            if em and valid_email(em):
                return em
        except Exception:
            continue
    return ""


async def click_tab_if_present(page: Page, tab_name: str) -> None:
    # Generic tab clicker for pages where tab text exists.
    loc = page.get_by_text(tab_name, exact=False)
    if await loc.count():
        try:
            await loc.first.click(timeout=3000)
            await page.wait_for_load_state("domcontentloaded")
            await asyncio.sleep(0.4)
        except Exception:
            pass


async def extract_detail_fields(page: Page, fallback_gsn: str = "", fallback_name: str = "") -> dict[str, str]:
    # We keep output fields same as your original Excel requirement.
    # Try opening tabs to expose more data blocks if they are lazy-rendered.
    for tab in ["Summary", "Programmes & Results", "Governance", "Financials", "Operations", "Get Involved"]:
        await click_tab_if_present(page, tab)
        await scroll_page_for_lazy_sections(page)
    # Return to Summary where most canonical profile fields are rendered.
    await click_tab_if_present(page, "Summary")
    await scroll_page_for_lazy_sections(page)
    body = await get_all_text(page)
    gsn = clean_text(fallback_gsn) or gsn_from_source(page.url) or gsn_from_source(body)

    org_name = ""
    for sel in ["h1", "h2", "h3"]:
        count = await page.locator(sel).count()
        if count:
            txt = clean_text(await page.locator(sel).first.inner_text())
            if txt and "guidestar number" not in txt.lower():
                org_name = txt
                break

    # Primary extraction from exact labels in full body text.
    type_val = extract_label_value_regex(body, ["Registered as"])
    city_val = extract_label_value_regex(
        body,
        ["City/ Town/ Taluka/ Village, District", "City/Town/Taluka/Village", "City/Town/ Taluka/ Village", "City / Town / Taluka / Village, District"],
    )
    decision_maker = extract_label_value_regex(
        body, ["Head Of Organization", "Head of Organization", "Head of Organisation", "Chief Functionary"]
    )
    role_val = extract_label_value_regex(body, ["Designation", "Role"])
    email = extract_label_value_regex(body, ["Email Id", "Email"])
    phone = extract_contact_numbers_block(body)
    website = extract_label_value_regex(body, ["Website", "Website Url", "URL"])

    # Secondary line-based parsing fallback.
    if not type_val:
        type_val = extract_field_from_body_lines(body, "Registered as")
    if not type_val:
        type_val = await value_from_label_xpath(page, ["Registered as"])
    if not city_val:
        city_val = extract_field_from_body_lines(body, "City/ Town/ Taluka/ Village, District")
    if not city_val:
        city_val = await value_from_label_xpath(
            page,
            ["City/ Town/ Taluka/ Village, District", "City/Town/Taluka/Village", "City/Town/ Taluka/ Village"],
        )
    if not city_val:
        m_city = re.search(
            r"City/\s*Town/\s*Taluka/\s*Village,\s*District[^:\n]*:\s*(?:\n\s*)?([^\n]+)",
            body,
            flags=re.IGNORECASE,
        )
        if m_city:
            city_val = clean_text(m_city.group(1))
    if not city_val:
        # Some profiles omit explicit city field but have full registered/correspondence address.
        city_val = extract_address_like_value(body, ["Registered Address", "Correspondence Address"])
    if not city_val:
        city_val = await value_from_label_xpath(page, ["Registered Address", "Correspondence Address"])
    if not normalize_city_area(city_val):
        reg_addr = extract_label_value_regex(body, ["Registered Address"]) or extract_field_from_body_lines(body, "Registered Address")
        cor_addr = extract_label_value_regex(body, ["Correspondence Address"]) or extract_field_from_body_lines(body, "Correspondence Address")
        inferred = city_from_address(reg_addr) or city_from_address(cor_addr)
        if inferred:
            city_val = inferred
    if not decision_maker:
        decision_maker = extract_field_from_body_lines(body, "Head Of Organization")
        if not decision_maker:
            decision_maker = extract_field_from_body_lines(body, "Head of Organization")
    if not decision_maker:
        decision_maker = await value_from_label_xpath(
            page, ["Head Of Organization", "Head of Organization", "Head of Organisation", "Chief Functionary"]
        )
    if not role_val:
        role_val = await value_from_label_xpath(page, ["Designation", "Role"])
    if not role_val:
        role_val = extract_label_value_regex(body, ["Role / Designation", "Designation / Role", "Position"])
    if not email:
        email = extract_field_from_body_lines(body, "Email Id")
        if not email:
            email = extract_field_from_body_lines(body, "Email")
    if not phone:
        phone = extract_field_from_body_lines(body, "Contact Number")
    if not phone:
        phone = extract_contact_numbers_block(body)
    if not website:
        website = extract_field_from_body_lines(body, "Website")
    if not website:
        website = await value_from_label_xpath(page, ["Website", "Website Url", "URL"])

    # DOM row-based hard fallback (for this site's 2-column layouts).
    kv = await extract_kv_from_dom(page)
    if not type_val and kv.get("registered_as"):
        type_val = kv["registered_as"]
    if not city_val and kv.get("city"):
        city_val = kv["city"]
    if not decision_maker and kv.get("head"):
        decision_maker = kv["head"]
    if not website and kv.get("website"):
        website = kv["website"]
    if not phone and kv.get("phone"):
        phone = kv["phone"]

    # Browser-side text extraction fallback when Python parsing still misses.
    if not (type_val and city_val and decision_maker and website and phone):
        jsv = await extract_profile_fields_in_browser(page)
        if not type_val and jsv.get("registered_as"):
            type_val = jsv["registered_as"]
        if not city_val and jsv.get("city"):
            city_val = jsv["city"]
        if not decision_maker and jsv.get("head"):
            decision_maker = jsv["head"]
        if not website and jsv.get("website"):
            website = jsv["website"]
        if not phone and jsv.get("phone"):
            phone = jsv["phone"]

    # Contact info section specific fallback: website / phone / head.
    if not website or not phone or not decision_maker:
        m = re.search(
            r"Organisation Contact Information(.*?)(PAN|Darpan ID|FCRA Registration No|Registered Address|$)",
            body,
            flags=re.IGNORECASE | re.DOTALL,
        )
        seg = m.group(1) if m else ""
        if seg:
            if not website:
                w = extract_label_value_regex(seg, ["Website"])
                if w:
                    website = w
            if not phone:
                phone = extract_contact_numbers_block(seg) or phone
            if not decision_maker:
                dm = extract_label_value_regex(seg, ["Head Of Organization", "Head of Organization", "Head of Organisation"])
                if dm:
                    decision_maker = dm

    # Dedicated pass for "Organisation Contact Information" block.
    if not (phone and email and decision_maker):
        sec_hdr = page.locator(
            "xpath=//*[contains(translate(.,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'organisation contact information')]"
        )
        if await sec_hdr.count():
            block = ""
            try:
                block = clean_text(await sec_hdr.first.locator("xpath=ancestor::*[self::div or self::section][1]").inner_text())
            except Exception:
                block = ""
            if block:
                if not email:
                    email = extract_field_from_body_lines(block, "Email Id")
                if not phone:
                    phone = extract_field_from_body_lines(block, "Contact Number")
                if not decision_maker:
                    decision_maker = extract_field_from_body_lines(block, "Head Of Organization")

    # Try tel/mailto links before any broad regex fallback.
    if not phone:
        tel_links = page.locator("a[href^='tel:']")
        if await tel_links.count():
            vals = []
            for i in range(await tel_links.count()):
                href = clean_text(await tel_links.nth(i).get_attribute("href") or "")
                vals.append(href.replace("tel:", "").strip())
            vals = [x for x in vals if valid_phone(x)]
            if vals:
                phone = ", ".join(vals[:2])
    if not email:
        email = await extract_email_from_dom(page)

    # Some profiles hide email behind "View".
    if not valid_email(email):
        await scroll_page_for_lazy_sections(page)
        revealed = await reveal_and_extract_email(page)
        if revealed:
            email = revealed
    if not valid_email(email):
        email = await extract_email_from_dom(page)

    # Email normalization + strict fallback
    email = normalize_obfuscated_email(email)
    if not valid_email(email):
        email = extract_first_email_from_text(body)

    if not valid_url(website):
        website = ""
        links = page.locator("a[href]")
        n = await links.count()
        for i in range(n):
            href = clean_text(await links.nth(i).get_attribute("href") or "")
            if href.startswith("//"):
                href = "https:" + href
            hl = href.lower()
            if not href:
                continue
            if hl.startswith(("mailto:", "tel:", "javascript:")):
                continue
            if "guidestarindia.org" in hl:
                continue
            if "facebook.com" in hl or "instagram.com" in hl or "linkedin.com" in hl:
                continue
            website = href
            break

    fb, ig, li = await extract_social_links(page)
    if website and (not valid_email(email) or not valid_phone(phone) or not (fb or ig or li)):
        web_contacts = await crawl_website_for_contacts(page, website)
        if not valid_email(email) and valid_email(web_contacts.get("email", "")):
            email = web_contacts["email"]
        if not valid_phone(phone) and valid_phone(web_contacts.get("phone", "")):
            phone = web_contacts["phone"]
        if not fb and valid_url(web_contacts.get("facebook", "")):
            fb = web_contacts["facebook"]
        if not ig and valid_url(web_contacts.get("instagram", "")):
            ig = web_contacts["instagram"]
        if not li and valid_url(web_contacts.get("linkedin", "")):
            li = web_contacts["linkedin"]
    # Prefer designation from Management Team for role.
    if not role_val or not decision_maker:
        mt_name, mt_role = await extract_management_team_head_role(page)
        if not decision_maker and mt_name:
            decision_maker = mt_name
        if mt_role:
            role_val = mt_role

    if not role_val and decision_maker:
        role_val = "Head of Organization"
    base = {
        "gsn": gsn,
        "organisation name": valid_text(org_name) or valid_text(fallback_name),
        "registered_as": normalize_registered_as(type_val),
        "city/Area": valid_text(normalize_city_area(city_val)),
        "head of organisation": valid_text(decision_maker),
        "role": sanitize_role(role_val),
        "phone no.": valid_phone(phone),
        "email": valid_email(email),
        "website": valid_url(website),
        "facebook": valid_url(fb),
        "instagram": valid_url(ig),
        "linkedin": valid_url(li),
        "contact source": valid_url(page.url),
    }
    return base


async def extract_card_items(page: Page) -> list[dict[str, str]]:
    # Collect visible result cards from listing container.
    cards = page.locator(
        "xpath=//div[contains(@class,'border-2') and contains(@class,'rounded-[20px]')"
        " and .//*[contains(translate(normalize-space(.),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'guidestar number')]]"
    )
    total = await cards.count()
    if total == 0:
        # Fallback when utility classes change: find any block containing "GuideStar Number".
        cards = page.locator("xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number')]]")
        total = await cards.count()
    out: list[dict[str, str]] = []
    html = await page.content()

    # Build fallback map from page HTML/scripts where routes may exist even if href is not bound in DOM.
    gsn_url_map: dict[str, str] = {}
    patterns = [
        r"""https?://[^"' ]+/GSN-(\d+)/([A-Za-z0-9]+)""",
        r"""(/GSN-(\d+)/([A-Za-z0-9]+))""",
        r"""\\?/GSN-(\d+)\\?/([A-Za-z0-9]+)""",
    ]
    for pat in patterns:
        for m in re.finditer(pat, html, flags=re.IGNORECASE):
            groups = m.groups()
            if len(groups) == 2:
                gsn, slug = groups[0], groups[1]
            elif len(groups) == 3:
                # pattern with full path as first group
                gsn, slug = groups[1], groups[2]
            else:
                continue
            if not gsn or not slug:
                continue
            gsn_url_map.setdefault(gsn, f"https://guidestarindia.org/GSN-{gsn}/{slug}")
    print(f"DEBUG: gsn_url_map entries={len(gsn_url_map)}")

    for i in range(total):
        card_root = cards.nth(i)
        try:
            text = clean_text(await card_root.inner_text())
            if not text:
                continue
            gsn_match = re.search(r"GSN\D*(\d+)", text, flags=re.IGNORECASE)
            gsn = gsn_match.group(1) if gsn_match else ""

            # Prefer the card's real organisation link (same as user click path).
            detail_url = ""
            a = card_root.locator("a[href]")
            ac = await a.count()
            best_name = ""
            # Prefer visible H3/H5 title text from card for robust slug building.
            for title_sel in ["h3", "h5", "[class*='underline']"]:
                tl = card_root.locator(title_sel)
                if await tl.count():
                    ttxt = clean_text(await tl.first.inner_text())
                    if ttxt and "guidestar number" not in ttxt.lower() and len(ttxt) > len(best_name):
                        best_name = ttxt
                        break
            for j in range(ac):
                href = clean_text(await a.nth(j).get_attribute("href") or "")
                txt = clean_text(await a.nth(j).inner_text())
                if txt and "guidestar number" not in txt.lower() and len(txt) > len(best_name):
                    best_name = txt
                if not href:
                    continue
                full = urljoin(page.url, href)
                # Keep only GSN/profile-like paths from listing.
                if is_profile_url(full):
                    detail_url = full
                    break

            # If anchor path was not found, parse raw card HTML for exact slug route.
            if not detail_url:
                html = await card_root.inner_html()
                m = re.search(r"""(/GSN-\d+/[A-Za-z0-9]+)""", html, flags=re.IGNORECASE)
                if m:
                    detail_url = urljoin(page.url, m.group(1))
                else:
                    m2 = re.search(r"""https?://[^"' ]+/GSN-\d+/[A-Za-z0-9]+""", html, flags=re.IGNORECASE)
                    if m2:
                        detail_url = m2.group(0)
            if not detail_url and gsn:
                detail_url = gsn_url_map.get(gsn, "")
            # Build deterministic URL candidates from name + abbreviation hints.
            if not detail_url and gsn:
                slug_candidates: list[str] = []
                # Prefer aliases/abbreviations first (e.g., DigitalGreen, AFA, LLF).
                slug_candidates.extend(slug_hints_from_card_text(text))
                if best_name:
                    slug_candidates.extend(slug_hints_from_name(best_name))
                # Try candidates in order; keep first.
                for s in slug_candidates:
                    if not s:
                        continue
                    detail_url = f"https://www.guidestarindia.org/GSN-{gsn}/{s}"
                    if detail_url:
                        break

            card_name = best_name
            if not card_name:
                card_name = org_name_from_card_text(text)

            out.append(
                {
                    "index": str(i),
                    "gsn": gsn,
                    "detail_url": detail_url,
                    "card_name": card_name,
                    "card_text": text,
                }
            )
        except Exception:
            continue
    return out


def extract_fields_from_card_text(card_text: str, listing_url: str, gsn: str) -> dict[str, str]:
    t = clean_text(card_text)
    lines = [clean_text(x) for x in (card_text or "").splitlines() if clean_text(x)]
    org_name = org_name_from_card_text(card_text)
    registered_as = ""
    city = ""
    head = ""
    role = ""
    email = ""
    phone = ""
    website = ""

    for i, ln in enumerate(lines):
        l = ln.lower()
        if not registered_as and ("registered as" in l or l.startswith("type")) and ":" in ln:
            registered_as = clean_text(ln.split(":", 1)[1])
        if not city and ("city" in l or "district" in l) and ":" in ln:
            city = clean_text(ln.split(":", 1)[1])
        if not head and ("head of organization" in l or "head of organisation" in l or "chief functionary" in l) and ":" in ln:
            head = clean_text(ln.split(":", 1)[1])
        if not role and ("designation" in l or l.startswith("role")) and ":" in ln:
            role = clean_text(ln.split(":", 1)[1])

    m_email = re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", t)
    if m_email:
        email = clean_text(m_email.group(0))
    m_phone = re.search(r"(?:\+?\d[\d\s().-]{7,}\d)", t)
    if m_phone:
        phone = clean_text(m_phone.group(0))
    m_url = re.search(r"https?://[^\s)]+", t, flags=re.IGNORECASE)
    if m_url:
        website = clean_text(m_url.group(0))

    return {
        "gsn": clean_text(gsn),
        "organisation name": valid_text(org_name),
        "registered_as": valid_text(registered_as),
        "city/Area": valid_text(city),
        "head of organisation": valid_text(head),
        "role": valid_text(role),
        "phone no.": valid_phone(phone),
        "email": valid_email(email),
        "website": valid_url(website),
        "facebook": "",
        "instagram": "",
        "linkedin": "",
        "contact source": valid_url(listing_url) if valid_url(listing_url) else f"{listing_url}#GSN-{gsn}",
    }


async def get_first_visible_gsn(page: Page) -> str:
    cards = page.locator(
        "xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number')]]"
    )
    total = await cards.count()
    for i in range(min(total, 8)):
        try:
            text = clean_text(await cards.nth(i).inner_text())
            m = re.search(r"GSN\D*(\d+)", text, flags=re.IGNORECASE)
            if m:
                return m.group(1)
        except Exception:
            continue
    return ""


async def get_visible_gsns_snapshot(page: Page, limit: int = 8) -> list[str]:
    cards = page.locator(
        "xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number')]]"
    )
    total = await cards.count()
    out: list[str] = []
    for i in range(min(total, limit)):
        try:
            text = clean_text(await cards.nth(i).inner_text())
            m = re.search(r"GSN\D*(\d+)", text, flags=re.IGNORECASE)
            if m:
                out.append(m.group(1))
        except Exception:
            continue
    return out


async def open_card_by_index_click(page: Page, listing_url: str, idx: int, gsn: str = "") -> bool:
    # Re-open listing each time to avoid stale element references.
    await page.goto(listing_url, wait_until="domcontentloaded", timeout=30000)
    await wait_ready(page)
    await asyncio.sleep(0.6)

    cards = page.locator(
        "xpath=//div[contains(@class,'border-2') and contains(@class,'rounded-[20px]')"
        " and .//*[contains(translate(normalize-space(.),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'guidestar number')]]"
    )
    total = await cards.count()
    if total == 0:
        cards = page.locator("xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number')]]")
        total = await cards.count()
    if idx >= total:
        return False
    card_root = cards.nth(idx)
    await card_root.scroll_into_view_if_needed()
    await asyncio.sleep(0.3)

    # Click exact organisation title node used by UI routing (prefer h3 as requested).
    if gsn:
        try:
            clicked_h3 = await page.evaluate(
                """(gsn) => {
                    const wanted = String(gsn || "").trim();
                    if (!wanted) return false;
                    const blocks = Array.from(document.querySelectorAll("div,article,section"));
                    const card = blocks.find(el => {
                        const t = (el.innerText || "").toLowerCase();
                        return t.includes("guidestar number") && t.includes(wanted);
                    });
                    if (!card) return false;
                    const h3 = card.querySelector("h3");
                    if (!h3) return false;
                    h3.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: window }));
                    h3.click?.();
                    return true;
                }""",
                gsn,
            )
            if clicked_h3:
                try:
                    await page.wait_for_function(
                        "() => /\\/GSN-\\d+/i.test(window.location.href) || /\\/profile\\/gsn[-/]?\\d+/i.test(window.location.href)",
                        timeout=7000,
                    )
                except Exception:
                    pass
                await asyncio.sleep(0.8)
                if await is_real_detail_page(page):
                    return True
        except Exception:
            pass

    # Generic click candidates fallback.
    candidates = [
        card_root.locator("h3"),
        card_root.locator("h5.underline.cursor-pointer"),
        card_root.locator("h5.underline"),
        card_root.locator("h5.cursor-pointer"),
        card_root.locator("h5"),
        card_root.locator("a"),
        card_root,
    ]
    before = page.url
    for loc in candidates:
        count = await loc.count()
        for i in range(min(count, 6)):
            try:
                target = loc.nth(i)
                if not await target.is_visible():
                    continue
                # Real user-like click
                await target.scroll_into_view_if_needed()
                box = await target.bounding_box()
                if box:
                    await page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
                else:
                    await target.click(timeout=3000, force=True)
                # JS click fallback for React handlers
                try:
                    await target.evaluate("(el) => el.click()")
                except Exception:
                    pass
                try:
                    await page.wait_for_function(
                        "() => /\\/GSN-\\d+/i.test(window.location.href) || /\\/profile\\/gsn[-/]?\\d+/i.test(window.location.href)",
                        timeout=6000,
                    )
                except Exception:
                    pass
                # Keyboard activation helps when router binds on key handlers.
                try:
                    await page.keyboard.press("Enter")
                    await asyncio.sleep(0.3)
                except Exception:
                    pass
                await asyncio.sleep(0.6)
                if page.url != before and await is_real_detail_page(page):
                    return True
                if await is_real_detail_page(page):
                    return True
            except Exception:
                continue

    # Fallback: find card by GSN text and click nearest clickable element via JS.
    if gsn:
        try:
            clicked = await page.evaluate(
                """(gsn) => {
                    const wanted = String(gsn || "").trim();
                    if (!wanted) return false;
                    const all = Array.from(document.querySelectorAll("div,article,section"));
                    const card = all.find(el => {
                        const t = (el.innerText || "").toLowerCase();
                        return t.includes("guidestar number") && t.includes(wanted);
                    });
                    if (!card) return false;

                    const clickables = card.querySelectorAll("a,button,h1,h2,h3,h4,h5,[role='button'],[onclick],.cursor-pointer");
                    for (const el of clickables) {
                        const st = window.getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        if (st && st.display !== "none" && st.visibility !== "hidden" && r.width > 0 && r.height > 0) {
                            el.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: window }));
                            el.click?.();
                            return true;
                        }
                    }
                    card.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: window }));
                    return true;
                }""",
                gsn,
            )
            if clicked:
                try:
                    await page.wait_for_function(
                        "() => /\\/GSN-\\d+/i.test(window.location.href) || /\\/profile\\/gsn[-/]?\\d+/i.test(window.location.href)",
                        timeout=7000,
                    )
                except Exception:
                    pass
                await asyncio.sleep(0.8)
                if await is_real_detail_page(page):
                    return True
        except Exception:
            pass
    return False


def save_progress(rows: list[dict[str, str]], output_file: str) -> None:
    # Always persist a GSN-deduped view so reruns/pages never bloat with repeats.
    rows = merge_rows_by_gsn(rows)
    df = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    try:
        df.to_excel(output_file, index=False)
    except PermissionError:
        # If output file is open in Excel, write to unique fallback.
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        stem = Path(output_file).stem
        suffix = Path(output_file).suffix or ".xlsx"
        fallback = f"{stem}_autosave_{ts}{suffix}"
        try:
            df.to_excel(fallback, index=False)
            print(f"WARN: file locked. Saved to {fallback}")
        except PermissionError:
            # Last-resort unique filename.
            fallback2 = f"{stem}_autosave_{ts}_{int(datetime.now().timestamp())}{suffix}"
            df.to_excel(fallback2, index=False)
            print(f"WARN: primary+fallback locked. Saved to {fallback2}")


def load_existing_rows(output_file: str) -> list[dict[str, str]]:
    p = Path(output_file)
    if not p.exists():
        return []
    try:
        df = pd.read_excel(output_file)
        for col in OUTPUT_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        df = df[OUTPUT_COLUMNS].fillna("")
        return df.to_dict(orient="records")
    except Exception as ex:
        print(f"WARN: failed to read existing output ({output_file}) | {ex}")
        return []


async def open_card_detail(page: Page, item: dict[str, str], retries: int, quick_mode: bool = False) -> bool:
    gsn = clean_text(item.get("gsn", "")) or gsn_from_source(item.get("detail_url", ""))

    # Primary: use exact detail_url from card when available (preserves card slug route).
    if item.get("detail_url"):
        async def _open():
            await page.goto(item["detail_url"], wait_until="domcontentloaded", timeout=30000)
            await wait_ready(page)
            try:
                await page.wait_for_selector("text=GuideStar Number", timeout=7000)
            except Exception:
                pass
            try:
                await page.wait_for_selector("text=Back to Advanced Search", timeout=4000)
            except Exception:
                pass
            await asyncio.sleep(0.6)
            if not await is_real_detail_page(page):
                return False
            # Ensure we did not land on wrong org with same/alias slug.
            if gsn:
                body = await get_all_text(page)
                body_gsn = gsn_from_source(body)
                url_gsn = gsn_from_source(page.url)
                if body_gsn and body_gsn != gsn:
                    return False
                if url_gsn and url_gsn != gsn:
                    return False
            return True

        try:
            ok = await with_retry(_open, retries, "open_detail_url")
            if ok:
                return True
        except Exception:
            pass

    # Secondary: search by GSN and open from listing result (reliable fallback on migrated routes).
    if gsn and not quick_mode:
        async def _open_by_search():
            await page.goto("https://guidestarindia.org/search", wait_until="domcontentloaded", timeout=30000)
            await wait_ready(page)
            search_box = page.locator("input[placeholder*='GSN']")
            if not await search_box.count():
                return False
            await search_box.first.fill("")
            await search_box.first.fill(gsn)
            btn = page.locator("button:has-text('Search')")
            if await btn.count():
                await btn.first.click(timeout=6000)
            await asyncio.sleep(1.2)
            await page.wait_for_selector("text=GuideStar Number", timeout=12000)
            hit = page.locator(
                f"xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number') and contains(.,'{gsn}')]]"
            )
            if not await hit.count():
                return False
            # Prefer title click.
            title = hit.first.locator("h3, h5, a, [role='button'], .cursor-pointer")
            if await title.count():
                await title.first.click(timeout=6000, force=True)
            else:
                await hit.first.click(timeout=6000, force=True)
            await asyncio.sleep(1.0)
            try:
                await page.wait_for_selector("text=GuideStar Number", timeout=7000)
            except Exception:
                pass
            # Many routes render profile content without immediate URL mutation.
            if await is_real_detail_page(page):
                return True
            # Extra fallback by opening the best known route directly from GSN.
            for u in [f"https://www.guidestarindia.org/GSN-{gsn}", f"https://guidestarindia.org/GSN-{gsn}"]:
                try:
                    await page.goto(u, wait_until="domcontentloaded", timeout=30000)
                    await wait_ready(page)
                    if await is_real_detail_page(page):
                        return True
                except Exception:
                    continue
            return False

        try:
            ok = await with_retry(_open_by_search, retries, "open_by_gsn_search")
            if ok:
                return True
        except Exception:
            pass

    # Last resort: construct multiple route variants.
    if gsn and not quick_mode:
        # IMPORTANT: prefer canonical org-name slug first.
        slug_variants = slug_hints_from_name(item.get("card_name", ""))
        # Alias-based abbreviations are only fallback (can map to another profile).
        alias_variants = slug_hints_from_card_text(item.get("card_text", ""))
        slug_variants.extend([s for s in alias_variants if s not in slug_variants])
        # Keep www + non-www variants because site sometimes redirects differently.
        candidates = [f"https://guidestarindia.org/GSN-{gsn}/{s}" for s in slug_variants]
        candidates.extend([f"https://www.guidestarindia.org/GSN-{gsn}/{s}" for s in slug_variants])
        # URL formats have changed across deployments; try numeric route fallbacks too.
        candidates.extend(
            [
                f"https://guidestarindia.org/GSN-{gsn}",
                f"https://guidestarindia.org/gsn-{gsn}",
                f"https://www.guidestarindia.org/GSN-{gsn}",
                f"https://www.guidestarindia.org/gsn-{gsn}",
                f"https://guidestarindia.org/profile/GSN-{gsn}",
                f"https://guidestarindia.org/profile/gsn-{gsn}",
                f"https://guidestarindia.org/profile/gsn/{gsn}",
            ]
        )
        for candidate in candidates:
            if not candidate:
                continue
            try:
                await page.goto(candidate, wait_until="domcontentloaded", timeout=30000)
                await wait_ready(page)
                try:
                    await page.wait_for_selector("text=GuideStar Number", timeout=10000)
                except Exception:
                    pass
                if await is_real_detail_page(page):
                    if gsn:
                        body = await get_all_text(page)
                        body_gsn = gsn_from_source(body)
                        url_gsn = gsn_from_source(page.url)
                        if body_gsn and body_gsn != gsn:
                            continue
                        if url_gsn and url_gsn != gsn:
                            continue
                    return True
            except Exception:
                continue

    return False


async def goto_next_page(page: Page) -> bool:
    def _to_int(v: str) -> int:
        try:
            return int((v or "").strip())
        except Exception:
            return 0

    # Read currently selected page number from MUI pagination.
    current = 0
    try:
        selected = page.locator(
            "button[aria-current='true'], .MuiPaginationItem-root.Mui-selected"
        )
        if await selected.count():
            txt = await selected.first.inner_text()
            current = _to_int(txt)
    except Exception:
        current = 0

    before_gsn = await get_first_visible_gsn(page)
    before_snapshot = await get_visible_gsns_snapshot(page)

    async def click_and_wait(loc) -> bool:
        try:
            await loc.first.click(timeout=4000)
            # URL may not change on SPA pagination, so wait by selected-page state.
            if current > 0:
                try:
                    await page.wait_for_selector(
                        f"button[aria-current='true'][aria-label*='page {current + 1}']",
                        timeout=6000,
                    )
                except Exception:
                    pass
            # Ensure listing actually changed; if not, treat as failed move.
            for _ in range(8):
                await asyncio.sleep(0.4)
                after_gsn = await get_first_visible_gsn(page)
                after_snapshot = await get_visible_gsns_snapshot(page)
                if after_snapshot and after_snapshot != before_snapshot:
                    await wait_ready(page)
                    return True
                # Accept pagination selection change as success even if early rows overlap.
                try:
                    selected = page.locator("button[aria-current='true'], .MuiPaginationItem-root.Mui-selected")
                    if await selected.count():
                        stxt = clean_text(await selected.first.inner_text())
                        sval = _to_int(stxt)
                        if current > 0 and sval >= current + 1:
                            await wait_ready(page)
                            return True
                except Exception:
                    pass
            await wait_ready(page)
            after_gsn = await get_first_visible_gsn(page)
            after_snapshot = await get_visible_gsns_snapshot(page)
            # Accept move only when snapshot changes, or both GSNs are non-empty and different.
            if after_snapshot and before_snapshot and after_snapshot != before_snapshot:
                return True
            if before_gsn and after_gsn and after_gsn != before_gsn:
                return True
            # Last acceptance: selected numeric page advanced.
            try:
                selected = page.locator("button[aria-current='true'], .MuiPaginationItem-root.Mui-selected")
                if await selected.count():
                    stxt = clean_text(await selected.first.inner_text())
                    sval = _to_int(stxt)
                    return bool(current > 0 and sval >= current + 1)
            except Exception:
                pass
            return False
        except Exception:
            return False

    # Bring pagination into viewport first (MUI pagination sits near bottom).
    try:
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        await asyncio.sleep(0.3)
    except Exception:
        pass

    # 1) Prefer explicit next controls (arrow > button in pagination)
    selectors = [
        "button[aria-label='Go to next page']",
        "button[aria-label*='next page']",
        "nav[aria-label*='pagination'] button[aria-label*='next']",
        "button.MuiPaginationItem-previousNext",
        "button.MuiPaginationItem-nextPrevious",
        "button[aria-label*='Go to next page']",
        "a[aria-label*='Go to next page']",
        "button[rel='next']",
        "a[rel='next']",
        "button:has-text('Next')",
        "a:has-text('Next')",
        "li.next a",
        ".pagination a.next",
    ]
    for sel in selectors:
        loc = page.locator(sel)
        if await loc.count():
            # Prefer enabled button only.
            try:
                enabled = loc.locator(":not([disabled])")
                if await enabled.count():
                    if await click_and_wait(enabled):
                        return True
                if await click_and_wait(loc):
                    return True
            except Exception:
                if await click_and_wait(loc):
                    return True

    # 2) Fallback: click numeric next page button directly.
    if current > 0:
        numeric_selectors = [
            f"button[aria-label='Go to page {current + 1}']",
            f"button[aria-label*='page {current + 1}']",
            f"li[aria-label='Go to page {current + 1}'] button",
        ]
        for nsel in numeric_selectors:
            numeric = page.locator(nsel)
            if await numeric.count():
                if await click_and_wait(numeric):
                    return True

    # 3) Last fallback: inside pagination nav, click the last enabled icon button (usually >).
    try:
        nav = page.locator("nav[aria-label*='pagination']")
        if await nav.count():
            icon_btns = nav.first.locator("button:not([disabled])")
            c = await icon_btns.count()
            if c:
                if await click_and_wait(icon_btns.nth(c - 1)):
                    return True
    except Exception:
        pass

    return False


async def goto_page_number(page: Page, target_page: int) -> bool:
    if target_page <= 0:
        return False
    try:
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        await asyncio.sleep(0.3)
    except Exception:
        pass

    before_snapshot = await get_visible_gsns_snapshot(page)
    selectors = [
        f"button[aria-label='Go to page {target_page}']",
        f"button[aria-label*='page {target_page}']",
        f"li[aria-label='Go to page {target_page}'] button",
        f"nav[aria-label*='pagination'] button:has-text('{target_page}')",
    ]
    for sel in selectors:
        loc = page.locator(sel)
        if not await loc.count():
            continue
        try:
            await loc.first.click(timeout=5000)
            for _ in range(10):
                await asyncio.sleep(0.4)
                after_snapshot = await get_visible_gsns_snapshot(page)
                if after_snapshot and after_snapshot != before_snapshot:
                    await wait_ready(page)
                    return True
                try:
                    selected = page.locator("button[aria-current='true'], .MuiPaginationItem-root.Mui-selected")
                    if await selected.count():
                        txt = clean_text(await selected.first.inner_text())
                        if txt.isdigit() and int(txt) == target_page:
                            await wait_ready(page)
                            return True
                except Exception:
                    pass
        except Exception:
            continue
    return False


async def run_scraper(cfg: Config) -> None:
    rows: list[dict[str, str]] = []
    seen_gsn: set[str] = set()

    if cfg.resume_from_output:
        rows = load_existing_rows(cfg.output_file)
        for r in rows:
            src = clean_text(str(r.get("contact source", "")))
            m = re.search(r"GSN[-/]?(\d+)", src, flags=re.IGNORECASE)
            if m:
                seen_gsn.add(m.group(1))
        print(f"Resume mode: loaded {len(rows)} existing rows.")

    async with async_playwright() as pw:
        browser: Browser = await pw.chromium.launch(headless=cfg.headless)
        context = await browser.new_context(viewport={"width": 1600, "height": 1000})
        page = await context.new_page()

        async def open_start():
            await page.goto(cfg.start_url, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
            await wait_ready(page)
            return True

        try:
            await with_retry(open_start, cfg.max_retries, "open_start_url")
        except Exception as ex:
            print(f"WARN: start URL open failed ({ex}). Trying fallback /search ...")
            await page.goto("https://guidestarindia.org/search", wait_until="domcontentloaded", timeout=cfg.timeout_ms)
            await wait_ready(page)

        page_no = 1
        last_listing_snapshot: list[str] = []

        # Jump to configured start page by repeatedly clicking next.
        while page_no < cfg.start_page:
            moved = await goto_next_page(page)
            if not moved:
                print(f"Could not reach start page {cfg.start_page}; stopped at page {page_no}.")
                save_progress(rows, cfg.output_file)
                await context.close()
                await browser.close()
                return
            page_no += 1
        while True:
            print(f"Reading page {page_no} ...")

            # Wait for result region to appear.
            page_ready = False
            for attempt in range(1, max(1, cfg.page_read_retries) + 1):
                try:
                    await page.wait_for_selector("text=GuideStar Number (GSN)", timeout=cfg.timeout_ms)
                    page_ready = True
                    break
                except TimeoutError:
                    print(f"WARN: page read timeout on page {page_no} (attempt {attempt}).")
                    if attempt < max(1, cfg.page_read_retries):
                        try:
                            await page.reload(wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                            await wait_ready(page)
                        except Exception:
                            pass
                        await asyncio.sleep(0.8 * attempt)
            if not page_ready:
                print("No cards found after retries. Stopping safely.")
                break

            items = await extract_card_items(page)
            print(f"Found {len(items)} visible cards.")
            current_snapshot = [clean_text(it.get("gsn", "")) for it in items if clean_text(it.get("gsn", ""))]
            if not items:
                print(f"WARN: empty cards list on page {page_no}, retrying page once.")
                try:
                    await page.reload(wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                    await wait_ready(page)
                    items = await extract_card_items(page)
                    print(f"Found {len(items)} visible cards after retry.")
                except Exception:
                    pass
                current_snapshot = [clean_text(it.get("gsn", "")) for it in items if clean_text(it.get("gsn", ""))]
            if cfg.debug:
                try:
                    Path("debug_page.html").write_text(await page.content(), encoding="utf-8")
                    print("DEBUG: saved debug_page.html")
                except Exception as ex:
                    print(f"DEBUG: failed to save debug_page.html | {ex}")

            # Keep listing URL so we can come back after detail extraction.
            listing_url = page.url

            async def return_to_listing() -> None:
                try:
                    back_btn = page.get_by_text("Back to Advanced Search", exact=False)
                    if await back_btn.count():
                        await back_btn.first.click(timeout=4000)
                        await wait_ready(page)
                    else:
                        await page.goto(listing_url, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                        await wait_ready(page)
                except Exception:
                    try:
                        await page.goto(listing_url, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                        await wait_ready(page)
                    except Exception:
                        pass

            for idx, item in enumerate(items, start=1):
                expected_gsn = clean_text(item.get("gsn", "")) or gsn_from_source(item.get("detail_url", ""))
                if expected_gsn and expected_gsn in seen_gsn:
                    print(f"Skipping duplicate GSN on listing: {expected_gsn}")
                    continue
                print(f"Opening card {idx}/{len(items)} | GSN={expected_gsn or 'NA'}")
                print(f"  detail_url={item.get('detail_url','')}")
                opened = False
                try:
                    item_idx = int(item.get("index", str(idx - 1)))
                except Exception:
                    item_idx = idx - 1

                for attempt in range(1, max(1, cfg.open_hard_retries) + 1):
                    if item.get("detail_url"):
                        opened = await open_card_detail(page, item, cfg.max_retries, cfg.fast_skip_on_miss)
                    if not opened:
                        opened = await open_card_by_index_click(page, listing_url, item_idx, expected_gsn)
                    if opened:
                        break

                    # Extra fallback routes by GSN only (without slug dependency).
                    if expected_gsn:
                        for u in [
                            f"https://www.guidestarindia.org/GSN-{expected_gsn}",
                            f"https://guidestarindia.org/GSN-{expected_gsn}",
                            f"https://www.guidestarindia.org/gsn-{expected_gsn}",
                            f"https://guidestarindia.org/gsn-{expected_gsn}",
                            f"https://www.guidestarindia.org/profile/gsn/{expected_gsn}",
                            f"https://guidestarindia.org/profile/gsn/{expected_gsn}",
                        ]:
                            try:
                                await page.goto(u, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                                await wait_ready(page)
                                if await is_real_detail_page(page):
                                    body = await get_all_text(page)
                                    body_gsn = gsn_from_source(body)
                                    url_gsn = gsn_from_source(page.url)
                                    if body_gsn and body_gsn != expected_gsn:
                                        continue
                                    if url_gsn and url_gsn != expected_gsn:
                                        continue
                                    opened = True
                                    break
                            except Exception:
                                continue
                    if opened:
                        break
                    if attempt < max(1, cfg.open_hard_retries):
                        await asyncio.sleep(0.8 * attempt)

                if not opened:
                    print("  -> open failed")
                    if cfg.debug:
                        print(f"  -> debug url after fail: {page.url}")
                    # On open failure, store only safe minimal row (avoid garbage field mapping).
                    safe_row = {k: "" for k in OUTPUT_COLUMNS}
                    safe_row["gsn"] = clean_text(expected_gsn)
                    safe_row["organisation name"] = valid_text(item.get("card_name", ""))
                    safe_row["contact source"] = valid_url(listing_url) if valid_url(listing_url) else listing_url
                    safe_row["status"] = "minimal"
                    if safe_row["organisation name"]:
                        rows.append(safe_row)
                        if expected_gsn:
                            seen_gsn.add(expected_gsn)
                        save_progress(rows, cfg.output_file)
                        print(f"  -> minimal row saved: {len(rows)}")
                    continue
                print(f"  -> landed_url={page.url}")
                if not await is_real_detail_page(page):
                    print("  -> not a valid detail page, skipped")
                    if cfg.debug:
                        print(f"  -> debug invalid page url: {page.url}")
                    await return_to_listing()
                    continue
                if "/search" in (page.url or "").lower():
                    print("  -> still on search page, skipped")
                    await return_to_listing()
                    continue
                if expected_gsn:
                    body = await get_all_text(page)
                    body_gsn = gsn_from_source(body)
                    url_gsn = gsn_from_source(page.url)
                    if body_gsn and body_gsn != expected_gsn:
                        print(f"  -> skipped mismatched page body_gsn={body_gsn} expected={expected_gsn}")
                        await return_to_listing()
                        continue
                    if url_gsn and url_gsn != expected_gsn:
                        print(f"  -> skipped mismatched page url_gsn={url_gsn} expected={expected_gsn}")
                        await return_to_listing()
                        continue

                detail = await extract_detail_fields(
                    page,
                    fallback_gsn=expected_gsn,
                    fallback_name=item.get("card_name", ""),
                )
                detail_gsn = clean_text(detail.get("gsn", "")) or gsn_from_source(detail.get("contact source", ""))
                if expected_gsn and detail_gsn and detail_gsn != expected_gsn:
                    print(f"  -> skipped mismatched extracted_gsn={detail_gsn} expected={expected_gsn}")
                    await return_to_listing()
                    continue
                if expected_gsn:
                    detail["gsn"] = expected_gsn
                reg_ok = bool(detail.get("registered_as"))
                city_ok = bool(detail.get("city/Area"))
                head_ok = bool(detail.get("head of organisation"))
                role_ok = bool(detail.get("role"))
                phone_ok = bool(detail.get("phone no."))
                email_ok = bool(detail.get("email"))
                web_ok = bool(detail.get("website"))
                print(
                    "  -> extracted:",
                    f"reg={reg_ok},",
                    f"city={city_ok},",
                    f"head={head_ok},",
                    f"role={role_ok},",
                    f"phone={phone_ok},",
                    f"email={email_ok},",
                    f"website={web_ok}",
                )
                if not any([reg_ok, city_ok, head_ok, role_ok, phone_ok, email_ok, web_ok]):
                    try:
                        dump_tag = expected_gsn or f"idx{idx}"
                        Path(f"debug_detail_{dump_tag}.html").write_text(await page.content(), encoding="utf-8")
                        Path(f"debug_detail_{dump_tag}.txt").write_text(await get_all_text(page), encoding="utf-8")
                        await page.screenshot(path=f"debug_detail_{dump_tag}.png", full_page=True)
                        print(f"  -> debug dumped: debug_detail_{dump_tag}.html/.txt/.png")
                    except Exception as ex:
                        print(f"  -> debug dump failed: {ex}")

                # If name missing, use card-level backup name.
                if not detail["organisation name"]:
                    detail["organisation name"] = item.get("card_name", "")
                detail["status"] = row_status(detail)

                rows.append(detail)
                if expected_gsn:
                    seen_gsn.add(expected_gsn)

                # Save progress after every organisation.
                save_progress(rows, cfg.output_file)
                print(f"  -> saved rows: {len(rows)}")

                # Return to listing for next card.
                await return_to_listing()

                await asyncio.sleep(cfg.wait_between_cards)

            if cfg.end_page is not None and page_no >= cfg.end_page:
                print(f"Reached end page ({cfg.end_page}). Stopping.")
                break

            if cfg.end_page is None and cfg.max_pages is not None and page_no >= cfg.max_pages:
                print(f"Reached max pages limit ({cfg.max_pages}). Stopping.")
                break

            moved = False
            for attempt in range(1, max(1, cfg.next_page_retries) + 1):
                moved = await goto_next_page(page)
                if moved:
                    break
                print(f"WARN: next-page move failed on page {page_no} (attempt {attempt}).")
                if attempt < max(1, cfg.next_page_retries):
                    try:
                        await page.goto(listing_url, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                        await wait_ready(page)
                        await asyncio.sleep(0.6 * attempt)
                    except Exception:
                        pass
            if not moved:
                target_page = page_no + 1
                print(f"WARN: trying direct jump to page {target_page} ...")
                moved = await goto_page_number(page, target_page)
                if not moved:
                    print("No next page. Done.")
                    break
            # Strict guard: increment only when next listing snapshot actually changes.
            changed = False
            for verify_try in range(1, 4):
                await asyncio.sleep(0.5)
                next_items = await extract_card_items(page)
                next_snapshot = [clean_text(it.get("gsn", "")) for it in next_items if clean_text(it.get("gsn", ""))]
                if next_snapshot and next_snapshot != current_snapshot:
                    changed = True
                    last_listing_snapshot = next_snapshot
                    break
                # If not changed, try one more pagination click before giving up.
                if verify_try < 3:
                    moved_retry = await goto_next_page(page)
                    if not moved_retry:
                        break
            if not changed:
                print("WARN: next page did not change card snapshot; stopping to avoid duplicates.")
                break
            page_no += 1

        # De-duplicate by GSN before second pass so we enrich one canonical row per org.
        rows = merge_rows_by_gsn(rows)
        save_progress(rows, cfg.output_file)

        # Second-pass recovery for partial rows only (skip minimal on resume).
        print("Starting second-pass recovery for incomplete rows ...")
        for i, row in enumerate(rows):
            st = clean_text(str(row.get("status", ""))).lower()
            if st != "partial":
                continue
            src = clean_text(str(row.get("contact source", "")))
            gsn = gsn_from_source(src)
            if not gsn:
                continue
            org_name = clean_text(str(row.get("organisation name", "")))
            probe_urls: list[str] = []

            # Prefer existing source URL first when it already looks like a profile route.
            if is_profile_url(src):
                probe_urls.append(src)

            # Same candidate strategy as first-pass (name/case variants).
            slug_variants = slug_hints_from_name(org_name) if org_name else []
            for s in slug_variants:
                if not s:
                    continue
                probe_urls.append(f"https://www.guidestarindia.org/GSN-{gsn}/{s}")
                probe_urls.append(f"https://guidestarindia.org/GSN-{gsn}/{s}")

            # Numeric/profile fallbacks.
            probe_urls.extend(
                [
                    f"https://www.guidestarindia.org/GSN-{gsn}",
                    f"https://guidestarindia.org/GSN-{gsn}",
                    f"https://www.guidestarindia.org/gsn-{gsn}",
                    f"https://guidestarindia.org/gsn-{gsn}",
                    f"https://www.guidestarindia.org/profile/gsn/{gsn}",
                    f"https://guidestarindia.org/profile/gsn/{gsn}",
                ]
            )
            # De-duplicate candidates, preserve order.
            uniq_probe: list[str] = []
            seen_probe: set[str] = set()
            for u in probe_urls:
                if u and u not in seen_probe:
                    uniq_probe.append(u)
                    seen_probe.add(u)
            probe_urls = uniq_probe
            opened = False
            for _pass in range(2):
                for u in probe_urls:
                    try:
                        await page.goto(u, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                        await wait_ready(page)
                        if await is_real_detail_page(page):
                            opened = True
                            break
                    except Exception:
                        continue
                if opened:
                    break
            if not opened:
                continue
            try:
                patched = await extract_detail_fields(page, fallback_gsn=gsn, fallback_name=org_name)
                # keep previously scraped non-empty values, fill blanks from second pass.
                for col in OUTPUT_COLUMNS:
                    old_v = clean_text(str(row.get(col, "")))
                    new_v = clean_text(str(patched.get(col, "")))
                    if not old_v and new_v:
                        row[col] = new_v
                row["status"] = row_status(row)
                rows[i] = row
                save_progress(rows, cfg.output_file)
            except Exception:
                continue

        # Final de-dup + normalization pass.
        rows = merge_rows_by_gsn(rows)

        # Final save
        save_progress(rows, cfg.output_file)
        print(f"Completed. Total rows: {len(rows)}")
        await context.close()
        await browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="GuideStar scraper")
    parser.add_argument("--page-range", type=str, default="", help="Example: 20-40")
    parser.add_argument("--start-page", type=int, default=1, help="Start page number")
    parser.add_argument("--end-page", type=int, default=0, help="End page number (inclusive)")
    parser.add_argument("--output-file", type=str, default="", help="Existing/new XLSX file path to use")
    parser.add_argument("--no-resume", action="store_true", help="Ignore existing output file")
    parser.add_argument("--interactive", action="store_true", help="Ask for page range input")
    args = parser.parse_args()

    start_page = max(1, int(args.start_page or 1))
    end_page: int | None = int(args.end_page) if int(args.end_page or 0) > 0 else None

    rng = (args.page_range or "").strip()
    if args.interactive or (not rng and int(args.start_page or 1) == 1 and int(args.end_page or 0) == 0):
        user_rng = input("Enter page range (example 1-10): ").strip()
        if user_rng:
            rng = user_rng

    if rng:
        m = re.fullmatch(r"\s*(\d+)\s*-\s*(\d+)\s*", rng)
        if not m:
            raise ValueError("Invalid --page-range. Use format like 20-40")
        start_page = max(1, int(m.group(1)))
        end_page = int(m.group(2))
        if end_page < start_page:
            raise ValueError("Invalid --page-range: end page must be >= start page")

    if (args.output_file or "").strip():
        output_file = args.output_file.strip()
    else:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = f"guidestar_scraped_data_{start_page}_{end_page or 'till_end'}_{ts}.xlsx"

    cfg = Config(
        start_page=start_page,
        end_page=end_page,
        output_file=output_file,
        resume_from_output=not args.no_resume,
    )
    asyncio.run(run_scraper(cfg))
