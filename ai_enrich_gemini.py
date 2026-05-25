
from __future__ import annotations

import argparse
import glob
import json
import os
import re
from pathlib import Path
from typing import Any
from urllib.parse import urlencode
from urllib.request import Request, urlopen

import pandas as pd
from dotenv import load_dotenv

load_dotenv()


TARGET_COLUMNS = [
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


def clean_text(v: Any) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()


def clean_url(v: Any) -> str:
    s = clean_text(v)
    if not s:
        return ""
    if s.startswith("//"):
        s = "https:" + s
    if re.match(r"^www\.", s, flags=re.IGNORECASE):
        s = "https://" + s
    # Accept plain domains like example.org/path and normalize to https://
    if not re.match(r"^https?://", s, flags=re.IGNORECASE):
        if re.match(r"^[a-z0-9][a-z0-9.-]*\.[a-z]{2,}([/?#].*)?$", s, flags=re.IGNORECASE):
            s = "https://" + s
        else:
            return ""
    return s


def latest_excel_recursive() -> str:
    files = glob.glob("**/*.xlsx", recursive=True)
    files = [
        f
        for f in files
        if "gemini_enriched" not in f.lower() and "final_cleaned" not in f.lower() and "~$" not in Path(f).name
    ]
    if not files:
        raise FileNotFoundError("No .xlsx found in workspace.")
    return max(files, key=os.path.getmtime)


def gsn_from_text(src: str) -> str:
    m = re.search(r"GSN[-/]?(\d+)", clean_text(src), flags=re.IGNORECASE)
    return m.group(1) if m else ""


def status_for_row(row: dict[str, str]) -> str:
    must = ["organisation name", "registered_as", "city/Area", "phone no.", "email", "website"]
    filled = sum(1 for c in must if clean_text(row.get(c, "")))
    if filled >= 5:
        return "complete"
    if filled >= 2:
        return "partial"
    return "minimal"


def is_invalid_city_area(v: Any) -> bool:
    s = clean_text(v).lower()
    if not s:
        return True
    # Common mis-mapped values seen in scraped sheets
    bad_tokens = ["program", "programme", "compensation", "institution", "role"]
    return any(tok in s for tok in bad_tokens)


def is_invalid_role(v: Any) -> bool:
    s = clean_text(v).lower()
    if not s:
        return True
    # Non-role phrases that commonly leak from scraped sections.
    bad_tokens = [
        "compensation",
        "institutionalised",
        "no data provided",
        "program",
        "programme",
        "section",
    ]
    return any(tok in s for tok in bad_tokens)


def extract_json(text: str) -> dict[str, str]:
    m = re.search(r"\{.*\}", clean_text(text), flags=re.DOTALL)
    if not m:
        return {}
    try:
        obj = json.loads(m.group(0))
    except Exception:
        return {}
    if not isinstance(obj, dict):
        return {}
    return {clean_text(k): clean_text(v) for k, v in obj.items()}


def call_gemini(api_key: str, prompt: str) -> dict[str, str]:
    base_url = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        "gemini-1.5-flash:generateContent"
    )
    url = f"{base_url}?{urlencode({'key': api_key})}"
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.0},
    }
    req = Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urlopen(req, timeout=90) as resp:
        raw = resp.read().decode("utf-8", errors="ignore")
    data = json.loads(raw)
    parts = data.get("candidates", [{}])[0].get("content", {}).get("parts", [{}])
    text = clean_text(parts[0].get("text", "")) if parts else ""
    return extract_json(text)


def fetch_profile_text(url: str) -> str:
    try:
        req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urlopen(req, timeout=45) as resp:
            html = resp.read().decode("utf-8", errors="ignore")
        text = re.sub(r"<script[\s\S]*?</script>", " ", html, flags=re.IGNORECASE)
        text = re.sub(r"<style[\s\S]*?</style>", " ", text, flags=re.IGNORECASE)
        text = re.sub(r"<[^>]+>", " ", text)
        text = re.sub(r"\s+", " ", text).strip()
        return text[:30000]
    except Exception:
        return ""


def canonicalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    cmap: dict[str, str] = {}
    for col in df.columns:
        l = clean_text(col).lower()
        if "gsn" in l:
            cmap[col] = "gsn"
        elif "organ" in l and "name" in l:
            cmap[col] = "organisation name"
        elif "register" in l and "as" in l:
            cmap[col] = "registered_as"
        elif "city" in l or "area" in l:
            cmap[col] = "city/Area"
        elif "head" in l and ("org" in l or "organisation" in l):
            cmap[col] = "head of organisation"
        elif l == "role":
            cmap[col] = "role"
        elif "phone" in l:
            cmap[col] = "phone no."
        elif "email" in l:
            cmap[col] = "email"
        elif "website" in l:
            cmap[col] = "website"
        elif "facebook" in l:
            cmap[col] = "facebook"
        elif "instagram" in l:
            cmap[col] = "instagram"
        elif "linkedin" in l:
            cmap[col] = "linkedin"
        elif "contact" in l and "source" in l:
            cmap[col] = "contact source"
        elif "status" in l:
            cmap[col] = "status"
    out = df.rename(columns=cmap)
    for c in TARGET_COLUMNS:
        if c not in out.columns:
            out[c] = ""
    out = out[TARGET_COLUMNS].fillna("")
    return out


def dedupe_by_gsn(df: pd.DataFrame) -> pd.DataFrame:
    rows = df.to_dict(orient="records")
    best: dict[str, dict[str, str]] = {}
    no_gsn: list[dict[str, str]] = []
    for r in rows:
        rr = {k: clean_text(v) for k, v in r.items()}
        g = rr.get("gsn") or gsn_from_text(rr.get("contact source", ""))
        if not g:
            no_gsn.append(rr)
            continue
        rr["gsn"] = g
        if g not in best:
            best[g] = rr
            continue
        cur = best[g]
        for c in TARGET_COLUMNS:
            if not clean_text(cur.get(c, "")) and clean_text(rr.get(c, "")):
                cur[c] = rr[c]
        cur["status"] = status_for_row(cur)
        best[g] = cur
    merged = list(best.values()) + no_gsn
    for r in merged:
        if not r.get("gsn"):
            r["gsn"] = gsn_from_text(r.get("contact source", ""))
        if is_invalid_role(r.get("role", "")):
            r["role"] = ""
        for url_col in ["website", "facebook", "instagram", "linkedin", "contact source"]:
            r[url_col] = clean_url(r.get(url_col, ""))
        r["status"] = status_for_row(r)
    return pd.DataFrame(merged, columns=TARGET_COLUMNS)


def pick_profile_url(row: dict[str, str]) -> str:
    src = clean_text(row.get("contact source", ""))
    if "GSN-" in src.upper():
        return src
    g = clean_text(row.get("gsn", "")) or gsn_from_text(src)
    if g:
        return f"https://www.guidestarindia.org/GSN-{g}"
    return ""


def slugify_name(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "", clean_text(name))


def acronym_from_name(name: str) -> str:
    words = [w for w in re.split(r"[^A-Za-z]+", clean_text(name)) if w]
    if len(words) < 2:
        return ""
    ac = "".join(w[0].upper() for w in words if w and w[0].isalpha())
    return ac if 2 <= len(ac) <= 10 else ""


def profile_url_candidates(row: dict[str, str]) -> list[str]:
    src = clean_text(row.get("contact source", ""))
    g = clean_text(row.get("gsn", "")) or gsn_from_text(src)
    if not g:
        return []
    cands: list[str] = []
    # 1) existing source first
    if "GSN-" in src.upper():
        cands.append(src)
    # 2) canonical numeric route
    cands.extend([
        f"https://www.guidestarindia.org/GSN-{g}",
        f"https://guidestarindia.org/GSN-{g}",
    ])
    # 3) name slug and abbreviation slug
    org = clean_text(row.get("organisation name", ""))
    slug = slugify_name(org)
    acro = acronym_from_name(org)
    if slug:
        cands.extend([
            f"https://www.guidestarindia.org/GSN-{g}/{slug}",
            f"https://guidestarindia.org/GSN-{g}/{slug}",
        ])
    if acro:
        cands.extend([
            f"https://www.guidestarindia.org/GSN-{g}/{acro}",
            f"https://guidestarindia.org/GSN-{g}/{acro}",
        ])
    # unique preserve order
    out: list[str] = []
    seen: set[str] = set()
    for u in cands:
        if u and u not in seen:
            out.append(u)
            seen.add(u)
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="Gemini enrich + clean Excel")
    parser.add_argument("--input", type=str, default="", help="Optional input xlsx path")
    args = parser.parse_args()

    api_key = clean_text(os.getenv("GEMINI_API_KEY", ""))
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY not set.")

    in_file = args.input.strip() or latest_excel_recursive()
    df = pd.read_excel(in_file)
    df = canonicalize_columns(df)
    df = dedupe_by_gsn(df)

    updated = 0
    for idx, rec in df.iterrows():
        row = {c: clean_text(rec.get(c, "")) for c in TARGET_COLUMNS}
        if status_for_row(row) == "complete":
            continue
        candidates = profile_url_candidates(row)
        if not candidates:
            continue
        profile_url = ""
        page_text = ""
        for u in candidates:
            txt = fetch_profile_text(u)
            # Reject listing/search text if wrong route opened.
            if txt and "Discover nonprofits by using the search field above" not in txt:
                profile_url = u
                page_text = txt
                break
        if not page_text:
            continue
        prompt = f"""
Extract ONLY facts from this profile text. Do not guess.
Return STRICT JSON only with keys:
organisation name, registered_as, city/Area, head of organisation, role, phone no., email, website, facebook, instagram, linkedin
If a field is not found, return empty string.

Profile URL: {profile_url}
Profile text:
{page_text}
"""
        try:
            out = call_gemini(api_key, prompt)
        except Exception:
            continue
        if not out:
            continue
        changed = False
        for c in [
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
        ]:
            current_val = clean_text(df.at[idx, c])
            new_val = clean_text(out.get(c, ""))
            should_replace_city = c == "city/Area" and is_invalid_city_area(current_val)
            should_replace_role = c == "role" and is_invalid_role(current_val)
            if (not current_val or should_replace_city or should_replace_role) and new_val:
                df.at[idx, c] = clean_text(out.get(c, ""))
                changed = True
        if changed:
            # normalize urls after update
            for ucol in ["website", "facebook", "instagram", "linkedin"]:
                df.at[idx, ucol] = clean_url(df.at[idx, ucol])
            cur = {c: clean_text(df.at[idx, c]) for c in TARGET_COLUMNS}
            df.at[idx, "status"] = status_for_row(cur)
            updated += 1

    df = dedupe_by_gsn(df)
    out_file = Path(in_file).with_name(Path(in_file).stem + "_final_cleaned.xlsx")
    df.to_excel(out_file, index=False)
    print(f"Input: {in_file}")
    print(f"Updated rows by AI: {updated}")
    print(f"Output: {out_file}")


if __name__ == "__main__":
    main()
