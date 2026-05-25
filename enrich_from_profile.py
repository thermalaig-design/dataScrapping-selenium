from __future__ import annotations

import argparse
import asyncio
import re
from pathlib import Path

import pandas as pd
from playwright.async_api import async_playwright

from test import Config, extract_detail_fields, is_real_detail_page, wait_ready


def clean_text(v: object) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()


COLS = [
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


def gsn_from_text(v: str) -> str:
    m = re.search(r"GSN[-/]?(\d+)", clean_text(v), flags=re.IGNORECASE)
    return m.group(1) if m else ""


def row_status(row: dict[str, str]) -> str:
    must = ["organisation name", "registered_as", "city/Area", "phone no.", "email", "website"]
    filled = sum(1 for c in must if clean_text(row.get(c, "")))
    if filled >= 5:
        return "complete"
    if filled >= 2:
        return "partial"
    return "minimal"


async def find_gsn_by_org_name(page, org_name: str, timeout_ms: int) -> str:
    q = clean_text(org_name)
    if not q:
        return ""
    try:
        await page.goto("https://guidestarindia.org/search", wait_until="domcontentloaded", timeout=timeout_ms)
        await wait_ready(page)
    except Exception:
        return ""

    try:
        box = page.locator("input[placeholder*='Enter organisation name'], input[placeholder*='GSN'], input[type='text']").first
        await box.fill("")
        await box.fill(q)
        btn = page.locator("button:has-text('Search')")
        if await btn.count():
            await btn.first.click(timeout=6000)
        await page.wait_for_selector("text=GuideStar Number", timeout=12000)
    except Exception:
        return ""

    try:
        cards = page.locator(
            "xpath=//*[self::div or self::article or self::section][.//*[contains(.,'GuideStar Number')]]"
        )
        total = await cards.count()
        for i in range(min(total, 5)):
            txt = clean_text(await cards.nth(i).inner_text())
            m = re.search(r"GSN\D*(\d+)", txt, flags=re.IGNORECASE)
            if m:
                return m.group(1)
    except Exception:
        return ""
    return ""


async def enrich_file(path: str) -> str:
    df = pd.read_excel(path)
    for c in COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[COLS].fillna("")

    cfg = Config()
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=True)
        ctx = await browser.new_context(viewport={"width": 1600, "height": 1000})
        page = await ctx.new_page()

        for i, rec in df.iterrows():
            row = {c: clean_text(rec.get(c, "")) for c in COLS}
            gsn = row.get("gsn") or gsn_from_text(row.get("contact source", ""))
            if not gsn:
                gsn = await find_gsn_by_org_name(page, row.get("organisation name", ""), cfg.timeout_ms)
                if gsn:
                    df.at[i, "gsn"] = gsn
            if not gsn:
                continue
            profile_urls = [
                f"https://www.guidestarindia.org/GSN-{gsn}",
                f"https://guidestarindia.org/GSN-{gsn}",
                f"https://www.guidestarindia.org/profile/gsn/{gsn}",
                f"https://guidestarindia.org/profile/gsn/{gsn}",
            ]
            opened = False
            for u in profile_urls:
                try:
                    await page.goto(u, wait_until="domcontentloaded", timeout=cfg.timeout_ms)
                    await wait_ready(page)
                    if await is_real_detail_page(page):
                        opened = True
                        break
                except Exception:
                    continue
            if not opened:
                continue

            try:
                det = await extract_detail_fields(page)
            except Exception:
                continue

            # Prefer extracted canonical values; fill blanks first.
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
                new_v = clean_text(det.get(c, ""))
                if new_v:
                    # overwrite if old value empty or clearly bad/truncated token
                    old_v = clean_text(df.at[i, c])
                    if not old_v or old_v.lower() in {"nan", "none", "-", "na", "n/a"} or (c.endswith("website") and "http" not in old_v.lower()):
                        df.at[i, c] = new_v
            df.at[i, "gsn"] = gsn
            if clean_text(det.get("contact source", "")):
                df.at[i, "contact source"] = clean_text(det["contact source"])

            cur = {c: clean_text(df.at[i, c]) for c in COLS}
            df.at[i, "status"] = row_status(cur)

        await ctx.close()
        await browser.close()

    out = str(Path(path).with_name(Path(path).stem + "_profile_fixed.xlsx"))
    df.to_excel(out, index=False)
    return out


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="Input xlsx path")
    args = ap.parse_args()
    out = asyncio.run(enrich_file(args.input))
    print(out)


if __name__ == "__main__":
    main()
def clean_text(v: object) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()
