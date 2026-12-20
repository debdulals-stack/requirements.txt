import asyncio
import csv
import json
import math
import os
import re
import smtplib
import time
from collections import defaultdict
from datetime import datetime, date
from email.message import EmailMessage

import gspread
import openpyxl
from google.oauth2.service_account import Credentials
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from playwright.async_api import async_playwright

# --- Configuration ---
EXCEL_FILE = "prices.xlsx"
INPUT_CSV = "input_urls.csv"
SHEET_NAME = "Sheet1"
EXEC_SHEET = "Executive_Summary"
INSIGHTS_SHEET = "CX_Insights"
BRAND_SHEET = "Brand_Summary"
AUDIT_SHEET = "Bank_Offer_Audit"

GOOGLE_SHEET_URL = "https://docs.google.com/spreadsheets/d/1HJRo9UGBg7Dm2LyyALhwlgfLCgWa30_dHB7uyMqZ9dY/edit"

PINCODE = "560037"
BROWSER_CHANNEL = "chrome"   # Used locally only; GitHub Actions uses bundled Chromium
HEADLESS = True              # Set False to visually watch the drawer click
CONCURRENCY = 5              # 4–6 is safe locally; lower to 2 if GitHub IP gets throttled
CHECK_AZ_DRAWER = True
RETRIES = 2
DEBUG_OFFERS = False         # Set True to save raw drawer text to debug_az_offers.txt

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()


# ---------------------------------------------------------------------------
# Utility & Parsing Helpers
# ---------------------------------------------------------------------------

def clean_price(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else round(float(value), 2)
    m = re.search(r"(\d[\d,]*(?:\.\d{1,2})?)", str(value))
    if not m:
        return None
    num = float(m.group(1).replace(",", ""))
    return int(num) if num.is_integer() else round(num, 2)


def parse_int_safe(val, default=0):
    if val is None or val == "":
        return default
    try:
        return int(re.sub(r"[^\d]", "", str(val)))
    except Exception:
        return default


def parse_float_safe(val, default=0.0):
    if val is None or val == "":
        return default
    try:
        m = re.search(r"\d+(?:\.\d+)?", str(val))
        return float(m.group(0)) if m else default
    except Exception:
        return default


def parse_delivery_days(delivery_text: str):
    if not delivery_text or any(k in delivery_text.lower() for k in ("not found", "error")):
        return None
    t = delivery_text.lower().strip()
    today = date.today()
    if "today" in t:
        return 0
    if "tomorrow" in t:
        return 1

    m = re.search(
        r"(\d{1,2})\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*",
        t,
    )
    if m:
        day_num = int(m.group(1))
        mon_str = m.group(2)[:3]
        month_map = {
            "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
            "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
        }
        mon_num = month_map.get(mon_str)
        if mon_num:
            try:
                target = date(today.year, mon_num, day_num)
                if (target - today).days < -180:
                    target = date(today.year + 1, mon_num, day_num)
                delta = (target - today).days
                return max(delta, 0)
            except ValueError:
                return None
    return None


def extract_best_delivery_date(raw_text: str):
    if not raw_text:
        return "Not Found", None
    text = re.sub(r"\s+", " ", raw_text).strip()
    date_pattern = (
        r"(?:Tomorrow(?:\s+\d{1,2}\s*(?:am|pm)\s*-\s*\d{1,2}\s*(?:am|pm))?|"
        r"Today(?:\s+\d{1,2}\s*(?:am|pm)\s*-\s*\d{1,2}\s*(?:am|pm))?|"
        r"(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),?\s+\d{1,2}\s+[A-Za-z]+(?:,?\s+\d{1,2}\s*(?:am|pm)\s*-\s*\d{1,2}\s*(?:am|pm))?|"
        r"\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*)"
    )
    matches = re.findall(date_pattern, text, re.I)
    if not matches:
        return text[:90], parse_delivery_days(text)

    best_label = matches[0].strip()
    best_days = parse_delivery_days(best_label)
    for m_str in matches[1:]:
        d = parse_delivery_days(m_str)
        if d is not None and (best_days is None or d < best_days):
            best_days = d
            best_label = m_str.strip()
    return best_label, best_days


def parse_coupon_details(coupon_text: str, fsp: float):
    if not coupon_text or coupon_text.lower() == "none":
        return "None", 0.0, "None"

    txt = re.sub(r"\s+", " ", coupon_text).strip()
    is_prime = bool(re.search(r"\bprime\b", txt, re.I))
    if re.search(r"subscribe\s*&\s*save", txt, re.I) and "coupon" not in txt.lower():
        return "None", 0.0, "None"

    m_flat = re.search(r"(?:apply|save|extra|flat|with\s+coupon)?\s*(?:₹|INR|Rs\.?)\s*([\d,]+(?:\.\d{1,2})?)", txt, re.I)
    m_pct = re.search(r"(\d{1,2})\s*%\s*(?:off|coupon|discount|savings?)?", txt, re.I)
    m_cap = re.search(r"(?:up\s*to|upto)\s*(?:₹|INR|Rs\.?)\s*([\d,]+)", txt, re.I)

    disc = 0.0
    c_type = "Prime Exclusive" if is_prime else "Standard Coupon"

    if m_pct and "%" in txt and fsp:
        pct = float(m_pct.group(1))
        if 1 <= pct <= 50:
            disc = round(fsp * pct / 100.0, 2)
            if m_cap:
                disc = min(disc, float(m_cap.group(1).replace(",", "")))
            c_type = "Prime % Coupon" if is_prime else "% Coupon"
    if m_flat and disc == 0.0:
        disc = float(m_flat.group(1).replace(",", ""))

    if disc == 0.0 and not re.search(r"coupon|prime", txt, re.I):
        return "None", 0.0, "None"

    return txt[:160], disc, c_type


def ai_parse_az_coupon_if_needed(raw_coupon_text: str, fsp: float):
    if not GEMINI_API_KEY or not raw_coupon_text:
        return None
    try:
        import urllib.request
        prompt = (
            f"Extract the single-unit coupon or Prime coupon discount for a product with FSP INR {fsp}. "
            "Ignore Subscribe & Save and multi-unit B2B offers. "
            "Return ONLY valid JSON: "
            '{"has_coupon": true/false, "coupon_type": "Standard/Prime/Percentage/None", "discount_inr": number, "summary": "short text"}\n'
            f"TEXT: {raw_coupon_text[:500]}"
        )
        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={GEMINI_API_KEY}"
        req_body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
        req = urllib.request.Request(url, data=req_body, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            out = json.loads(resp.read().decode("utf-8"))
            txt = out["candidates"][0]["content"]["parts"][0]["text"].strip()
            m_json = re.search(r"\{.*\}", txt, re.S)
            if m_json:
                return json.loads(m_json.group(0))
    except Exception:
        return None
    return None


def compute_discount_for_fsp(text: str, fsp: float) -> float:
    if not fsp:
        return 0.0
    m_flat = re.search(r"flat\s+(?:INR|₹|Rs\.?)\s*([\d,]+(?:\.\d{1,2})?)", text, re.I)
    if m_flat:
        return float(m_flat.group(1).replace(",", ""))
    m_pct = re.search(
        r"(\d{1,2})%\s*(?:instant\s*)?(?:discount|cashback).*?(?:up\s*to|upto)\s*(?:INR|₹|Rs\.?)\s*([\d,]+)",
        text, re.I,
    )
    if m_pct:
        pct, cap = float(m_pct.group(1)), float(m_pct.group(2).replace(",", ""))
        return min(round(fsp * pct / 100, 2), cap)
    m_upto = re.search(r"(?:up\s*to|upto)\s*(?:INR|₹|Rs\.?)\s*([\d,]+)", text, re.I)
    if m_upto and "discount" in text.lower():
        return float(m_upto.group(1).replace(",", ""))
    m_off = re.search(r"(?:₹|INR|Rs\.?)\s*([\d,]+)\s*off", text, re.I)
    if m_off:
        return float(m_off.group(1).replace(",", ""))
    return 0.0


def detect_offer_type(text: str) -> str:
    t = text.lower()
    if "no cost emi" in t:
        return "No Cost EMI"
    if "emi" in t:
        return "EMI Instant Discount"
    if "cashback" in t:
        return "Cashback"
    return "Non-EMI Instant Discount"


def detect_bank_name(text: str) -> str:
    banks = [
        "Punjab National", "PNB", "IDFC First", "IDFC", "HDFC Bank", "HDFC",
        "SBI", "ICICI", "Axis Bank", "Axis", "Kotak", "IndusInd", "RBL",
        "HSBC", "Yes Bank", "Federal", "Canara", "Bank of Baroda", "BOB",
        "OneCard", "Amex", "American Express", "Citi", "Flipkart Axis", "Amazon Pay",
    ]
    for b in banks:
        if re.search(rf"\b{re.escape(b)}\b", text, re.I):
            return b
    return "Other/Select Bank"


# ---------------------------------------------------------------------------
# Scraping Layer
# ---------------------------------------------------------------------------

async def extract_json_ld_product(page):
    info = {"price": None, "rating": None, "reviews": None, "brand": ""}
    try:
        scripts = await page.evaluate("""() =>
            Array.from(document.querySelectorAll('script[type="application/ld+json"]'))
                 .map(s => s.textContent || '')
        """)
        for raw in scripts:
            try:
                data = json.loads(raw)
            except Exception:
                continue
            items = data if isinstance(data, list) else [data]
            for item in items:
                if not isinstance(item, dict):
                    continue
                if "@graph" in item and isinstance(item["@graph"], list):
                    items.extend(item["@graph"])
                    continue
                if item.get("@type") == "Product":
                    offers = item.get("offers")
                    if isinstance(offers, dict):
                        p = offers.get("price") or offers.get("lowPrice")
                        if p:
                            info["price"] = clean_price(p)
                    elif isinstance(offers, list) and offers:
                        p = offers[0].get("price") or offers[0].get("lowPrice")
                        if p:
                            info["price"] = clean_price(p)
                    agg = item.get("aggregateRating")
                    if isinstance(agg, dict):
                        info["rating"] = agg.get("ratingValue")
                        info["reviews"] = agg.get("reviewCount")
                    brand = item.get("brand")
                    if isinstance(brand, dict):
                        info["brand"] = str(brand.get("name", "")).strip()
                    elif isinstance(brand, str):
                        info["brand"] = brand.strip()
    except Exception:
        pass
    return info


async def block_heavy_resources(route):
    if route.request.resource_type in ("image", "media", "font"):
        await route.abort()
    else:
        await route.continue_()


async def warmup_amazon_pincode(context, sample_url: str, pincode: str):
    if not pincode or not sample_url:
        return
    page = await context.new_page()
    await page.route("**/*", block_heavy_resources)
    try:
        await page.goto(sample_url, wait_until="domcontentloaded", timeout=30000)
        loc_btn = page.locator("#nav-global-location-popover-link").first
        if await loc_btn.count() > 0:
            await loc_btn.click(timeout=3000)
            await page.wait_for_timeout(800)
            pin_input = page.locator("#GLUXZipUpdateInput").first
            if await pin_input.count() > 0:
                await pin_input.fill(pincode)
                await page.locator("#GLUXZipUpdate input[type='submit'], #GLUXZipUpdate button").first.click(timeout=3000)
                await page.wait_for_timeout(1200)
                done_btn = page.locator("button[name='glowDoneButton'], .a-popover-footer input[type='submit']").first
                if await done_btn.count() > 0:
                    await done_btn.click(timeout=2000)
                await page.wait_for_timeout(1000)
        print(f"Amazon pincode warmed up: {pincode}")
    except Exception:
        print("Warning: Could not pre-set Amazon pincode; continuing.")
    finally:
        await page.close()


async def extract_amazon_drawer_offers(page, fsp: float):
    audit_rows = []
    eligible_non_emi = []
    eligible_emi = []
    ineligible_count = 0
    best_non_emi_disc = 0.0
    best_emi_disc = 0.0

    inline_bank_txt = await page.evaluate("""() => {
        const el = document.querySelector('#itembox-InstantBankDiscount');
        return el ? el.innerText.replace(/\\s+/g, ' ').trim() : '';
    }""")

    click_targets = [
        "#itembox-InstantBankDiscount a.vsx-offers-desktop-lv__detail-link",
        "#itembox-InstantBankDiscount a",
        "#itembox-InstantBankDiscount span:has-text('offer')",
        "#itembox-InstantBankDiscount",
        "div.offers-items:has-text('Bank Offer') a",
        "div.offers-items:has-text('Bank Offer')",
        "span:has-text('Bank Offer')",
    ]
    clicked = False
    for sel in click_targets:
        loc = page.locator(sel).first
        if await loc.count() > 0:
            try:
                await loc.scroll_into_view_if_needed(timeout=2000)
                await loc.click(timeout=3000)
                clicked = True
                break
            except Exception:
                continue

    drawer_text = ""
    if clicked:
        for _ in range(10):
            await page.wait_for_timeout(500)
            drawer_text = await page.evaluate("""() => {
                const selectors = [
                    '#vsx-offers-desktop-lv__main',
                    '#vsx-offers-desktop-lv',
                    '.a-popover-content',
                    '.a-popover-wrapper',
                    'div[role="dialog"]',
                    '#sopp-offers-modal'
                ];
                let best = '';
                for (const s of selectors) {
                    const els = document.querySelectorAll(s);
                    for (const el of els) {
                        const st = window.getComputedStyle(el);
                        if (st.display === 'none' || st.visibility === 'hidden') continue;
                        const txt = (el.innerText || '').trim();
                        if (/(Instant Discount|Minimum purchase|Offer\\s+1\\b|Bank Offer)/i.test(txt) && txt.length > best.length && txt.length < 20000) {
                            best = txt;
                        }
                    }
                }
                return best;
            }""")
            if drawer_text and re.search(r"(Offer\s+1\b|Minimum purchase|Instant Discount)", drawer_text, re.I) and len(drawer_text) > 120:
                break

    if DEBUG_OFFERS and drawer_text:
        with open("debug_az_offers.txt", "a", encoding="utf-8") as df:
            df.write(f"\n=== FSP {fsp} ===\n{drawer_text[:1500]}\n")

    if drawer_text:
        if re.search(r"Offer\s+\d+\b", drawer_text, re.I):
            parts = re.split(r"(?=Offer\s+\d+\b)", drawer_text)
        else:
            parts = re.split(r"(?=Additional\s+flat|\d{1,2}%\s+Instant\s+Discount)", drawer_text, flags=re.I)

        seen = set()
        for raw in parts:
            txt = re.sub(r"\s+", " ", raw)
            txt = re.sub(r"See details\s*>?", "", txt, flags=re.I).strip()
            if not re.search(r"(Instant Discount|Cashback|No Cost EMI|discount on|off)", txt, re.I):
                continue
            if len(txt) < 20:
                continue
            key = txt[:90]
            if key in seen:
                continue
            seen.add(key)

            m_min = re.search(
                r"Minimum purchase value\s*(?:INR|₹|Rs\.?)\s*([\d,]+(?:\.\d{1,2})?)",
                txt, re.I,
            )
            min_val = float(m_min.group(1).replace(",", "")) if m_min else 0.0
            offer_type = detect_offer_type(txt)
            bank_name = detect_bank_name(txt)
            disc = compute_discount_for_fsp(txt, fsp)

            if fsp and min_val > fsp:
                ineligible_count += 1
                eligible_flag = "NO"
                reason = f"Min cart ₹{int(min_val):,} > FSP ₹{int(fsp):,}"
                eff_disc = 0.0
            else:
                eligible_flag = "YES"
                reason = "Eligible on single unit"
                eff_disc = disc
                if "EMI" in offer_type:
                    eligible_emi.append(f"{bank_name}: ₹{int(eff_disc)} ({offer_type})")
                    if eff_disc > best_emi_disc:
                        best_emi_disc = eff_disc
                else:
                    eligible_non_emi.append(f"{bank_name}: ₹{int(eff_disc)} ({offer_type})")
                    if eff_disc > best_non_emi_disc:
                        best_non_emi_disc = eff_disc

            audit_rows.append({
                "platform": "Amazon",
                "bank": bank_name,
                "type": offer_type,
                "min_cart": min_val,
                "disc": eff_disc,
                "eligible": eligible_flag,
                "reason": reason,
                "raw": txt[:200],
            })

    if not audit_rows and inline_bank_txt:
        audit_rows.append({
            "platform": "Amazon",
            "bank": detect_bank_name(inline_bank_txt),
            "type": "Inline Summary (Drawer Pending)",
            "min_cart": 0,
            "disc": 0.0,
            "eligible": "CHECK",
            "reason": "Drawer did not expand; captured inline card",
            "raw": inline_bank_txt[:200],
        })

    try:
        close_btn = page.locator("button[data-action='a-popover-close'], .a-icon-close, button[aria-label='Close']").first
        if await close_btn.count() > 0:
            await close_btn.click(timeout=1500)
    except Exception:
        pass

    return audit_rows, eligible_non_emi, eligible_emi, ineligible_count, best_non_emi_disc, best_emi_disc, inline_bank_txt


async def scrape_amazon(context, url: str):
    empty = {
        "brand": "", "price": None, "coupon": "None", "coupon_val": 0.0, "coupon_type": "None",
        "delivery": "Not Found", "delivery_fastest": "Not Found", "delivery_days": None,
        "bank_offer": "No Eligible Offer", "best_bank_disc": 0.0, "best_emi_disc": 0.0,
        "ineligible_offers": 0, "ncemi": "No", "rating": None, "reviews": None,
        "videos": 0, "variants": 0, "trust_badges": [], "bought_past_month": "",
        "audit_offers": [],
    }
    for attempt in range(1, RETRIES + 1):
        data = dict(empty, trust_badges=[], audit_offers=[])
        page = await context.new_page()
        await page.route("**/*", block_heavy_resources)
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=35000)
            await page.wait_for_timeout(1500)

            ld = await extract_json_ld_product(page)
            core = await page.evaluate("""() => {
                const body = document.body.innerText || '';
                const priceSels = [
                    '#corePriceDisplay_desktop_feature_div .priceToPay .a-offscreen',
                    '#corePriceDisplay_desktop_feature_div .priceToPay .a-price-whole',
                    '#corePrice_feature_div .priceToPay .a-offscreen',
                    '#apex_desktop .priceToPay .a-offscreen',
                    '#priceblock_dealprice', '#priceblock_ourprice'
                ];
                let price = '';
                for (const s of priceSels) {
                    const el = document.querySelector(s);
                    if (el && /\\d/.test(el.textContent || '')) { price = el.textContent.trim(); break; }
                }
                const byline = document.querySelector('#bylineInfo');
                let brand = byline ? byline.innerText.trim() : '';
                brand = brand.replace(/^Visit the\\s+/i, '').replace(/\\s+Store$/i, '').replace(/^Brand:\\s*/i, '').trim();

                const couponSels = [
                    '#promoPriceBlockMessage_feature_div',
                    '.promoPriceBlockMessage',
                    '#vpcButton',
                    '.couponBadge',
                    'span.couponLabelText',
                    '#primeSavings_feature_div',
                    'label[for*="coupon"]',
                    '[data-csa-c-content-id*="coupon"]'
                ];
                const couponParts = [];
                for (const s of couponSels) {
                    const els = document.querySelectorAll(s);
                    for (const el of els) {
                        const t = (el.innerText || '').replace(/\\s+/g, ' ').trim();
                        if (t && !couponParts.includes(t)) couponParts.push(t);
                    }
                }
                const coupon = couponParts.join(' | ');

                const delPrimaryEl = document.querySelector('#mir-layout-DELIVERY_BLOCK-slot-PRIMARY_DELIVERY_MESSAGE_LARGE');
                const delSecondaryEl = document.querySelector('#mir-layout-DELIVERY_BLOCK-slot-SECONDARY_DELIVERY_MESSAGE_LARGE');
                const delBlockEl = document.querySelector('#deliveryBlockMessage, #ddmDeliveryMessage');
                const deliveryPrimary = delPrimaryEl ? delPrimaryEl.innerText.replace(/\\s+/g, ' ').trim() : '';
                const deliverySecondary = delSecondaryEl ? delSecondaryEl.innerText.replace(/\\s+/g, ' ').trim() : '';
                const deliveryFallback = delBlockEl ? delBlockEl.innerText.replace(/\\s+/g, ' ').trim() : '';

                const ncemiEl = document.querySelector('#itembox-NoCostEmi');
                const ncemi = ncemiEl ? ncemiEl.innerText.replace(/\\s+/g, ' ').trim() : '';

                const ratingEl = document.querySelector('#acrPopover span.a-size-base.a-color-base, span[data-hook="rating-out-of-text"]');
                const reviewEl = document.querySelector('#acrCustomerReviewText');
                const videoTxt = (body.match(/(\\d+)\\s+VIDEOS?/i) || [])[1] || '0';
                const boughtTxt = (body.match(/(\\d+\\+?\\s+bought in past month)/i) || [])[1] || '';
                const variants = document.querySelectorAll('#variation_color_name li, #variation_style_name li, .swatch-list-item-text').length;
                const badges = [];
                if (/Amazon's Choice/i.test(body)) badges.push("Amazon's Choice");
                if (/10 days Replacement/i.test(body)) badges.push("10d Replacement");
                if (/Top Brand/i.test(body)) badges.push("Top Brand");
                if (/Warranty Care/i.test(body)) badges.push("Warranty Care");

                return {
                    price, brand, coupon, deliveryPrimary, deliverySecondary, deliveryFallback, ncemi,
                    rating: ratingEl ? ratingEl.innerText.trim() : '',
                    reviews: reviewEl ? reviewEl.innerText.replace(/[^\\d,]/g, '') : '',
                    videos: parseInt(videoTxt, 10) || 0,
                    bought: boughtTxt, variants, badges
                };
            }""")

            data["price"] = clean_price(core["price"]) or ld["price"]
            data["brand"] = core["brand"] or ld["brand"]

            fsp_num = float(data["price"] or 0)
            c_label, c_val, c_type = parse_coupon_details(core["coupon"], fsp_num)
            if core["coupon"] and c_val == 0.0 and GEMINI_API_KEY:
                ai_c = ai_parse_az_coupon_if_needed(core["coupon"], fsp_num)
                if ai_c and ai_c.get("has_coupon"):
                    c_label = str(ai_c.get("summary") or c_label)[:160]
                    c_val = float(ai_c.get("discount_inr") or 0.0)
                    c_type = str(ai_c.get("coupon_type") or c_type)
            data["coupon"] = c_label
            data["coupon_val"] = c_val
            data["coupon_type"] = c_type

            combined_del = " | ".join([x for x in [core["deliveryPrimary"], core["deliverySecondary"], core["deliveryFallback"]] if x])
            best_label, best_days = extract_best_delivery_date(combined_del)
            prim_label, _ = extract_best_delivery_date(core["deliveryPrimary"] or core["deliveryFallback"])
            data["delivery"] = best_label
            data["delivery_fastest"] = f"Free: {prim_label} | Fastest: {best_label}" if core["deliverySecondary"] else best_label
            data["delivery_days"] = best_days

            data["ncemi"] = core["ncemi"][:150] if core["ncemi"] else "No"
            data["rating"] = core["rating"] or ld["rating"]
            data["reviews"] = core["reviews"] or ld["reviews"]
            data["videos"] = core["videos"]
            data["variants"] = core["variants"]
            data["trust_badges"] = core["badges"]
            data["bought_past_month"] = core["bought"]

            if CHECK_AZ_DRAWER and data["price"]:
                audit, elig_non_emi, elig_emi, inelig, best_non_emi, best_emi, inline_txt = await extract_amazon_drawer_offers(page, fsp_num)
                data["audit_offers"] = audit
                data["ineligible_offers"] = inelig
                data["best_bank_disc"] = best_non_emi
                data["best_emi_disc"] = best_emi

                summary_parts = []
                if elig_non_emi:
                    summary_parts.append("Non-EMI: " + ", ".join(elig_non_emi[:3]))
                if elig_emi:
                    summary_parts.append("EMI-Only: " + ", ".join(elig_emi[:2]))
                if summary_parts:
                    data["bank_offer"] = " | ".join(summary_parts)[:250]
                elif inelig > 0:
                    data["bank_offer"] = f"No Eligible Offer ({inelig} require higher cart)"
                elif inline_txt:
                    data["bank_offer"] = f"Inline: {inline_txt[:220]}"
                else:
                    data["bank_offer"] = "No Eligible Offer"

            if data["price"] is not None or attempt == RETRIES:
                return data
        except Exception as e:
            if attempt == RETRIES:
                data["delivery"] = f"Error: {str(e)[:35]}"
                return data
        finally:
            await page.close()
    return empty


async def scrape_flipkart(context, url: str):
    empty = {
        "brand": "", "price": None, "delivery": "Not Found", "delivery_days": None,
        "bank_offer": "None", "best_bank_disc": 0.0, "ncemi": "No",
        "rating": None, "reviews": None, "trust_badges": [],
        "audit_offers": [], "wow_deal_price": None,
    }
    for attempt in range(1, RETRIES + 1):
        data = dict(empty, trust_badges=[], audit_offers=[])
        page = await context.new_page()
        await page.route("**/*", block_heavy_resources)
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=35000)
            await page.wait_for_timeout(1500)

            try:
                close_btn = page.locator("button:has-text('✕'), span[role='button']:has-text('✕')").first
                if await close_btn.count() > 0:
                    await close_btn.click(timeout=1200)
            except Exception:
                pass

            if PINCODE:
                try:
                    pin_input = page.locator("input#pincodeInputId, input[placeholder*='Pincode' i], input[placeholder*='pincode' i]").first
                    if await pin_input.count() > 0:
                        await pin_input.fill(PINCODE)
                        await pin_input.press("Enter")
                        await page.wait_for_timeout(1800)
                except Exception:
                    pass

            try:
                body_check = await page.evaluate("() => document.body.innerText || ''")
                if "Bank offers" not in body_check:
                    wow_btn = page.locator("text=Buy at ₹").first
                    if await wow_btn.count() > 0:
                        await wow_btn.click(timeout=1500)
                        await page.wait_for_timeout(1000)
            except Exception:
                pass

            ld = await extract_json_ld_product(page)
            body_text = await page.evaluate("() => document.body.innerText || ''")

            val = ld["price"]
            if not val:
                dom_price = await page.evaluate("""() => {
                    const classic = document.querySelector('div.Nx9bqj.CxhGGd, div._30jeq3._16Jk6d');
                    if (classic && classic.textContent.includes('₹')) return classic.textContent.trim();
                    const cands = [];
                    for (const el of document.querySelectorAll('div, span')) {
                        if (el.children.length > 0) continue;
                        const txt = (el.textContent || '').trim();
                        if (!/^₹\\s?[\\d,]+$/.test(txt)) continue;
                        const st = window.getComputedStyle(el);
                        if (st.textDecorationLine.includes('line-through')) continue;
                        const ptxt = (el.parentElement ? el.parentElement.innerText : '').toLowerCase();
                        if (/(wow|emi|buy at|cashback|gift|supercoin|per month|\\/m)/i.test(ptxt)) continue;
                        const fs = parseFloat(st.fontSize) || 0;
                        if (fs >= 18) cands.push({ txt, fs });
                    }
                    cands.sort((a, b) => b.fs - a.fs);
                    return cands.length ? cands[0].txt : '';
                }""")
                val = clean_price(dom_price)
            data["price"] = val

            m_wow = re.search(r"WOW!\s*DEAL\s*Buy at\s*₹\s*([\d,]+)", body_text, re.I)
            if not m_wow:
                m_wow = re.search(r"Buy at\s*₹\s*([\d,]+)\s*\n?\s*EMI\s*@", body_text, re.I)
            if m_wow:
                data["wow_deal_price"] = clean_price(m_wow.group(1))

            if ld["brand"]:
                data["brand"] = ld["brand"]
            else:
                title = await page.title()
                data["brand"] = title.split()[0].strip() if title else ""

            m_del = re.search(
                r"Delivery by\s+(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),?\s+\d{1,2}\s+[A-Za-z]+|Delivery by\s+[^\n|]{3,35}",
                body_text, re.I,
            )
            if m_del:
                raw_del = re.sub(r"\s+", " ", m_del.group(0)).strip()[:80]
                data["delivery"] = raw_del
                data["delivery_days"] = parse_delivery_days(raw_del)

            bank_list = []
            best_disc = 0.0
            bank_sec = re.search(
                r"Bank offers\s*(.*?)(?=EMI offers|Instant loan offers|Additional benefits|Delivery details|$)",
                body_text, re.S | re.I,
            )
            if bank_sec:
                sec_clean = re.sub(r"(Best value for you|Apply|Know more|T&C|>)", " ", bank_sec.group(1), flags=re.I)
                sec_clean = re.sub(r"\s+", " ", sec_clean).strip()
                chunks = re.split(r"(?=₹\s*[\d,]+\s*off)", sec_clean, flags=re.I)
                for ch in chunks:
                    m_off = re.match(r"₹\s*([\d,]+)\s*off\s*(.*)", ch.strip(), re.I)
                    if not m_off:
                        continue
                    amt = m_off.group(1)
                    amt_num = float(amt.replace(",", ""))
                    rest = m_off.group(2).strip()[:60]
                    bank_name = detect_bank_name(rest)
                    card_match = re.search(r"(Credit\s*Card|Debit\s*Card|Credit\s*,\s*Debit|UPI|Net\s*Banking)", rest, re.I)
                    card_type = card_match.group(1).strip() if card_match else "Card"
                    entry = f"₹{amt} off {bank_name} ({card_type})"
                    if entry not in bank_list:
                        bank_list.append(entry)
                        if amt_num > best_disc:
                            best_disc = amt_num
                        data["audit_offers"].append({
                            "platform": "Flipkart",
                            "bank": bank_name,
                            "type": "Non-EMI Instant Discount",
                            "min_cart": 0,
                            "disc": amt_num,
                            "eligible": "YES",
                            "reason": "Shown in FK Bank offers card",
                            "raw": f"₹{amt} off {rest}"[:200],
                        })

            if bank_list:
                data["bank_offer"] = " | ".join(bank_list)[:250]
                data["best_bank_disc"] = best_disc
            else:
                m_classic = re.findall(r"(Bank Offer[^\n]{0,100})", body_text, re.I)
                if m_classic:
                    data["bank_offer"] = " | ".join([c.strip() for c in m_classic[:2]])[:250]

            ncemi_list = []
            emi_sec = re.search(
                r"EMI offers\s*(.*?)(?=Instant loan offers|Additional benefits|Delivery details|$)",
                body_text, re.S | re.I,
            )
            if emi_sec:
                sec_clean = re.sub(r"(Best value for you|Apply|Know more|T&C|>)", " ", emi_sec.group(1), flags=re.I)
                sec_clean = re.sub(r"\s+", " ", sec_clean).strip()
                chunks = re.split(r"(?=₹\s*[\d,]+\s*/m)", sec_clean, flags=re.I)
                for ch in chunks:
                    if "no cost emi" not in ch.lower():
                        continue
                    m_plan = re.match(r"(₹\s*[\d,]+\s*/m\s*\(\d+\s*months?\))\s*(.*)", ch.strip(), re.I)
                    if m_plan:
                        plan = m_plan.group(1).strip()
                        bank_name = detect_bank_name(m_plan.group(2))
                        entry = f"{bank_name}: {plan} NCEMI"
                        if entry not in ncemi_list:
                            ncemi_list.append(entry)
                            data["audit_offers"].append({
                                "platform": "Flipkart",
                                "bank": bank_name,
                                "type": "No Cost EMI",
                                "min_cart": 0,
                                "disc": 0,
                                "eligible": "YES",
                                "reason": "Shown in FK EMI offers card",
                                "raw": f"{plan} {m_plan.group(2)[:120]}",
                            })

            if ncemi_list:
                data["ncemi"] = " | ".join(ncemi_list)[:250]
            else:
                m_emi = re.search(r"(EMI\s*@\s*₹[\d,]+\s*x\s*\d+m\s*No\s*Cost\s*EMI|No\s*Cost\s*EMI[^\n]{0,50})", body_text, re.I)
                if m_emi:
                    data["ncemi"] = re.sub(r"\s+", " ", m_emi.group(1)).strip()

            data["rating"] = ld["rating"]
            data["reviews"] = ld["reviews"]
            if not data["rating"]:
                m_rat = re.search(r"(\d\.\d)\s*★\s*\|?\s*([\d,]+)", body_text)
                if m_rat:
                    data["rating"], data["reviews"] = m_rat.group(1), m_rat.group(2)
            if re.search(r"BESTSELLER", body_text, re.I):
                data["trust_badges"].append("Bestseller")
            if re.search(r"Value\s*365", body_text, re.I):
                data["trust_badges"].append("Value 365")

            if data["price"] is not None or attempt == RETRIES:
                return data
        except Exception as e:
            if attempt == RETRIES:
                data["delivery"] = f"Error: {str(e)[:35]}"
                return data
        finally:
            await page.close()
    return empty


# ---------------------------------------------------------------------------
# Decision Engine
# ---------------------------------------------------------------------------

def compute_customer_choice_score(
    eff_price, other_eff_price, del_days, other_del_days,
    rating, reviews, has_non_emi_bank, has_ncemi, videos=0, variants=0, badges_cnt=0
):
    score = 0.0
    if eff_price and other_eff_price:
        ratio = other_eff_price / eff_price
        score += max(0.0, min(45.0, 22.5 + (ratio - 1.0) * 150.0))
    elif eff_price:
        score += 22.5

    if del_days is not None and other_del_days is not None:
        diff = other_del_days - del_days
        score += max(0.0, min(25.0, 12.5 + diff * 3.5))
    elif del_days is not None:
        score += max(0.0, 20.0 - del_days * 1.5)
    else:
        score += 10.0

    r_val = parse_float_safe(rating, 0.0)
    rev_cnt = parse_int_safe(reviews, 0)
    if r_val > 0:
        trust_factor = min(1.0, math.log10(max(rev_cnt, 1) + 1) / 4.0)
        score += (r_val / 5.0) * 15.0 * (0.4 + 0.6 * trust_factor)
    else:
        score += 6.0

    if has_non_emi_bank:
        score += 6.0
    if has_ncemi:
        score += 4.0

    richness = min(5.0, (1.5 if videos >= 2 else 0.0) + (1.5 if variants >= 2 else 0.0) + min(2.0, badges_cnt * 0.7))
    score += richness
    return round(score, 1)


def build_dm_insights(az: dict, fk: dict):
    az_wins, fk_wins, actions, root_causes = [], [], [], []
    az_fsp = float(az["price"] or 0)
    fk_fsp = float(fk["price"] or 0)
    az_eff = az_fsp - az["coupon_val"] - az["best_bank_disc"] if az_fsp else None
    fk_eff = fk_fsp - fk["best_bank_disc"] if fk_fsp else None

    az_days = az.get("delivery_days")
    fk_days = fk.get("delivery_days")
    del_delta = (fk_days - az_days) if (fk_days is not None and az_days is not None) else None

    price_gap = (fk_eff - az_eff) if (fk_eff is not None and az_eff is not None) else None
    if az_eff is not None and fk_eff is not None:
        if fk_eff < az_eff:
            fk_wins.append(f"Eff. price ₹{int(az_eff - fk_eff)} lower")
            if fk_fsp >= az_fsp and az_fsp > 0:
                fk_wins.append("Beats AZ via real bank offer despite FSP parity/premium")
        elif az_eff < fk_eff:
            az_wins.append(f"Eff. price ₹{int(fk_eff - az_eff)} lower")
            gap = int(fk_eff - az_eff)
            if fk_fsp == az_fsp:
                root_causes.append("Bank/Coupon Gap")
                actions.append(f"Fund ₹{gap} bank/coupon offset (FSP matched)")
            else:
                root_causes.append("Headline Price Gap")
                actions.append(f"Close ₹{gap} gap via FSP correction or co-funded offer")
        else:
            fk_wins.append("Eff. price parity")

    if az["best_bank_disc"] == 0 and az["ineligible_offers"] > 0:
        fk_wins.append(f"Real single-unit offer ({az['ineligible_offers']} AZ offers gated above FSP)")
    if az["best_bank_disc"] == 0 and az["best_emi_disc"] > 0:
        fk_wins.append(f"FK Non-EMI offer vs AZ EMI-only (₹{int(az['best_emi_disc'])})")
    if az.get("coupon_val", 0) > 0:
        az_wins.append(f"Coupon ₹{int(az['coupon_val'])} ({az.get('coupon_type')})")

    if del_delta is not None:
        if del_delta > 0:
            az_wins.append(f"Faster delivery ({az_days}d vs FK {fk_days}d)")
            root_causes.append("Delivery SLA Gap")
            actions.append(f"Shift SKU to F-Assured / regional FC (AZ is {del_delta}d faster)")
        elif del_delta < 0:
            fk_wins.append(f"Faster delivery ({fk_days}d vs AZ {az_days}d)")

    fk_rev = parse_int_safe(fk["reviews"], 0)
    az_rev = parse_int_safe(az["reviews"], 0)
    if az_rev > fk_rev * 1.5 and az_rev >= 200:
        az_wins.append(f"Stronger social proof ({az_rev:,} vs {fk_rev:,} reviews)")
        root_causes.append("Social Proof Gap")
        actions.append("Run Early Reviewer / Post-delivery review nudge on FK")
    elif fk_rev > az_rev * 1.5 and fk_rev >= 200:
        fk_wins.append(f"Stronger social proof ({fk_rev:,} vs {az_rev:,} reviews)")

    if az["videos"] >= 2:
        az_wins.append(f"Richer media ({az['videos']} videos)")
        if "Catalog Gap" not in root_causes:
            root_causes.append("Catalog Gap")
        actions.append("Request brand demo/assembly videos for FK PDP")
    if az["variants"] >= 2:
        az_wins.append(f"Multi-variant display ({az['variants']} swatches)")
        if "Catalog Gap" not in root_causes:
            root_causes.append("Catalog Gap")
        actions.append("Group color/style variants under single FK parent listing")

    fk_score = compute_customer_choice_score(
        fk_eff, az_eff, fk_days, az_days, fk["rating"], fk["reviews"],
        fk["best_bank_disc"] > 0, fk["ncemi"] not in ("", "No"),
        videos=0, variants=0, badges_cnt=len(fk["trust_badges"]),
    )
    az_score = compute_customer_choice_score(
        az_eff, fk_eff, az_days, fk_days, az["rating"], az["reviews"],
        az["best_bank_disc"] > 0, az["ncemi"] not in ("", "No"),
        videos=az["videos"], variants=az["variants"], badges_cnt=len(az["trust_badges"]),
    )

    if not root_causes:
        root_causes.append("Healthy / Defend")
    if not actions:
        actions.append("Defend bank/NCEMI edge & monitor delivery SLA")

    price_verdict = (
        "FK Wins" if (fk_eff and az_eff and fk_eff < az_eff)
        else ("AZ Wins" if (fk_eff and az_eff and az_eff < fk_eff) else "Tie / Check")
    )
    cx_verdict = "FK Preferred" if fk_score - az_score >= 3 else ("AZ Preferred" if az_score - fk_score >= 3 else "Neck & Neck")

    if az_eff and fk_eff and (fk_eff - az_eff) > 200:
        urgency = "P0 - Urgent"
    elif (az_eff and fk_eff and fk_eff > az_eff) or (del_delta is not None and del_delta >= 2):
        urgency = "P1 - High"
    elif "Catalog Gap" in root_causes or "Social Proof Gap" in root_causes:
        urgency = "P2 - Optimize"
    else:
        urgency = "P3 - Monitor"

    return {
        "az_eff": az_eff, "fk_eff": fk_eff, "price_gap": price_gap,
        "az_days": az_days, "fk_days": fk_days, "del_delta": del_delta,
        "fk_score": fk_score, "az_score": az_score,
        "price_verdict": price_verdict, "cx_verdict": cx_verdict,
        "root_cause": ", ".join(root_causes), "urgency": urgency,
        "az_edge": " | ".join(az_wins) or "-", "fk_edge": " | ".join(fk_wins) or "-",
        "action": " | ".join(actions),
    }


def optional_gemini_executive_note(summary_payload: dict) -> str:
    if not GEMINI_API_KEY:
        return (
            "Rule-Based Executive Engine Active. "
            "(Set GEMINI_API_KEY environment variable to enable LLM-written category briefs & Prime coupon parsing.)"
        )
    try:
        import urllib.request
        prompt = (
            "You are a Senior Flipkart Category Development Manager. "
            "Write a crisp 3-bullet executive action brief (under 90 words) based on this competitive audit JSON:\n"
            + json.dumps(summary_payload, indent=2)
        )
        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={GEMINI_API_KEY}"
        req_body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
        req = urllib.request.Request(url, data=req_body, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            out = json.loads(resp.read().decode("utf-8"))
            return out["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as e:
        return f"Gemini brief skipped ({str(e)[:60]}). Rule-based insights below are complete."


# ---------------------------------------------------------------------------
# Excel Formatting Helpers
# ---------------------------------------------------------------------------

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"),
)
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")
AMBER_FILL = PatternFill("solid", fgColor="FFF2CC")


def style_header_row(ws, row_idx, hex_color):
    fill = PatternFill("solid", fgColor=hex_color)
    font = Font(bold=True, color="FFFFFF", size=10)
    for cell in ws[row_idx]:
        if cell.value is not None:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER
    ws.row_dimensions[row_idx].height = 28


def auto_fit_columns(ws, min_width=12, max_width=46):
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for row_idx in range(1, min(ws.max_row + 1, 200)):
            v = ws.cell(row_idx, col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 3))


# ---------------------------------------------------------------------------
# Input Bootstrap, Google Sheets & Email Reporting Helpers
# ---------------------------------------------------------------------------

def ensure_input_workbook(excel_path: str, sheet_url: str, csv_path: str = INPUT_CSV):
    """Build or refresh prices.xlsx from Google Sheet (if GCP_SA_KEY is set) or fallback input_urls.csv."""
    sa_json = os.environ.get("GCP_SA_KEY", "").strip()
    if sa_json:
        try:
            creds_info = json.loads(sa_json)
            scopes = ["https://www.googleapis.com/auth/spreadsheets"]
            creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
            gc = gspread.authorize(creds)
            sh = gc.open_by_url(sheet_url)
            ws_gs = sh.worksheet("Input")
            values = ws_gs.get_all_values()
            if values and len(values) >= 2:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = SHEET_NAME
                for r_idx, row in enumerate(values, 1):
                    for c_idx, val in enumerate(row, 1):
                        ws.cell(row=r_idx, column=c_idx, value=val)
                wb.save(excel_path)
                print(f"Downloaded {len(values) - 1} URLs from Google Sheet 'Input' tab -> '{excel_path}'.")
                return
        except Exception as e:
            print(f"Warning: Could not pull Input tab from Google Sheet ({e}); falling back to local file.")

    if os.path.exists(excel_path):
        return

    if os.path.exists(csv_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            rows = list(reader)
        for r_idx, row in enumerate(rows, 1):
            for c_idx, val in enumerate(row, 1):
                ws.cell(row=r_idx, column=c_idx, value=val)
        wb.save(excel_path)
        print(f"Created '{excel_path}' from '{csv_path}' ({max(len(rows) - 1, 0)} rows).")
        return

    raise FileNotFoundError(
        f"Neither '{excel_path}' nor '{csv_path}' found, and GCP_SA_KEY is not configured."
    )


def upload_workbook_to_gsheet(excel_path: str, sheet_url: str):
    sa_json = os.environ.get("GCP_SA_KEY", "").strip()
    if not sa_json:
        print("GCP_SA_KEY not set; skipping Google Sheet upload.")
        return

    try:
        creds_info = json.loads(sa_json)
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_url(sheet_url)

        wb = openpyxl.load_workbook(excel_path, data_only=True)
        for tab_name in wb.sheetnames:
            ws_xl = wb[tab_name]
            rows = [["" if v is None else str(v) for v in row] for row in ws_xl.iter_rows(values_only=True)]
            if not rows:
                continue
            try:
                ws_gs = sh.worksheet(tab_name)
                ws_gs.clear()
            except gspread.WorksheetNotFound:
                ws_gs = sh.add_worksheet(
                    title=tab_name,
                    rows=max(len(rows) + 10, 50),
                    cols=max(len(rows[0]) + 2, 10),
                )
            ws_gs.update(range_name="A1", values=rows)

        print("Google Sheet updated successfully.")
    except Exception as e:
        print(f"Warning: Google Sheet upload failed: {e}")


def send_html_email_report(excel_path, total_skus, fk_wins, az_wins, p0_count, root_causes, sheet_url, exec_note):
    sender = os.environ.get("EMAIL_USER", "").strip()
    password = os.environ.get("EMAIL_PASS", "").strip()
    receiver = os.environ.get("EMAIL_TO", "").strip()
    if not (sender and password and receiver):
        print("Email secrets (EMAIL_USER / EMAIL_PASS / EMAIL_TO) missing; skipping email.")
        return

    win_rate = round(100 * fk_wins / total_skus, 1) if total_skus else 0
    rc_rows = "".join(
        f"<tr><td style='padding:6px 12px;border:1px solid #ddd;'>{k}</td>"
        f"<td style='padding:6px 12px;border:1px solid #ddd;text-align:center;'><b>{v}</b></td></tr>"
        for k, v in sorted(root_causes.items(), key=lambda x: -x[1])
    )

    html = f"""
    <html>
      <body style="font-family:Arial,sans-serif;color:#222;line-height:1.4;">
        <h2 style="color:#172B4D;margin-bottom:4px;">Flipkart vs Amazon.in — Daily Price Audit</h2>
        <p style="color:#666;margin-top:0;">Run: {datetime.now().strftime('%d %b %Y, %I:%M %p')} | Pincode: {PINCODE}</p>

        <table style="border-collapse:collapse;margin:16px 0;">
          <tr>
            <td style="padding:10px 18px;background:#F4F6F8;border:1px solid #ddd;text-align:center;">
              <div style="font-size:12px;color:#555;">Total SKUs</div>
              <div style="font-size:20px;font-weight:bold;">{total_skus}</div>
            </td>
            <td style="padding:10px 18px;background:#E2EFDA;border:1px solid #ddd;text-align:center;">
              <div style="font-size:12px;color:#2E7D32;">FK Wins</div>
              <div style="font-size:20px;font-weight:bold;color:#2E7D32;">{fk_wins} ({win_rate}%)</div>
            </td>
            <td style="padding:10px 18px;background:#FCE4D6;border:1px solid #ddd;text-align:center;">
              <div style="font-size:12px;color:#C62828;">AZ Wins</div>
              <div style="font-size:20px;font-weight:bold;color:#C62828;">{az_wins}</div>
            </td>
            <td style="padding:10px 18px;background:#FFF2CC;border:1px solid #ddd;text-align:center;">
              <div style="font-size:12px;color:#8D6E00;">P0 Urgent</div>
              <div style="font-size:20px;font-weight:bold;color:#8D6E00;">{p0_count}</div>
            </td>
          </tr>
        </table>

        <h4 style="margin-bottom:6px;">Root Cause Breakdown</h4>
        <table style="border-collapse:collapse;min-width:300px;margin-bottom:16px;">
          <tr style="background:#2874F0;color:#fff;">
            <th style="padding:6px 12px;border:1px solid #ddd;text-align:left;">Root Cause</th>
            <th style="padding:6px 12px;border:1px solid #ddd;">SKU Count</th>
          </tr>
          {rc_rows}
        </table>

        <p style="background:#F8F9FA;padding:10px;border-left:4px solid #2874F0;">
          <b>Executive Note:</b><br>{exec_note.replace(chr(10), '<br>')}
        </p>

        <p style="margin:20px 0;">
          <a href="{sheet_url}" style="background:#0B8043;color:#fff;padding:10px 16px;text-decoration:none;border-radius:4px;font-weight:bold;">
            Open Full Report in Google Sheets
          </a>
        </p>
        <p style="font-size:12px;color:#777;">The complete Excel workbook (<code>{os.path.basename(excel_path)}</code>) is attached.</p>
      </body>
    </html>
    """

    msg = EmailMessage()
    msg["Subject"] = f"FK vs AZ Audit | FK Win Rate: {win_rate}% | {p0_count} P0 Urgent"
    msg["From"] = sender
    msg["To"] = receiver
    msg.set_content(f"FK Wins: {fk_wins}/{total_skus} ({win_rate}%). P0 Urgent: {p0_count}. Full report: {sheet_url}")
    msg.add_alternative(html, subtype="html")

    with open(excel_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=os.path.basename(excel_path),
        )

    recipients = [r.strip() for r in receiver.split(",") if r.strip()]
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(sender, password)
        smtp.send_message(msg, to_addrs=recipients)
    print("HTML email report sent successfully.")


# ---------------------------------------------------------------------------
# Orchestrator
# ---------------------------------------------------------------------------

async def process_row(sem, context, row_idx, az_link, fk_link):
    async with sem:
        az_task = scrape_amazon(context, az_link) if az_link else None
        fk_task = scrape_flipkart(context, fk_link) if fk_link else None
        az = await az_task if az_task else {
            "brand": "", "price": None, "coupon": "None", "coupon_val": 0.0, "coupon_type": "None",
            "delivery": "", "delivery_fastest": "", "delivery_days": None,
            "bank_offer": "", "best_bank_disc": 0.0, "best_emi_disc": 0.0, "ineligible_offers": 0,
            "ncemi": "", "rating": "", "reviews": "", "videos": 0, "variants": 0,
            "trust_badges": [], "bought_past_month": "", "audit_offers": []
        }
        fk = await fk_task if fk_task else {
            "brand": "", "price": None, "delivery": "", "delivery_days": None,
            "bank_offer": "", "best_bank_disc": 0.0, "ncemi": "", "rating": "",
            "reviews": "", "trust_badges": [], "audit_offers": [], "wow_deal_price": None
        }
        print(
            f"Row {row_idx} | {fk['brand'] or az['brand']} | "
            f"AZ: ₹{az['price']} ({az['delivery']}, {az['delivery_days']}d, Coupon: ₹{az['coupon_val']}, Bank: {az['best_bank_disc']}) | "
            f"FK: ₹{fk['price']} ({fk['delivery']}, {fk['delivery_days']}d, Bank: {fk['best_bank_disc']})"
        )
        return row_idx, az, fk


async def run():
    t0 = time.time()
    ensure_input_workbook(EXCEL_FILE, GOOGLE_SHEET_URL, INPUT_CSV)
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active

    tasks_input = []
    first_az_url = ""
    for r in range(2, ws.max_row + 1):
        az_link = str(ws.cell(row=r, column=1).value or "").strip()
        fk_link = str(ws.cell(row=r, column=2).value or "").strip()
        if not az_link and not fk_link:
            continue
        if az_link and not first_az_url:
            first_az_url = az_link
        tasks_input.append((r, az_link, fk_link))

    if not tasks_input:
        print("No URLs found in Excel.")
        return

    async with async_playwright() as p:
        if os.environ.get("GITHUB_ACTIONS"):
            browser = await p.chromium.launch(headless=True)
        else:
            browser = await p.chromium.launch(headless=HEADLESS, channel=BROWSER_CHANNEL)

        context = await browser.new_context(
            ignore_https_errors=True,
            viewport={"width": 1366, "height": 900},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
            locale="en-IN",
        )
        if first_az_url:
            await warmup_amazon_pincode(context, first_az_url, PINCODE)

        sem = asyncio.Semaphore(CONCURRENCY)
        results = await asyncio.gather(*[process_row(sem, context, r, az_u, fk_u) for r, az_u, fk_u in tasks_input])
        await browser.close()

    extra_headers = [
        (12, "Brand"),
        (13, "FK Best Bank Disc (₹)"),
        (14, "FK Effective Price (₹)"),
        (15, "AZ Coupon Type / Value (₹)"),
        (16, "AZ Best Non-EMI Bank Disc (₹)"),
        (17, "AZ Best EMI-Only Disc (₹)"),
        (18, "AZ Effective Price (₹)"),
        (19, "Price Gap FK-AZ (₹)"),
        (20, "AZ Ineligible Offers Skipped"),
        (21, "FK Del Days"),
        (22, "AZ Del Days"),
        (23, "FK Choice Score (0-100)"),
        (24, "AZ Choice Score (0-100)"),
        (25, "AI Price Verdict"),
        (26, "Customer Choice Verdict"),
        (27, "Urgency / Root Cause"),
    ]
    for col, title in extra_headers:
        ws.cell(row=1, column=col, value=title)
    style_header_row(ws, 1, "2874F0")

    for tab in (EXEC_SHEET, INSIGHTS_SHEET, BRAND_SHEET, AUDIT_SHEET):
        if tab in wb.sheetnames:
            del wb[tab]

    ins_ws = wb.create_sheet(INSIGHTS_SHEET)
    ins_ws.append([
        "Row", "Brand", "Urgency", "Root Cause", "FK Choice Score", "AZ Choice Score",
        "AZ Delivery Detail", "AZ Rating", "AZ Reviews", "AZ Videos", "AZ Variants",
        "AZ Badges", "AZ Demand", "FK Rating", "FK Reviews", "FK Badges",
        "Where AZ Is Better", "Where FK Wins", "Recommended DM Action",
    ])
    style_header_row(ins_ws, 1, "1F4E78")

    audit_ws = wb.create_sheet(AUDIT_SHEET)
    audit_ws.append([
        "Row", "Brand", "Platform", "FSP (₹)", "Bank", "Offer Type",
        "Min Cart (₹)", "Effective Disc (₹)", "Eligible?", "Reason", "Raw Offer Text",
    ])
    style_header_row(audit_ws, 1, "5B2C6F")

    brand_stats = defaultdict(lambda: {
        "skus": 0, "fk_wins": 0, "az_wins": 0, "p0": 0,
        "fk_eff_sum": 0.0, "az_eff_sum": 0.0, "both_cnt": 0,
        "fk_score_sum": 0.0, "az_score_sum": 0.0,
    })
    root_cause_counts = defaultdict(int)
    p0_count = 0
    total_fk_wins = 0
    total_az_wins = 0

    for row_idx, az, fk in sorted(results, key=lambda x: x[0]):
        brand = (fk["brand"] or az["brand"] or "Unknown").strip()
        dm = build_dm_insights(az, fk)

        ws.cell(row_idx, 3, az["price"])
        ws.cell(row_idx, 4, fk["price"])
        ws.cell(row_idx, 5, az["coupon"])
        ws.cell(row_idx, 6, fk["delivery"])
        ws.cell(row_idx, 7, az["delivery"])
        ws.cell(row_idx, 8, fk["bank_offer"])
        ws.cell(row_idx, 9, az["bank_offer"])
        ws.cell(row_idx, 10, fk["ncemi"])
        ws.cell(row_idx, 11, az["ncemi"])
        ws.cell(row_idx, 12, brand)
        ws.cell(row_idx, 13, fk["best_bank_disc"])
        ws.cell(row_idx, 14, dm["fk_eff"])
        ws.cell(row_idx, 15, f"{az['coupon_type']} (₹{int(az['coupon_val'])})" if az["coupon_val"] > 0 else "None")
        ws.cell(row_idx, 16, az["best_bank_disc"])
        ws.cell(row_idx, 17, az["best_emi_disc"])
        ws.cell(row_idx, 18, dm["az_eff"])
        ws.cell(row_idx, 19, dm["price_gap"])
        ws.cell(row_idx, 20, az["ineligible_offers"])
        ws.cell(row_idx, 21, dm["fk_days"])
        ws.cell(row_idx, 22, dm["az_days"])
        ws.cell(row_idx, 23, dm["fk_score"])
        ws.cell(row_idx, 24, dm["az_score"])
        v_cell = ws.cell(row_idx, 25, dm["price_verdict"])
        cx_cell = ws.cell(row_idx, 26, dm["cx_verdict"])
        u_cell = ws.cell(row_idx, 27, f"{dm['urgency']} | {dm['root_cause']}")

        if dm["price_verdict"] == "FK Wins":
            v_cell.fill = GREEN_FILL
            total_fk_wins += 1
        elif dm["price_verdict"] == "AZ Wins":
            v_cell.fill = RED_FILL
            total_az_wins += 1
        else:
            v_cell.fill = AMBER_FILL

        cx_cell.fill = GREEN_FILL if dm["cx_verdict"] == "FK Preferred" else (RED_FILL if dm["cx_verdict"] == "AZ Preferred" else AMBER_FILL)
        if dm["urgency"].startswith("P0"):
            u_cell.fill = RED_FILL
            p0_count += 1
        elif dm["urgency"].startswith("P1"):
            u_cell.fill = AMBER_FILL

        ins_ws.append([
            row_idx, brand, dm["urgency"], dm["root_cause"], dm["fk_score"], dm["az_score"],
            az["delivery_fastest"], az["rating"], az["reviews"], az["videos"], az["variants"],
            ", ".join(az["trust_badges"]), az["bought_past_month"],
            fk["rating"], fk["reviews"], ", ".join(fk["trust_badges"]),
            dm["az_edge"], dm["fk_edge"], dm["action"],
        ])
        ins_r = ins_ws.max_row
        ins_ws.cell(ins_r, 3).fill = RED_FILL if dm["urgency"].startswith("P0") else (AMBER_FILL if dm["urgency"].startswith("P1") else GREEN_FILL)

        for o in fk["audit_offers"]:
            audit_ws.append([row_idx, brand, o["platform"], fk["price"], o["bank"], o["type"], o["min_cart"], o["disc"], o["eligible"], o["reason"], o["raw"]])
        for o in az["audit_offers"]:
            audit_ws.append([row_idx, brand, o["platform"], az["price"], o["bank"], o["type"], o["min_cart"], o["disc"], o["eligible"], o["reason"], o["raw"]])

        bs = brand_stats[brand]
        bs["skus"] += 1
        bs["fk_score_sum"] += dm["fk_score"]
        bs["az_score_sum"] += dm["az_score"]
        if dm["price_verdict"] == "FK Wins":
            bs["fk_wins"] += 1
        elif dm["price_verdict"] == "AZ Wins":
            bs["az_wins"] += 1
        if dm["urgency"].startswith("P0"):
            bs["p0"] += 1
        if dm["fk_eff"] is not None and dm["az_eff"] is not None:
            bs["fk_eff_sum"] += dm["fk_eff"]
            bs["az_eff_sum"] += dm["az_eff"]
            bs["both_cnt"] += 1
        for rc in dm["root_cause"].split(", "):
            root_cause_counts[rc] += 1

    b_ws = wb.create_sheet(BRAND_SHEET)
    b_ws.append([
        "Brand", "Total SKUs", "FK Wins", "AZ Wins", "P0 Urgent SKUs",
        "FK Win Rate %", "Avg FK Eff. Price", "Avg AZ Eff. Price",
        "Avg Price Gap (FK - AZ)", "Avg FK Choice Score", "Avg AZ Choice Score", "DM Priority",
    ])
    style_header_row(b_ws, 1, "0B8043")
    for br, s in sorted(brand_stats.items(), key=lambda kv: (-kv[1]["p0"], -kv[1]["skus"])):
        win_rate = round(100 * s["fk_wins"] / s["skus"], 1) if s["skus"] else 0
        avg_fk = round(s["fk_eff_sum"] / s["both_cnt"], 0) if s["both_cnt"] else None
        avg_az = round(s["az_eff_sum"] / s["both_cnt"], 0) if s["both_cnt"] else None
        gap = round(avg_fk - avg_az, 0) if (avg_fk is not None and avg_az is not None) else None
        avg_fk_sc = round(s["fk_score_sum"] / s["skus"], 1) if s["skus"] else 0
        avg_az_sc = round(s["az_score_sum"] / s["skus"], 1) if s["skus"] else 0
        priority = "P0 (AZ Undercutting)" if (s["p0"] > 0 or (gap is not None and gap > 100)) else ("P1 (Watch)" if s["az_wins"] > 0 else "Healthy")
        b_ws.append([br, s["skus"], s["fk_wins"], s["az_wins"], s["p0"], win_rate, avg_fk, avg_az, gap, avg_fk_sc, avg_az_sc, priority])
        b_ws.cell(b_ws.max_row, 12).fill = RED_FILL if priority.startswith("P0") else (AMBER_FILL if priority.startswith("P1") else GREEN_FILL)

    exec_ws = wb.create_sheet(EXEC_SHEET, 0)
    exec_ws.append(["Flipkart vs Amazon.in — Executive AI Summary", ""])
    style_header_row(exec_ws, 1, "172B4D")
    exec_ws.append(["Run Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    exec_ws.append(["Delivery Pincode", PINCODE])
    exec_ws.append(["Total SKUs Audited", len(results)])
    exec_ws.append(["FK Effective Price Wins", total_fk_wins])
    exec_ws.append(["AZ Effective Price Wins", total_az_wins])
    exec_ws.append(["FK Win Rate %", round(100 * total_fk_wins / len(results), 1) if results else 0])
    exec_ws.append(["P0 Urgent SKUs (Gap > ₹200)", p0_count])
    exec_ws.append(["", ""])
    exec_ws.append(["Root Cause Breakdown", "SKU Count"])
    style_header_row(exec_ws, 10, "2874F0")
    for rc, cnt in sorted(root_cause_counts.items(), key=lambda kv: -kv[1]):
        exec_ws.append([rc, cnt])

    ai_payload = {
        "total_skus": len(results),
        "fk_wins": total_fk_wins,
        "az_wins": total_az_wins,
        "p0_urgent": p0_count,
        "top_root_causes": dict(sorted(root_cause_counts.items(), key=lambda kv: -kv[1])[:5]),
    }
    exec_note = optional_gemini_executive_note(ai_payload)
    exec_ws.append(["", ""])
    exec_ws.append(["AI Executive Brief", exec_note])
    exec_ws.cell(exec_ws.max_row, 1).font = Font(bold=True)
    exec_ws.cell(exec_ws.max_row, 2).alignment = Alignment(wrap_text=True)

    for s_obj in (ws, ins_ws, b_ws, audit_ws):
        s_obj.freeze_panes = "A2"
        s_obj.auto_filter.ref = s_obj.dimensions
        auto_fit_columns(s_obj)
    auto_fit_columns(exec_ws, min_width=24, max_width=70)

    wb.save(EXCEL_FILE)
    print(f"\nDone! Processed {len(tasks_input)} rows in {time.time() - t0:.1f}s -> '{EXCEL_FILE}'.")

    upload_workbook_to_gsheet(EXCEL_FILE, GOOGLE_SHEET_URL)
    send_html_email_report(
        excel_path=EXCEL_FILE,
        total_skus=len(results),
        fk_wins=total_fk_wins,
        az_wins=total_az_wins,
        p0_count=p0_count,
        root_causes=root_cause_counts,
        sheet_url=GOOGLE_SHEET_URL,
        exec_note=exec_note,
    )


if __name__ == "__main__":
    asyncio.run(run())
