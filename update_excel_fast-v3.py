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
        if __name__ == "__main__":
    asyncio.run(run())

        
