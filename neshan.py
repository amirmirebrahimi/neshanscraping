import asyncio
import os
import re
import sys
import signal

from openpyxl import Workbook, load_workbook
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError
from tqdm import tqdm


# هر آیتم:
# area_key: شناسه ناحیه برای پردازش
# city: نام اصلی شهر برای ذخیره در اکسل
# coord: مختصات مرکز ناحیه
CITY_AREAS = [
    # --- اصفهان (تخمین حدود ۱۲۰ کافه -> ۴ منطقه) ---
    {"area_key": "isfahan_n", "city": "isfahan", "coord": "32.6900,51.6800"},
    {"area_key": "isfahan_s", "city": "isfahan", "coord": "32.6200,51.6600"},
    {"area_key": "isfahan_e", "city": "isfahan", "coord": "32.6500,51.7100"},
    {"area_key": "isfahan_w", "city": "isfahan", "coord": "32.6500,51.6200"},

    # --- تبریز (تخمین حدود ۹۰ کافه -> ۳ منطقه) ---
    {"area_key": "tabriz_w", "city": "tabriz", "coord": "38.0800,46.2300"},
    {"area_key": "tabriz_e", "city": "tabriz", "coord": "38.1100,46.3200"},
    {"area_key": "tabriz_c", "city": "tabriz", "coord": "38.0700,46.2800"}, # مرکز

    # --- ارومیه (تخمین حدود ۶۰ کافه -> ۲ منطقه) ---
    {"area_key": "urmia_n", "city": "urmia", "coord": "37.5700,45.0700"},
    {"area_key": "urmia_s", "city": "urmia", "coord": "37.5300,45.0700"},

    # --- کرمانشاه (تخمین حدود ۶۰ کافه -> ۲ منطقه) ---
    {"area_key": "kermanshah_w", "city": "kermanshah", "coord": "34.3100,47.0300"},
    {"area_key": "kermanshah_e", "city": "kermanshah", "coord": "34.3200,47.1000"},

    # --- زاهدان (تخمین کمتر از ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "zahedan", "city": "zahedan", "coord": "29.4963,60.8629"},

    # --- اردبیل (تخمین حدود ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "ardabil", "city": "ardabil", "coord": "38.2514,48.2973"},

    # --- سنندج (تخمین حدود ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "sanandaj", "city": "sanandaj", "coord": "35.3113,46.9960"},

    # --- زنجان (تخمین حدود ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "zanjan", "city": "zanjan", "coord": "36.6736,48.4787"},

    # --- خمینی‌شهر (تخمین کمتر از ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "khomeinishahr", "city": "khomeinishahr", "coord": "32.6947,51.5367"},

    # --- شهرضا (تخمین کمتر از ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "shahreza", "city": "shahreza", "coord": "32.0094,51.8694"},

    # --- مبارکه (تخمین کمتر از ۳۰ کافه -> ۱ منطقه) ---
    {"area_key": "mobarakeh", "city": "mobarakeh", "coord": "32.3464,51.5044"}
]

# اینجا لیست موضوعات سرچ را بگذار
search_terms = [
    "کافه"]

SEARCH_ZOOM = "13z"

HEADERS = [
    "city",
    "search_term",
    "name",
    "category",
    "address",
    "phone",
    "about",
    "links",
    "coordinates",
]

stop_requested = False
seen_global = set()


def clean_text(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\u200c", " ").replace("\u200f", "").replace("\u202b", "")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_value(value: str) -> str:
    if value is None:
        return ""
    value = str(value).strip()
    value = value.replace("\u200c", " ").replace("\u200f", "").replace("\u202b", "")
    value = re.sub(r"\s+", " ", value).strip()
    return value


def normalize_name(name: str) -> str:
    return normalize_value(name).lower()


def normalize_address(address: str) -> str:
    address = normalize_value(address).lower()
    address = address.replace("آدرس:", "").strip()
    return address


def normalize_phone(phone: str) -> str:
    phone = normalize_value(phone)
    phone = re.sub(r"[^\d+]", "", phone)
    return phone


def build_record_key(row: dict):
    city = normalize_value(row.get("city", "")).lower()
    name = normalize_name(row.get("name", ""))
    phone = normalize_phone(row.get("phone", ""))
    address = normalize_address(row.get("address", ""))

    if city and name and phone:
        return ("phone", city, name, phone)

    if city and name and address:
        return ("address", city, name, address)

    if city and name:
        return ("name_only", city, name)

    return None


def merge_values(old_val, new_val):
    old_val = normalize_value(old_val)
    new_val = normalize_value(new_val)

    if not new_val:
        return old_val
    if not old_val:
        return new_val
    if old_val == new_val:
        return old_val
    if len(new_val) > len(old_val):
        return new_val
    return old_val


def merge_links(old_links, new_links):
    old_links = normalize_value(old_links)
    new_links = normalize_value(new_links)

    old_set = {x.strip() for x in old_links.split("|") if x.strip()}
    new_set = {x.strip() for x in new_links.split("|") if x.strip()}

    merged = sorted(old_set | new_set)
    return " | ".join(merged)


def merge_records(old_row: dict, new_row: dict) -> dict:
    merged = {}
    for field in HEADERS:
        if field == "links":
            merged[field] = merge_links(old_row.get(field, ""), new_row.get(field, ""))
        elif field == "search_term":
            old_term = normalize_value(old_row.get(field, ""))
            new_term = normalize_value(new_row.get(field, ""))

            old_set = {x.strip() for x in old_term.split("|") if x.strip()}
            new_set = {x.strip() for x in new_term.split("|") if x.strip()}
            merged[field] = " | ".join(sorted(old_set | new_set))
        else:
            merged[field] = merge_values(old_row.get(field, ""), new_row.get(field, ""))
    return merged


def read_existing_excel(filename):
    if not os.path.exists(filename):
        return []

    wb = load_workbook(filename)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header = [normalize_value(h) for h in rows[0]]
    data = []

    for row in rows[1:]:
        item = {}
        for i, col_name in enumerate(header):
            item[col_name] = row[i] if i < len(row) and row[i] is not None else ""
        data.append(item)

    return data


def write_excel(rows, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Neshan Results"

    ws.append(HEADERS)

    for row in rows:
        ws.append([row.get(h, "") for h in HEADERS])

    widths = {
        "A": 18,
        "B": 22,
        "C": 35,
        "D": 22,
        "E": 60,
        "F": 20,
        "G": 80,
        "H": 70,
        "I": 22,
    }

    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    wb.save(filename)


def save_excel(data, filename="neshan_results.xlsx"):
    existing_rows = read_existing_excel(filename)
    merged_map = {}

    for row in existing_rows:
        normalized_row = {h: normalize_value(row.get(h, "")) for h in HEADERS}
        key = build_record_key(normalized_row)
        if key is None:
            key = (
                "fallback",
                normalize_value(normalized_row.get("city", "")),
                normalize_value(normalized_row.get("name", "")),
                normalize_value(normalized_row.get("address", "")),
                normalize_value(normalized_row.get("phone", "")),
            )

        if key not in merged_map:
            merged_map[key] = normalized_row
        else:
            merged_map[key] = merge_records(merged_map[key], normalized_row)

    for row in data:
        normalized_row = {h: normalize_value(row.get(h, "")) for h in HEADERS}
        key = build_record_key(normalized_row)
        if key is None:
            key = (
                "fallback",
                normalize_value(normalized_row.get("city", "")),
                normalize_value(normalized_row.get("name", "")),
                normalize_value(normalized_row.get("address", "")),
                normalize_value(normalized_row.get("phone", "")),
            )

        if key in merged_map:
            merged_map[key] = merge_records(merged_map[key], normalized_row)
        else:
            merged_map[key] = normalized_row

    final_rows = list(merged_map.values())
    final_rows.sort(
        key=lambda x: (
            normalize_value(x.get("city", "")).lower(),
            normalize_value(x.get("name", "")).lower(),
            normalize_value(x.get("address", "")).lower(),
        )
    )

    write_excel(final_rows, filename)


async def is_results_page(page):
    try:
        await page.locator("div.nrFZBE4").first.wait_for(timeout=1500)
        return True
    except Exception:
        return False


async def is_details_page(page):
    try:
        await page.locator("h1.ZzIY7hD").first.wait_for(timeout=1500)
        return True
    except Exception:
        return False


async def open_search(page, coord, term):
    url = f"https://neshan.org/maps/@{coord},{SEARCH_ZOOM}"
    await page.goto(url, wait_until="domcontentloaded", timeout=30000)

    search = page.get_by_placeholder("جستجو در نشان").first
    await search.wait_for(timeout=10000)
    await search.click(timeout=2000)
    await search.fill("")
    await search.fill(term)
    await page.keyboard.press("Enter")

    await page.locator("div.nrFZBE4").first.wait_for(timeout=15000)


async def scroll_results(page, max_rounds=45):
    panel = page.locator("div.LmsM6Yo").first
    await panel.wait_for(timeout=8000)

    last_height = -1
    stable_rounds = 0

    for _ in range(max_rounds):
        try:
            height = await panel.evaluate("el => el.scrollHeight")
            if height == last_height:
                stable_rounds += 1
            else:
                stable_rounds = 0
                last_height = height

            if stable_rounds >= 2:
                break

            await panel.evaluate("el => el.scrollTo(0, el.scrollHeight)")
            await page.wait_for_timeout(350)
        except Exception:
            break


async def ensure_results_page(page, coord, term, max_retry=1):
    if await is_results_page(page):
        return True

    for _ in range(max_retry + 1):
        try:
            await open_search(page, coord, term)
            await scroll_results(page)
            if await is_results_page(page):
                return True
        except Exception:
            pass

    return False


async def get_result_cards(page):
    return page.locator("div.nrFZBE4")


async def extract_list_card_preview(card):
    name = ""
    address = ""

    try:
        name = clean_text(await card.locator("h2 a").first.inner_text(timeout=800))
    except Exception:
        pass

    try:
        address = clean_text(await card.locator("span.xz2hYYU").first.inner_text(timeout=800))
    except Exception:
        pass

    return name, address


async def collect_card_previews(page):
    cards = await get_result_cards(page)
    total = await cards.count()

    previews = []
    for i in range(total):
        try:
            card = cards.nth(i)
            name, address = await extract_list_card_preview(card)
            previews.append({"index": i, "name": name, "address": address})
        except Exception:
            previews.append({"index": i, "name": "", "address": ""})

    return previews


async def find_card_by_preview(page, preview):
    cards = await get_result_cards(page)
    total = await cards.count()
    if total <= 0:
        return None

    target_name = normalize_name(preview.get("name", ""))
    target_address = normalize_address(preview.get("address", ""))
    idx = preview.get("index", 0)

    candidate_indexes = []
    if 0 <= idx < total:
        candidate_indexes.append(idx)

    for offset in (1, 2, 3):
        left = idx - offset
        right = idx + offset
        if 0 <= left < total:
            candidate_indexes.append(left)
        if 0 <= right < total:
            candidate_indexes.append(right)

    checked = set()
    for i in candidate_indexes:
        if i in checked:
            continue
        checked.add(i)
        card = cards.nth(i)
        try:
            name, address = await extract_list_card_preview(card)
            name_ok = not target_name or normalize_name(name) == target_name
            addr_ok = not target_address or normalize_address(address) == target_address
            if name_ok and addr_ok:
                return card
        except Exception:
            pass

    if target_name or target_address:
        for i in range(total):
            if i in checked:
                continue
            card = cards.nth(i)
            try:
                name, address = await extract_list_card_preview(card)
                name_ok = not target_name or normalize_name(name) == target_name
                addr_ok = not target_address or normalize_address(address) == target_address
                if name_ok and addr_ok:
                    return card
            except Exception:
                continue

    if 0 <= idx < total:
        return cards.nth(idx)

    return None


async def try_click_locator(locator):
    await locator.scroll_into_view_if_needed(timeout=1200)
    await locator.click(timeout=1800)


async def wait_for_details_panel(page, timeout=4000):
    try:
        await page.locator("h1.ZzIY7hD").first.wait_for(timeout=timeout)
        return True
    except Exception:
        return False


async def click_card_resilient(page, preview):
    card = await find_card_by_preview(page, preview)
    if card is None:
        return False

    click_targets = [
        card.locator("h2 a").first,
        card.locator("h2").first,
        card.locator("div.VtOzPyM").first,
        card,
    ]

    for _ in range(2):
        for target in click_targets:
            try:
                await try_click_locator(target)
                if await wait_for_details_panel(page, timeout=3500):
                    return True
            except Exception:
                pass

        try:
            await card.evaluate("el => el.click()")
            if await wait_for_details_panel(page, timeout=3500):
                return True
        except Exception:
            pass

        try:
            await page.mouse.wheel(0, 180)
            await page.wait_for_timeout(180)
        except Exception:
            pass

    return False


async def extract_name(page):
    try:
        return clean_text(await page.locator("h1.ZzIY7hD").first.inner_text(timeout=1000))
    except Exception:
        return ""


async def extract_category(page):
    try:
        return clean_text(await page.locator("span.qpxuHlU").first.inner_text(timeout=1000))
    except Exception:
        return ""


async def extract_address(page):
    try:
        address_row = page.locator("p.SWIQUYQ").filter(
            has=page.locator("img[src*='pin.png']")
        ).first
        txt = await address_row.inner_text(timeout=1000)
        if txt:
            return clean_text(txt)
    except Exception:
        pass

    try:
        rows = page.locator("p.SWIQUYQ")
        count = await rows.count()
        for i in range(count):
            txt = clean_text(await rows.nth(i).inner_text(timeout=700))
            if txt and "شماره تماس" not in txt and len(txt) > 10:
                return txt
    except Exception:
        pass

    return ""


async def extract_phone(page):
    try:
        phone_row = page.locator("p.SWIQUYQ").filter(
            has=page.locator("img[src*='call.png']")
        ).first
        txt = clean_text(await phone_row.inner_text(timeout=1000))
        txt = txt.replace("شماره تماس:", "").strip()
        if txt:
            return txt
    except Exception:
        pass

    try:
        all_text = clean_text(
            await page.locator("div[data-anchor-name='infobox-container']").inner_text(timeout=1200)
        )
        m = re.search(r"(09\d{9}|0\d{10})", all_text)
        if m:
            return m.group(1)
    except Exception:
        pass

    return ""


async def extract_about(page):
    try:
        p = page.locator("div.MUz5XNN p").first
        return clean_text(await p.inner_text(timeout=800))
    except Exception:
        return ""


async def extract_links(page):
    links = set()

    try:
        anchors = page.locator("div[data-anchor-name='infobox-container'] a")
        count = await anchors.count()

        for i in range(count):
            try:
                href = await anchors.nth(i).get_attribute("href", timeout=600)
                if href:
                    href = href.strip()
                    if href.startswith("/"):
                        href = "https://neshan.org" + href
                    links.add(href)
            except Exception:
                pass
    except Exception:
        pass

    return " | ".join(sorted(links))


async def extract_coordinates(page):
    try:
        url = page.url
        m = re.search(r"@([-0-9.]+),([-0-9.]+)", url)
        if m:
            return f"{m.group(1)},{m.group(2)}"
    except Exception:
        pass
    return ""


async def extract_details(page, city, term):
    return {
        "city": city,
        "search_term": term,
        "name": await extract_name(page),
        "category": await extract_category(page),
        "address": await extract_address(page),
        "phone": await extract_phone(page),
        "about": await extract_about(page),
        "links": await extract_links(page),
        "coordinates": await extract_coordinates(page),
    }


async def back_to_results(page, coord, term):
    if await is_results_page(page):
        return True

    try:
        await page.go_back(timeout=3500)
        if await is_results_page(page):
            return True
    except Exception:
        pass

    button_selectors = [
        "button.qWHyUGd",
        "button:has(img[alt='back'])",
        "button:has(img[alt='menu'])",
        "button:has(img[alt='forward'])",
    ]

    for selector in button_selectors:
        try:
            btn = page.locator(selector).first
            await btn.click(timeout=1500)
            if await is_results_page(page):
                return True
        except Exception:
            pass

    return await ensure_results_page(page, coord, term, max_retry=1)


async def extract_city_area(page, city, coord, area_key, term):
    global stop_requested, seen_global

    results = []

    ready = await ensure_results_page(page, coord, term, max_retry=1)
    if not ready:
        return results

    previews = await collect_card_previews(page)
    pbar = tqdm(previews, desc=f"{area_key} | {term}", unit="card", leave=True)

    results_ready = True

    for preview in pbar:
        if stop_requested:
            break

        preview_name = preview["name"]
        preview_address = preview["address"]

        try:
            if not results_ready and not await ensure_results_page(page, coord, term, max_retry=1):
                pbar.set_postfix({"status": "results_lost"})
                continue

            opened = await click_card_resilient(page, preview)
            if not opened:
                pbar.set_postfix({"status": "skip_click", "saved": len(results)})
                results_ready = True
                continue

            if not await wait_for_details_panel(page, timeout=3500):
                pbar.set_postfix({"status": "skip_details", "saved": len(results)})
                results_ready = await back_to_results(page, coord, term)
                continue

            item = await extract_details(page, city, term)

            if not item["name"]:
                item["name"] = preview_name
            if not item["address"]:
                item["address"] = preview_address

            key_tuple = (
                normalize_value(item["city"]).lower(),
                normalize_name(item["name"]),
                normalize_address(item["address"]),
                normalize_phone(item["phone"]),
            )

            if item["name"] and key_tuple not in seen_global:
                seen_global.add(key_tuple)
                results.append(item)
            else:
                # اگر قبلا با term دیگری آمده باشد، بعدا در merge فایل، search_term ها یکی می‌شوند
                pass

            pbar.set_postfix(
                {
                    "saved": len(results),
                    "name": (item["name"][:18] + "...") if len(item["name"]) > 18 else item["name"],
                }
            )

            results_ready = await back_to_results(page, coord, term)

        except PlaywrightTimeoutError:
            pbar.set_postfix({"status": "timeout", "saved": len(results)})
            results_ready = await back_to_results(page, coord, term)
            continue

        except Exception:
            pbar.set_postfix({"status": "error", "saved": len(results)})
            results_ready = await back_to_results(page, coord, term)
            continue

    return results


def signal_handler(sig, frame):
    global stop_requested
    stop_requested = True
    print("\nStop requested (Ctrl+C). Finishing current step and saving data...", file=sys.stderr)


async def main():
    global stop_requested

    all_results = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            slow_mo=0,
        )

        context = await browser.new_context(
            viewport={"width": 1400, "height": 1000}
        )
        page = await context.new_page()

        area_bar = tqdm(
            CITY_AREAS,
            desc="Areas",
            unit="area",
            file=sys.stderr,
            disable=False,
            leave=False,
        )

        for area in area_bar:
            if stop_requested:
                break

            area_key = area["area_key"]
            city = area["city"]
            coord = area["coord"]

            for term in search_terms:
                if stop_requested:
                    break

                area_bar.set_postfix({"area": area_key, "term": term})

                try:
                    area_data = await extract_city_area(page, city, coord, area_key, term)
                    all_results.extend(area_data)

                    if all_results:
                        save_excel(all_results, "neshan_results.xlsx")
                        all_results.clear()

                except Exception:
                    continue

        if all_results:
            save_excel(all_results, "neshan_results.xlsx")

        await browser.close()


if __name__ == "__main__":
    signal.signal(signal.SIGINT, signal_handler)

    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\nKeyboardInterrupt caught at top-level.", file=sys.stderr)
