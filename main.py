import argparse
import json
import random
import time
from dataclasses import asdict, dataclass
from pathlib import Path

import pandas as pd
from playwright.sync_api import sync_playwright

# --------------------- CONFIG ---------------------
OUTPUT_JSON = "businesses_output.json"
OUTPUT_XLSX = "businesses_output.xlsx"
OUTPUT_CSV = "businesses_output.csv"
COOKIES_FILE = "cookies.json"
LOCATIONS_FILE = "locations.txt"
CATEGORIES_FILE = "categories.txt"
DELAY_BETWEEN_SEARCHES = (4, 8)


# --------------------- DATA MODELS ---------------------

@dataclass
class Business:
    store_name: str = None
    description: str = None
    address: str = None
    phone: str = None
    website: str = None
    review_score: float = None
    review_count: int = None


# --------------------- FILE UTILITIES ---------------------

def load_locations(file_path=LOCATIONS_FILE):
    with open(file_path, "r", encoding="utf-8") as f:
        lines = [line.strip() for line in f if line.strip()]
    return lines


def load_categories(file_path=CATEGORIES_FILE):
    with open(file_path, "r", encoding="utf-8") as f:
        lines = [line.strip() for line in f if line.strip()]
    return lines


def load_existing_results(output_path):
    try:
        with open(str(output_path), "r", encoding="utf-8") as f:
            results = json.load(f)
            done_set = {
                (
                    entry.get("search_location"),
                    entry.get("search_category"),
                )
                for entry in results
                if entry.get("search_location") and entry.get("search_category")
            }
            return results, done_set
    except FileNotFoundError:
        return [], set()


def save_progress(results, output_path):
    with open(str(output_path), "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)


def normalize_and_dedupe_df(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    df = df.copy()
    df["website"] = df["website"].astype(str).str.strip()
    df = df[~df["website"].isin(["", "None", "nan", "NaN"])].copy()

    for column in ["store_name", "address", "phone", "website"]:
        if column in df.columns:
            df[column] = df[column].astype(str).str.strip()

    df = df.drop_duplicates()
    dedupe_subset = [
        column for column in ["store_name", "address", "phone", "website"] if column in df.columns
    ]
    if dedupe_subset:
        df = df.drop_duplicates(subset=dedupe_subset, keep="first")

    return df


def write_excel(df: pd.DataFrame, output_path: Path):
    writer = pd.ExcelWriter(output_path, engine="xlsxwriter")
    df.to_excel(writer, sheet_name="Stores", index=False)
    workbook = writer.book
    worksheet = writer.sheets["Stores"]

    header_format = workbook.add_format(
        {
            "bold": True,
            "text_wrap": False,
            "valign": "vcenter",
            "fg_color": "#D7E4BC",
            "border": 1,
        }
    )

    for col_num, value in enumerate(df.columns.values):
        worksheet.write(0, col_num, value, header_format)

    for i, col in enumerate(df.columns):
        column_len = df[col].astype(str).str.len().max()
        column_len = max(column_len, len(col)) + 2
        worksheet.set_column(i, i, min(column_len, 50))

    writer.close()


def write_csv(df: pd.DataFrame, output_path: Path):
    df.to_csv(output_path, index=False)


# --------------------- SCRAPING HELPERS ---------------------

def random_sleep(min_sec=4, max_sec=8):
    time.sleep(random.uniform(min_sec, max_sec))


def get_detail_signature(page):
    try:
        name_text = page.locator('//h1[contains(@class, "DUwDvf")]').inner_text().strip()
    except:
        name_text = ""

    try:
        address_text = page.locator(
            '//button[@data-item-id="address"]//div[contains(@class, "fontBodyMedium")]'
        ).inner_text().strip()
    except:
        address_text = ""

    signature = f"{name_text} | {address_text}".strip(" |")
    return signature or None


def wait_for_listing_details(page, previous_signature=None, timeout_sec=7):
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        current_signature = get_detail_signature(page)
        if current_signature and current_signature != previous_signature:
            return current_signature
        time.sleep(0.2)
    return get_detail_signature(page)


def scroll_to_load_all_results(page):
    try:
        page.wait_for_selector("div[role=\"article\"]", timeout=10000)
    except:
        print("⚠️ No results found to scroll.")
        return

    previously_counted = 0
    no_change_attempts = 0
    while True:
        listings = page.locator("div[role=\"article\"]")
        currently_counted = listings.count()

        if currently_counted == previously_counted:
            no_change_attempts += 1
            if no_change_attempts >= 2:
                break
        else:
            no_change_attempts = 0

        try:
            listings.nth(currently_counted - 1).hover()
            page.mouse.wheel(0, 10000)
        except Exception:
            pass

        try:
            page.wait_for_function(
                f"document.querySelectorAll('div[role=\\'article\\']').length > {currently_counted}",
                timeout=3000,
            )
        except:
            pass

        previously_counted = currently_counted


def scrape_google_maps_for_query(page, location, category, all_results, output_path):
    query = f"{category}, {location}"
    page.goto("https://www.google.com/maps", timeout=60000)
    page.wait_for_selector('input[name="q"]', timeout=15000)

    search_box = page.locator('input[name="q"]').first
    search_box.fill(query)
    page.keyboard.press("Enter")

    page.wait_for_selector("div[role=\"article\"]", timeout=15000)
    scroll_to_load_all_results(page)

    listings = page.locator("div[role=\"article\"]")
    listing_count = listings.count()
    results = []
    seen_business_keys = set()

    print(f"📌 Found {listing_count} listings for '{category}' in {location}.")
    previous_signature = None

    for index in range(listing_count):
        business = Business()
        try:
            listing = listings.nth(index)
            listing.scroll_into_view_if_needed()
            listing.click()
            current_signature = wait_for_listing_details(page, previous_signature)
            if not current_signature:
                print(f"⚠️ Skipping listing {index + 1}/{listing_count}: details did not load.")
                continue
            previous_signature = current_signature

            if page.locator('span.aSftqf', has_text="Permanently closed").count() > 0:
                continue

            try:
                business.store_name = page.locator('//h1[contains(@class, "DUwDvf")]').inner_text().strip()
            except:
                business.store_name = "N/A"

            try:
                desc_locator = page.locator("div.PYvSYb")
                if desc_locator.count() > 0:
                    business.description = desc_locator.first.inner_text().strip()
            except:
                pass

            try:
                business.address = page.locator(
                    '//button[@data-item-id="address"]//div[contains(@class, "fontBodyMedium")]'
                ).inner_text().strip()
            except:
                pass

            try:
                business.phone = page.locator(
                    '//button[contains(@data-item-id, "phone:tel:")]//div[contains(@class, "fontBodyMedium")]'
                ).inner_text().strip()
            except:
                pass

            try:
                website_locator = page.locator(
                    '//a[contains(@data-item-id, "authority")]//div[contains(@class, "fontBodyMedium")]'
                )
                if website_locator.count() > 0:
                    business.website = website_locator.first.inner_text().strip()
            except:
                pass

            try:
                score_str = page.locator('//div[contains(@class, "F7nice")]//span[@aria-hidden="true"]').first.inner_text().strip()
                business.review_score = float(score_str)

                count_str = page.locator(
                    '//div[contains(@class, "F7nice")]//span[contains(@aria-label, "reviews")]'
                ).first.inner_text().strip()
                match = re.search(r"\d+", count_str.replace(",", ""))
                if match:
                    business.review_count = int(match.group())
            except:
                pass

            data_dict = asdict(business)
            data_dict["search_location"] = location
            data_dict["search_category"] = category

            business_key = (
                data_dict.get("store_name"),
                data_dict.get("address"),
                data_dict.get("phone"),
                data_dict.get("website"),
            )
            if business_key in seen_business_keys:
                print(f"⏭️ Skipping duplicate listing: {business.store_name}")
                continue

            seen_business_keys.add(business_key)
            results.append(data_dict)
            all_results.append(data_dict)
            save_progress(all_results, output_path)
            print(f"💾 Saved: {business.store_name}")

        except Exception as e:
            print("❌ Error while scraping listing:", e)

    return results


def save_final_output(all_results, output_format, xlsx_path: Path, csv_path: Path):
    df = pd.DataFrame(all_results)
    df = normalize_and_dedupe_df(df)

    if output_format == "xlsx":
        write_excel(df, xlsx_path)
        print(f"✅ Final Excel saved to {xlsx_path}")
    elif output_format == "csv":
        write_csv(df, csv_path)
        print(f"✅ Final CSV saved to {csv_path}")


def parse_args():
    parser = argparse.ArgumentParser(description="Google Maps scraping and export")
    parser.add_argument(
        "--format",
        choices=["xlsx", "csv"],
        default="xlsx",
        help="Output format for the final export",
    )
    return parser.parse_args()


# --------------------- MAIN ---------------------

def main():
    args = parse_args()
    all_results, completed_combos = load_existing_results(Path(OUTPUT_JSON))
    locations = load_locations()
    categories = load_categories()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()

        cookies_path = Path(COOKIES_FILE)
        if cookies_path.exists():
            try:
                with cookies_path.open("r", encoding="utf-8") as f:
                    content = f.read().strip()
                    if content:
                        cookies = json.loads(content)
                        context.add_cookies(cookies)
                        print("✅ Cookies loaded.")
                    else:
                        print("⚠️ cookies.json exists but is empty.")
                        print("Problem: cookies.json must contain a valid JSON array of cookies.")
                        print("Create it by signing in to Google Maps in the browser and letting this script save cookies for you,")
                        print("or provide a valid Playwright cookies JSON file with the same filename.")
            except json.JSONDecodeError:
                print("⚠️ cookies.json exists but contains invalid JSON.")
                print("Problem: cookies.json is not valid JSON.")
                print("Create a valid cookies.json by exporting cookies from a signed-in browser session and saving them as a JSON array.")
            except Exception as e:
                print(f"⚠️ Failed to load cookies.json: {e}")
                print("Problem: there was an error reading cookies.json.")
                print("Create or replace cookies.json with a valid JSON cookies array from Playwright.")
        else:
            print("⚠️ No cookies.json found. Proceeding without cookies.")

        page = context.new_page()

        for location in locations:
            for category in categories:
                combo_key = (location, category)
                if combo_key in completed_combos:
                    print(f"⏭️ Skipping already processed: '{category}' in {location}")
                    continue

                print(f"\n🔍 Searching: {category}, {location}")
                try:
                    results = scrape_google_maps_for_query(
                        page,
                        location,
                        category,
                        all_results,
                        Path(OUTPUT_JSON),
                    )
                    completed_combos.add(combo_key)
                    print(f"✅ Completed '{category}' in {location}: {len(results)} listings scraped.")
                except Exception as e:
                    print(f"❌ Error on '{category}' in {location}: {e}")
                    continue

                random_sleep(*DELAY_BETWEEN_SEARCHES)

        try:
            with open(COOKIES_FILE, "w", encoding="utf-8") as f:
                json.dump(context.cookies(), f, indent=2)
                print("\n💾 Cookies saved.")
        except Exception as e:
            print("⚠️ Failed to save cookies:", e)

        browser.close()

    save_final_output(all_results, args.format, Path(OUTPUT_XLSX), Path(OUTPUT_CSV))
    print(f"🎉 Scraping complete. {len(all_results)} total listings collected.")


if __name__ == "__main__":
    main()
