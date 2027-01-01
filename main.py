
import os
import re
import time
import json
import logging
from urllib.parse import urlencode
from datetime import datetime

import pandas as pd
import gspread

from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError
)

# =====================================================
# CONFIGURATION
# =====================================================

AMAZON_BASE_URL = "https://www.amazon.in"
AMAZON_DEALS_URL = "https://www.amazon.in/gp/goldbox"

AFFILIATE_TAG = "kriash111-21"

TARGET_PRODUCTS = 50
MAX_SEARCH_PAGES = 15

SEARCH_DELAY = 4
DETAIL_DELAY = 2

# Daily Deals page scrolling
MAX_DEALS_SCROLLS = 12
DEALS_SCROLL_DELAY = 2
MAX_DAILY_DEALS = 300

OUTPUT_DIRECTORY = "output"

EXCEL_FILE = os.path.join(
    OUTPUT_DIRECTORY,
    "amazon_products.xlsx"
)

CSV_FILE = os.path.join(
    OUTPUT_DIRECTORY,
    "amazon_products.csv"
)

IS_CI = os.environ.get("CI", "").lower() == "true"

# =====================================================
# GOOGLE SHEETS CONFIGURATION
# =====================================================

GOOGLE_CREDENTIALS_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "credentials.json"
)

GOOGLE_SPREADSHEET_ID = (
    "1t7W6Wp9aF703gZIDhzAo8Qao1Gp51Apffs9BL3KAkxE"
)

GOOGLE_WORKSHEET_ID = 432452355

DAILY_DEALS_WORKSHEET_NAME = "Daily Deals"

GOOGLE_SHEET_HEADERS = [
    "ProductId",
    "ASIN",
    "ProductName",
    "Price",
    "Category",
    "Keyword",
    "AffiliateUrl",
    "ImageUrl",
    "Description",
    "IsActive",
    "LastPosted",
    "Priority",
    "PostingCount",
    "Rating",
    "ReviewCount",
    "PriceUpdatedAt",
    "Tags",
    "ProductUrl"
]

# =====================================================
# LOGGING
# =====================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(
            "scraper.log",
            encoding="utf-8"
        ),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


# =====================================================
# HELPER FUNCTIONS
# =====================================================

def clean_text(value):

    if not value:
        return ""

    return re.sub(
        r"\s+",
        " ",
        str(value)
    ).strip()


def generate_affiliate_link(asin):

    if not asin:
        return ""

    params = urlencode({
        "tag": AFFILIATE_TAG
    })

    return f"{AMAZON_BASE_URL}/dp/{asin}/?{params}"


def safe_text(locator):

    try:
        if locator.count() > 0:
            return clean_text(
                locator.first.inner_text(timeout=3000)
            )
    except Exception:
        pass

    return ""


def safe_attribute(locator, attribute):

    try:
        if locator.count() > 0:
            return locator.first.get_attribute(attribute)
    except Exception:
        pass

    return ""


def create_output_directory():

    os.makedirs(
        OUTPUT_DIRECTORY,
        exist_ok=True
    )


def extract_asin(value):

    if not value:
        return ""

    value = str(value).strip()

    match = re.search(
        r"(?:dp|gp/product)/([A-Z0-9]{10})",
        value,
        re.IGNORECASE
    )

    if match:
        return match.group(1).upper()

    if re.fullmatch(
        r"[A-Z0-9]{10}",
        value,
        re.IGNORECASE
    ):
        return value.upper()

    return ""


def extract_price(value):

    if not value:
        return ""

    value = clean_text(value)

    match = re.search(
        r"(?:₹|Rs\.?\s*)[\d,]+(?:\.\d{1,2})?",
        value,
        re.IGNORECASE
    )

    return match.group(0) if match else ""


# =====================================================
# GOOGLE SHEETS CONNECTION
# =====================================================

def connect_google_client():

    credentials_json = os.environ.get(
        "GOOGLE_SERVICE_ACCOUNT_JSON",
        ""
    ).strip()

    if credentials_json:

        try:
            service_account_info = json.loads(
                credentials_json
            )

            return gspread.service_account_from_dict(
                service_account_info
            )

        except json.JSONDecodeError as error:

            raise RuntimeError(
                "GOOGLE_SERVICE_ACCOUNT_JSON contains invalid JSON."
            ) from error

    elif os.path.isfile(GOOGLE_CREDENTIALS_FILE):

        return gspread.service_account(
            filename=GOOGLE_CREDENTIALS_FILE
        )

    raise FileNotFoundError(
        "Google credentials not found."
    )


def connect_google_sheet():

    client = connect_google_client()

    spreadsheet = client.open_by_key(
        GOOGLE_SPREADSHEET_ID
    )

    worksheet = spreadsheet.get_worksheet_by_id(
        GOOGLE_WORKSHEET_ID
    )

    if worksheet is None:

        raise RuntimeError(
            "Main Google worksheet not found. "
            "Verify GOOGLE_WORKSHEET_ID."
        )

    return spreadsheet, worksheet


def get_daily_deals_worksheet(spreadsheet):

    try:

        return spreadsheet.worksheet(
            DAILY_DEALS_WORKSHEET_NAME
        )

    except gspread.WorksheetNotFound:

        logger.info(
            "Daily Deals worksheet not found. Creating it."
        )

        return spreadsheet.add_worksheet(
            title=DAILY_DEALS_WORKSHEET_NAME,
            rows=1000,
            cols=len(GOOGLE_SHEET_HEADERS)
        )


# =====================================================
# GOOGLE SHEETS HEADER VALIDATION
# =====================================================

def validate_sheet_headers(worksheet):

    headers = worksheet.row_values(1)

    if not headers:

        headers = GOOGLE_SHEET_HEADERS.copy()

        worksheet.update(
            values=[headers],
            range_name="A1"
        )

        return headers

    missing_headers = [
        header
        for header in GOOGLE_SHEET_HEADERS
        if header not in headers
    ]

    if missing_headers:

        headers.extend(missing_headers)

        worksheet.update(
            values=[headers],
            range_name="A1"
        )

    return headers


# =====================================================
# GOOGLE SHEETS PRODUCT SYNC
# =====================================================

def sync_products_to_google_sheet(products):

    if not products:
        logger.info("No category products to sync.")
        return 0

    spreadsheet, worksheet = connect_google_sheet()

    headers = validate_sheet_headers(
        worksheet
    )

    existing_records = worksheet.get_all_records()

    existing_asins = {}
    max_product_id = 0

    for row_number, record in enumerate(
        existing_records,
        start=2
    ):

        asin = (
            extract_asin(record.get("ASIN"))
            or extract_asin(record.get("ProductUrl"))
            or extract_asin(record.get("AffiliateUrl"))
        )

        if asin and asin not in existing_asins:
            existing_asins[asin] = row_number

        try:
            max_product_id = max(
                max_product_id,
                int(record.get("ProductId") or 0)
            )
        except (TypeError, ValueError):
            pass

    rows_to_append = []
    updates = []
    processed_asins = set()

    for product in products:

        asin = extract_asin(
            product.get("ASIN")
        )

        if not asin or asin in processed_asins:
            continue

        processed_asins.add(asin)

        product_url = (
            product.get("Product URL")
            or f"{AMAZON_BASE_URL}/dp/{asin}/"
        )

        affiliate_url = (
            product.get("Affiliate Link")
            or generate_affiliate_link(asin)
        )

        description = (
            product.get("Description")
            or product.get("Features")
            or ""
        )

        row_number = existing_asins.get(asin)

        if row_number:

            existing_record = existing_records[
                row_number - 2
            ]

            row_data = {
                "ProductId": existing_record.get("ProductId", ""),
                "ASIN": asin,

                "ProductName": (
                    product.get("Product Name")
                    or existing_record.get("ProductName", "")
                ),

                "Price": (
                    product.get("Price")
                    or existing_record.get("Price", "")
                ),

                "Category": (
                    product.get("Category")
                    or existing_record.get("Category", "")
                ),

                "Keyword": (
                    product.get("Category")
                    or existing_record.get("Keyword", "")
                ),

                "AffiliateUrl": affiliate_url,

                "ImageUrl": (
                    product.get("Image URL")
                    or existing_record.get("ImageUrl", "")
                ),

                "Description": (
                    description
                    or existing_record.get("Description", "")
                ),

                "IsActive": True,
                "LastPosted": existing_record.get("LastPosted", ""),
                "Priority": existing_record.get("Priority", ""),
                "PostingCount": existing_record.get("PostingCount", 0),

                "Rating": (
                    product.get("Rating")
                    or existing_record.get("Rating", "")
                ),

                "ReviewCount": (
                    product.get("Review Count")
                    or existing_record.get("ReviewCount", "")
                ),

                "PriceUpdatedAt": (
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    if product.get("Price")
                    else existing_record.get("PriceUpdatedAt", "")
                ),

                "Tags": existing_record.get("Tags", ""),
                "ProductUrl": product_url
            }

            row_values = [
                row_data.get(header, "")
                for header in headers
            ]

            end_column = gspread.utils.rowcol_to_a1(
                row_number,
                len(headers)
            )

            updates.append({
                "range": f"A{row_number}:{end_column}",
                "values": [row_values]
            })

        else:

            max_product_id += 1

            row_data = {
                "ProductId": max_product_id,
                "ASIN": asin,
                "ProductName": product.get("Product Name", ""),
                "Price": product.get("Price", ""),
                "Category": product.get("Category", ""),
                "Keyword": product.get("Category", ""),
                "AffiliateUrl": affiliate_url,
                "ImageUrl": product.get("Image URL", ""),
                "Description": description,
                "IsActive": True,
                "LastPosted": "",
                "Priority": "",
                "PostingCount": 0,
                "Rating": product.get("Rating", ""),
                "ReviewCount": product.get("Review Count", ""),
                "PriceUpdatedAt": (
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    if product.get("Price")
                    else ""
                ),
                "Tags": "",
                "ProductUrl": product_url
            }

            rows_to_append.append([
                row_data.get(header, "")
                for header in headers
            ])

    if updates:

        worksheet.batch_update(
            updates,
            value_input_option="USER_ENTERED"
        )

    if rows_to_append:

        worksheet.append_rows(
            rows_to_append,
            value_input_option="USER_ENTERED"
        )

    logger.info(
        "Main sheet sync: New=%s Updated=%s",
        len(rows_to_append),
        len(updates)
    )

    return len(rows_to_append) + len(updates)


# =====================================================
# DAILY DEALS GOOGLE SHEET SYNC
# =====================================================

def sync_daily_deals_to_google_sheet(deals):

    if not deals:

        logger.warning(
            "No Daily Deals found. Existing sheet data preserved."
        )

        return 0

    # Remove duplicate ASINs before replacing sheet data.
    unique_deals = {}
    for deal in deals:

        asin = extract_asin(
            deal.get("ASIN")
        )

        if asin and asin not in unique_deals:
            unique_deals[asin] = deal

    deals = list(unique_deals.values())

    if not deals:
        logger.warning("No valid Daily Deals ASINs found.")
        return 0

    spreadsheet, _ = connect_google_sheet()

    worksheet = get_daily_deals_worksheet(
        spreadsheet
    )

    headers = validate_sheet_headers(
        worksheet
    )

    rows = []

    for index, deal in enumerate(deals, start=1):

        asin = extract_asin(
            deal.get("ASIN")
        )

        row_data = {
            "ProductId": index,
            "ASIN": asin,
            "ProductName": deal.get("Product Name", ""),
            "Price": deal.get("Price", ""),
            "Category": deal.get("Category", "Daily Deals"),
            "Keyword": "Amazon Daily Deals",
            "AffiliateUrl": (
                deal.get("Affiliate Link")
                or generate_affiliate_link(asin)
            ),
            "ImageUrl": deal.get("Image URL", ""),
            "Description": (
                deal.get("Description")
                or deal.get("Features")
                or ""
            ),
            "IsActive": True,
            "LastPosted": "",
            "Priority": "",
            "PostingCount": 0,
            "Rating": deal.get("Rating", ""),
            "ReviewCount": deal.get("Review Count", ""),
            "PriceUpdatedAt": datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            ),
            "Tags": "Daily Deal",
            "ProductUrl": (
                deal.get("Product URL")
                or f"{AMAZON_BASE_URL}/dp/{asin}/"
            )
        }

        rows.append([
            row_data.get(header, "")
            for header in headers
        ])

    # IMPORTANT:
    # Clear old data only after new deals have been collected.
    last_row = worksheet.row_count

    if last_row > 1:

        worksheet.batch_clear([
            f"A2:{gspread.utils.rowcol_to_a1(last_row, len(headers))}"
        ])

    worksheet.update(
        values=rows,
        range_name=f"A2:{gspread.utils.rowcol_to_a1(len(rows) + 1, len(headers))}",
        value_input_option="USER_ENTERED"
    )

    logger.info(
        "Daily Deals sheet replaced successfully. Total deals: %s",
        len(rows)
    )

    return len(rows)


# =====================================================
# AMAZON ACCESS CHECK
# =====================================================

def check_access(page):

    current_url = page.url.lower()

    if (
        "captcha" in current_url
        or "validatecaptcha" in current_url
    ):

        raise RuntimeError(
            "Amazon CAPTCHA detected. Scraping stopped."
        )

    try:

        body = page.locator("body").inner_text(
            timeout=5000
        ).lower()

    except Exception:
        body = ""

    restricted_messages = [
        "robot check",
        "enter the characters you see below",
        "unusual traffic",
        "automated access to amazon data",
        "sorry, we just need to make sure"
    ]

    for message in restricted_messages:

        if message in body:

            raise RuntimeError(
                f"Amazon access restriction detected: {message}"
            )


# =====================================================
# AMAZON SEARCH PRODUCTS
# =====================================================


def search_products(page, category, target_count):

    logger.info("Searching category: %s", category)

    products = {}

    for page_number in range(1, MAX_SEARCH_PAGES + 1):

        if len(products) >= target_count:
            break

        search_url = (
            f"{AMAZON_BASE_URL}/s?"
            f"{urlencode({'k': category, 'page': page_number})}"
        )

        try:

            logger.info(
                "Opening search URL: %s",
                search_url
            )

            response = page.goto(
                search_url,
                wait_until="domcontentloaded",
                timeout=60000
            )

            page.wait_for_timeout(3000)

            logger.info(
                "DEBUG | Category=%s | Page=%s | HTTP Status=%s | URL=%s | Title=%s",
                category,
                page_number,
                response.status if response else "No response",
                page.url,
                page.title()
            )

            # Check CAPTCHA and Amazon access restrictions.
            check_access(page)

            cards = page.locator(
                '[data-component-type="s-search-result"]'
            )

            cards_count = cards.count()

            logger.info(
                "DEBUG | Category=%s | Page=%s | Product Cards=%s",
                category,
                page_number,
                cards_count
            )

            # Log sample ASINs for diagnosis.
            sample_asins = []

            for i in range(min(cards_count, 3)):

                sample_asins.append(
                    cards.nth(i).get_attribute("data-asin")
                )

            logger.info(
                "DEBUG | Sample ASINs: %s",
                sample_asins
            )

            # If no cards are found, inspect the returned page.
            if cards_count == 0:

                body_text = safe_text(
                    page.locator("body")
                )

                logger.warning(
                    "DEBUG | No product cards found. Page content: %s",
                    body_text[:1000]
                )

                logger.warning(
                    "DEBUG | Page HTML preview: %s",
                    page.locator("body").inner_html(timeout=5000)[:1500]
                )

            for index in range(cards_count):

                card = cards.nth(index)

                asin = extract_asin(
                    card.get_attribute("data-asin")
                )

                if not asin or asin in products:
                    continue

                title = safe_text(
                    card.locator("h2 span")
                )

                image = safe_attribute(
                    card.locator("img.s-image"),
                    "src"
                )

                rating = safe_text(
                    card.locator(
                        'span[aria-label*="out of 5 stars"]'
                    )
                )

                review_count = safe_text(
                    card.locator(
                        'a[href*="customerReviews"] span.a-size-base'
                    )
                )

                price = safe_text(
                    card.locator(
                        "span.a-price span.a-offscreen"
                    )
                )

                products[asin] = {
                    "Category": category,
                    "ASIN": asin,
                    "Product Name": title,
                    "Brand": "",
                    "Description": "",
                    "Features": "",
                    "Price": extract_price(price),
                    "Rating": rating,
                    "Review Count": review_count,
                    "Image URL": image,
                    "Product URL": f"{AMAZON_BASE_URL}/dp/{asin}/",
                    "Affiliate Link": generate_affiliate_link(asin),
                    "Details Status": "Pending",
                    "Scraped At": datetime.now().strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                }

                if len(products) >= target_count:
                    break

            logger.info(
                "%s: collected %s / %s",
                category,
                len(products),
                target_count
            )

            time.sleep(SEARCH_DELAY)

        except PlaywrightTimeoutError:

            logger.warning(
                "Search page timeout: %s",
                page_number
            )

        except RuntimeError:
            raise

        except Exception:

            logger.exception(
                "Search error in category %s",
                category
            )

            break

    return list(products.values())


# =====================================================
# PRODUCT DETAILS
# =====================================================

def scrape_product_details(page, product):

    asin = product["ASIN"]

    try:

        page.goto(
            f"{AMAZON_BASE_URL}/dp/{asin}/",
            wait_until="domcontentloaded",
            timeout=60000
        )

        page.wait_for_timeout(1500)

        check_access(page)

        title = safe_text(
            page.locator("#productTitle")
        )

        if title:
            product["Product Name"] = title

        brand = safe_text(
            page.locator("#bylineInfo")
        )

        if brand:
            product["Brand"] = brand

        feature_elements = page.locator(
            "#feature-bullets ul li span.a-list-item"
        )

        features = []

        for index in range(
            min(feature_elements.count(), 10)
        ):

            feature = clean_text(
                feature_elements.nth(index).inner_text(
                    timeout=2000
                )
            )

            if feature and feature not in features:
                features.append(feature)

        product["Features"] = " | ".join(features)
        product["Description"] = " ".join(features)

        rating = safe_text(
            page.locator("#acrPopover")
        )

        if rating:
            product["Rating"] = rating

        reviews = safe_text(
            page.locator("#acrCustomerReviewText")
        )

        if reviews:
            product["Review Count"] = reviews

        image = safe_attribute(
            page.locator("#landingImage"),
            "src"
        )

        if image:
            product["Image URL"] = image

        price = safe_text(
            page.locator(
                "span.a-price span.a-offscreen"
            )
        )

        if price:
            product["Price"] = extract_price(price)

        product["Details Status"] = "Success"

    except RuntimeError:
        raise

    except Exception as error:

        logger.warning(
            "Partial details for %s: %s",
            asin,
            error
        )

        product["Details Status"] = "Partial"

    time.sleep(DETAIL_DELAY)

    return product


# =====================================================
# AMAZON DAILY DEALS SCRAPER
# =====================================================

def scrape_daily_deals(page):

    logger.info("Opening Amazon Daily Deals page.")

    deals = {}

    try:

        page.goto(
            AMAZON_DEALS_URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        page.wait_for_timeout(3000)

        check_access(page)

        previous_count = 0

        for scroll_number in range(
            MAX_DEALS_SCROLLS
        ):

            check_access(page)

            # Common Amazon deal card selectors.
            cards = page.locator(
                '[data-testid="deal-card"], '
                '.DealGridItem, '
                '[data-deal-id], '
                '[data-testid*="deal"]'
            )

            for index in range(cards.count()):

                card = cards.nth(index)

                # ASIN can be inside a link or card attribute.
                asin = extract_asin(
                    card.get_attribute("data-asin")
                )

                if not asin:

                    links = card.locator(
                        'a[href*="/dp/"], '
                        'a[href*="/gp/product/"]'
                    )

                    for link_index in range(
                        links.count()
                    ):

                        asin = extract_asin(
                            safe_attribute(
                                links.nth(link_index),
                                "href"
                            )
                        )

                        if asin:
                            break

                if not asin or asin in deals:
                    continue

                title = safe_text(
                    card.locator(
                        '[data-testid*="title"], '
                        '.DealContent h2, '
                        'a[aria-label]'
                    )
                )

                if not title:

                    title = safe_text(
                        card.locator("img")
                    )

                image = safe_attribute(
                    card.locator("img"),
                    "src"
                )

                price = safe_text(
                    card.locator(
                        "span.a-price span.a-offscreen"
                    )
                )

                rating = safe_text(
                    card.locator(
                        'span[aria-label*="out of 5 stars"]'
                    )
                )

                review_count = safe_text(
                    card.locator(
                        'a[href*="customerReviews"] span'
                    )
                )

                deal_text = safe_text(card)

                if not title:

                    title = (
                        safe_attribute(
                            card.locator("img"),
                            "alt"
                        )
                    )

                deals[asin] = {
                    "Category": "Daily Deals",
                    "ASIN": asin,
                    "Product Name": title,
                    "Brand": "",
                    "Description": deal_text[:1000],
                    "Features": deal_text[:1000],
                    "Price": extract_price(price),
                    "Rating": rating,
                    "Review Count": review_count,
                    "Image URL": image,
                    "Product URL": f"{AMAZON_BASE_URL}/dp/{asin}/",
                    "Affiliate Link": generate_affiliate_link(asin),
                    "Details Status": "Deal Page",
                    "Scraped At": datetime.now().strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                }

                if len(deals) >= MAX_DAILY_DEALS:
                    break

            logger.info(
                "Daily Deals scroll %s: %s products",
                scroll_number + 1,
                len(deals)
            )

            if len(deals) >= MAX_DAILY_DEALS:
                break

            if len(deals) == previous_count:
                # Continue scrolling to allow lazy loading.
                pass

            previous_count = len(deals)

            page.evaluate(
                "window.scrollTo(0, document.body.scrollHeight)"
            )

            page.wait_for_timeout(
                DEALS_SCROLL_DELAY * 1000
            )

        logger.info(
            "Daily Deals collection finished: %s",
            len(deals)
        )

    except RuntimeError:
        raise

    except PlaywrightTimeoutError:

        logger.warning(
            "Daily Deals page timed out."
        )

    except Exception:

        logger.exception(
            "Daily Deals scraping error."
        )

    return list(deals.values())


# =====================================================
# EXPORT EXCEL AND CSV
# =====================================================

def export_results(all_products, daily_deals=None):

    create_output_directory()

    daily_deals = daily_deals or []

    dataframe = pd.DataFrame(
        all_products
    )

    if not dataframe.empty:

        dataframe.drop_duplicates(
            subset=["ASIN"],
            keep="first",
            inplace=True
        )

    deals_dataframe = pd.DataFrame(
        daily_deals
    )

    if not deals_dataframe.empty:

        deals_dataframe.drop_duplicates(
            subset=["ASIN"],
            keep="first",
            inplace=True
        )

    if not dataframe.empty:

        dataframe.to_csv(
            CSV_FILE,
            index=False,
            encoding="utf-8-sig"
        )

    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl"
    ) as writer:

        if not dataframe.empty:

            dataframe.to_excel(
                writer,
                sheet_name="All Products",
                index=False
            )

            for category, category_df in dataframe.groupby(
                "Category"
            ):

                sheet_name = re.sub(
                    r'[\\/*?:\[\]]',
                    "_",
                    str(category)
                )[:31]

                category_df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False
                )

        if not deals_dataframe.empty:

            deals_dataframe.to_excel(
                writer,
                sheet_name="Daily Deals",
                index=False
            )

        for worksheet in writer.book.worksheets:

            worksheet.freeze_panes = "A2"

            worksheet.auto_filter.ref = (
                worksheet.dimensions
            )

            for column in worksheet.columns:

                column_letter = (
                    column[0].column_letter
                )

                max_length = max(
                    len(str(cell.value or "")[:60])
                    for cell in column
                )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max(max_length + 2, 12),
                    60
                )

    logger.info("Excel generated: %s", EXCEL_FILE)


# =====================================================
# MAIN APPLICATION
# =====================================================

def main():

    create_output_directory()

    print("\n======================================")
    print(" AMAZON INDIA PRODUCT RESEARCH TOOL")
    print("======================================")

    categories_from_env = os.environ.get(
        "SCRAPER_CATEGORIES",
        ""
    ).strip()

    if categories_from_env:

        raw_categories = categories_from_env

    elif IS_CI:

        raise RuntimeError(
            "SCRAPER_CATEGORIES is missing."
        )

    else:

        print(
            "\nEnter categories separated by semicolons."
        )

        raw_categories = input(
            "\nEnter categories: "
        )

    categories = [
        clean_text(category)
        for category in raw_categories.split(";")
        if clean_text(category)
    ]

    if not categories:
        raise ValueError("No categories supplied.")

    target_from_env = os.environ.get(
        "SCRAPER_TARGET",
        ""
    ).strip()

    if target_from_env:

        target = int(target_from_env)

    elif IS_CI:

        target = TARGET_PRODUCTS

    else:

        target = int(
            input(
                f"Products per category (default {TARGET_PRODUCTS}): "
            ) or TARGET_PRODUCTS
        )

    if target <= 0:
        raise ValueError("Invalid product count.")

    logger.info("Categories: %s", categories)
    logger.info("Products per category: %s", target)

    all_products = []
    daily_deals = []

    browser = None

    try:

        with sync_playwright() as playwright:

            browser = playwright.chromium.launch(
                headless=IS_CI
            )

            context = browser.new_context(
                locale="en-IN",
                viewport={
                    "width": 1366,
                    "height": 900
                }
            )

            page = context.new_page()

            if not IS_CI:

                page.goto(
                    AMAZON_BASE_URL,
                    wait_until="domcontentloaded",
                    timeout=60000
                )

                print("\nAmazon browser opened.")

                input(
                    "\nPress ENTER to start scraping..."
                )

            # -----------------------------------------
            # CATEGORY SCRAPING
            # -----------------------------------------

            for category in categories:

                print(
                    f"\nProcessing category: {category}"
                )

                products = search_products(
                    page,
                    category,
                    target
                )

                logger.info(
                    "%s products found in %s",
                    len(products),
                    category
                )

                for index, product in enumerate(
                    products,
                    start=1
                ):

                    print(
                        f"{category}: {index}/{len(products)}"
                    )

                    detailed_product = scrape_product_details(
                        page,
                        product
                    )

                    all_products.append(
                        detailed_product
                    )

            # -----------------------------------------
            # DAILY DEALS SCRAPING
            # -----------------------------------------

            print("\nProcessing Amazon Daily Deals...")

            daily_deals = scrape_daily_deals(page)

            print(
                "\nDaily Deals found:",
                len(daily_deals)
            )

            # Try to get detailed information for deals.
            for index, deal in enumerate(
                daily_deals
            ):

                print(
                    f"Daily Deal details: {index + 1}/{len(daily_deals)}"
                )

                scrape_product_details(
                    page,
                    deal
                )

            # -----------------------------------------
            # MAIN GOOGLE SHEET SYNC
            # -----------------------------------------

            try:

                sync_result = sync_products_to_google_sheet(
                    all_products
                )

                logger.info(
                    "Main sheet sync completed: %s",
                    sync_result
                )

            except Exception:

                logger.exception(
                    "Main Google Sheet sync failed."
                )

            # -----------------------------------------
            # DAILY DEALS GOOGLE SHEET SYNC
            # -----------------------------------------

            if daily_deals:

                try:

                    deals_result = sync_daily_deals_to_google_sheet(
                        daily_deals
                    )

                    logger.info(
                        "Daily Deals sync completed: %s",
                        deals_result
                    )

                except Exception:

                    logger.exception(
                        "Daily Deals Google Sheet sync failed."
                    )

            # -----------------------------------------
            # EXPORT
            # -----------------------------------------

            export_results(
                all_products,
                daily_deals
            )

    except KeyboardInterrupt:

        logger.warning(
            "Scraping stopped by user."
        )

    except RuntimeError as error:

        logger.error(
            "Runtime/access error: %s",
            error
        )

        print(
            "\nScraper stopped:",
            error
        )

    except Exception:

        logger.exception(
            "Application error."
        )

        raise

    finally:

        if browser is not None:

            try:
                browser.close()
            except Exception:
                logger.exception(
                    "Could not close browser."
                )

    print("\n======================================")
    print(" SCRAPING FINISHED")
    print("======================================")

    print(
        "\nCategory products:",
        len(all_products)
    )

    print(
        "Daily Deals:",
        len(daily_deals)
    )

    print(
        "\nExcel file:",
        EXCEL_FILE
    )

    print(
        "CSV file:",
        CSV_FILE
    )


# =====================================================
# APPLICATION ENTRY POINT
# =====================================================

if __name__ == "__main__":
    main()
