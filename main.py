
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
AFFILIATE_TAG = "kriash111-21"

TARGET_PRODUCTS = 50
MAX_SEARCH_PAGES = 15

SEARCH_DELAY = 4
DETAIL_DELAY = 3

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


# =====================================================
# GOOGLE SHEETS CONNECTION
# =====================================================

def connect_google_sheet():

    credentials_json = os.environ.get(
        "GOOGLE_SERVICE_ACCOUNT_JSON",
        ""
    ).strip()

    if credentials_json:

        try:
            service_account_info = json.loads(
                credentials_json
            )

            client = gspread.service_account_from_dict(
                service_account_info
            )

        except json.JSONDecodeError as error:

            raise RuntimeError(
                "GOOGLE_SERVICE_ACCOUNT_JSON contains invalid JSON."
            ) from error

    elif os.path.isfile(GOOGLE_CREDENTIALS_FILE):

        client = gspread.service_account(
            filename=GOOGLE_CREDENTIALS_FILE
        )

    else:

        raise FileNotFoundError(
            "Google credentials not found. Configure "
            "GOOGLE_SERVICE_ACCOUNT_JSON in GitHub Secrets "
            "or provide credentials.json locally."
        )

    spreadsheet = client.open_by_key(
        GOOGLE_SPREADSHEET_ID
    )

    worksheet = spreadsheet.get_worksheet_by_id(
        GOOGLE_WORKSHEET_ID
    )

    if worksheet is None:
        raise RuntimeError(
            "Google worksheet not found. Verify the worksheet gid."
        )

    return worksheet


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

        logger.info(
            "Adding missing Google Sheet headers: %s",
            missing_headers
        )

        headers.extend(missing_headers)

        worksheet.update(
            values=[headers],
            range_name="A1"
        )

    return headers


# =====================================================
# GOOGLE SHEETS SYNC
# =====================================================

def sync_products_to_google_sheet(products):

    if not products:

        logger.info("No products to sync.")

        return 0

    worksheet = connect_google_sheet()

    headers = validate_sheet_headers(
        worksheet
    )

    existing_records = worksheet.get_all_records()

    existing_asins = {}

    max_product_id = 0

    # -------------------------------------------------
    # LOAD EXISTING PRODUCTS
    # -------------------------------------------------

    for row_number, record in enumerate(
        existing_records,
        start=2
    ):

        asin = (
            extract_asin(record.get("ASIN"))
            or extract_asin(record.get("ProductUrl"))
            or extract_asin(record.get("AffiliateUrl"))
        )

        if asin:

            existing_asins[asin] = row_number

        try:

            max_product_id = max(
                max_product_id,
                int(record.get("ProductId") or 0)
            )

        except (TypeError, ValueError):
            pass

    rows_to_append = []

    updated_count = 0

    # -------------------------------------------------
    # PROCESS PRODUCTS
    # -------------------------------------------------

    for product in products:

        asin = str(
            product.get("ASIN", "")
        ).strip().upper()

        if not re.fullmatch(
            r"[A-Z0-9]{10}",
            asin
        ):

            logger.warning(
                "Skipping invalid ASIN: %s",
                product.get("Product Name", "")
            )

            continue

        product_url = (
            product.get("Product URL")
            or f"{AMAZON_BASE_URL}/dp/{asin}/"
        )

        affiliate_url = (
            product.get("Affiliate Link")
            or generate_affiliate_link(asin)
        )

        description = (
            product.get("Description", "")
            or product.get("Features", "")
        )

        # -------------------------------------------------
        # EXISTING PRODUCT
        # -------------------------------------------------

        if asin in existing_asins:

            row_number = existing_asins[asin]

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

                "Price": existing_record.get("Price", ""),

                "Category": (
                    product.get("Category")
                    or existing_record.get("Category", "")
                ),

                "Keyword": (
                    product.get("Category")
                    or existing_record.get("Keyword", "")
                ),

                "AffiliateUrl": (
                    affiliate_url
                    or existing_record.get("AffiliateUrl", "")
                ),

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

                "PriceUpdatedAt": existing_record.get("PriceUpdatedAt", ""),

                "Tags": existing_record.get("Tags", ""),

                "ProductUrl": (
                    product_url
                    or existing_record.get("ProductUrl", "")
                )
            }

            row_values = [
                row_data.get(header, "")
                for header in headers
            ]

            end_column = gspread.utils.rowcol_to_a1(
                row_number,
                len(headers)
            )

            worksheet.update(
                values=[row_values],
                range_name=f"A{row_number}:{end_column}"
            )

            updated_count += 1

            logger.info(
                "Updated existing product: %s | Row: %s",
                asin,
                row_number
            )

        # -------------------------------------------------
        # NEW PRODUCT
        # -------------------------------------------------

        else:

            max_product_id += 1

            row_data = {
                "ProductId": max_product_id,
                "ASIN": asin,
                "ProductName": product.get("Product Name", ""),
                "Price": "",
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
                "PriceUpdatedAt": "",
                "Tags": "",
                "ProductUrl": product_url
            }

            row_values = [
                row_data.get(header, "")
                for header in headers
            ]

            rows_to_append.append(
                row_values
            )

            logger.info(
                "New product identified: %s",
                asin
            )

            # Avoid duplicates within the same batch.
            existing_asins[asin] = -1

    # -------------------------------------------------
    # APPEND NEW PRODUCTS
    # -------------------------------------------------

    if rows_to_append:

        worksheet.append_rows(
            rows_to_append,
            value_input_option="USER_ENTERED"
        )

    logger.info(
        "Google Sheets sync completed. New: %s | Updated: %s",
        len(rows_to_append),
        updated_count
    )

    return len(rows_to_append) + updated_count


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
# SEARCH AMAZON PRODUCTS
# =====================================================

def search_products(page, category, target_count):

    logger.info(
        "Searching category: %s",
        category
    )

    products = {}

    for page_number in range(
        1,
        MAX_SEARCH_PAGES + 1
    ):

        if len(products) >= target_count:
            break

        search_url = (
            f"{AMAZON_BASE_URL}/s?"
            f"k={category.replace(' ', '+')}"
            f"&page={page_number}"
        )

        logger.info(
            "Opening search page %s",
            page_number
        )

        try:

            page.goto(
                search_url,
                wait_until="domcontentloaded",
                timeout=60000
            )

            page.wait_for_timeout(2000)

            check_access(page)

            cards = page.locator(
                '[data-component-type="s-search-result"]'
            )

            card_count = cards.count()

            logger.info(
                "Product cards found: %s",
                card_count
            )

            for index in range(card_count):

                card = cards.nth(index)

                asin = card.get_attribute(
                    "data-asin"
                )

                if not asin:
                    continue

                asin = asin.upper()

                if not re.fullmatch(
                    r"[A-Z0-9]{10}",
                    asin
                ):
                    continue

                if asin in products:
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
                        'a[href*="customerReviews"] '
                        'span.a-size-base'
                    )
                )

                products[asin] = {
                    "Category": category,
                    "ASIN": asin,
                    "Product Name": title,
                    "Brand": "",
                    "Description": "",
                    "Features": "",
                    "Rating": rating,
                    "Review Count": review_count,
                    "Image URL": image,
                    "Product URL": (
                        f"{AMAZON_BASE_URL}/dp/{asin}/"
                    ),
                    "Affiliate Link": (
                        generate_affiliate_link(asin)
                    ),
                    "Details Status": "Pending",
                    "Scraped At": datetime.now().strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                }

                if len(products) >= target_count:
                    break

            logger.info(
                "Collected %s of %s products",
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

        except Exception as error:

            logger.error(
                "Search error: %s",
                error
            )

            break

    return list(products.values())


# =====================================================
# PRODUCT DETAILS
# =====================================================

def scrape_product_details(page, product):

    asin = product["ASIN"]

    product_url = (
        f"{AMAZON_BASE_URL}/dp/{asin}/"
    )

    logger.info(
        "Extracting product details: %s",
        asin
    )

    try:

        page.goto(
            product_url,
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

        product["Details Status"] = "Success"

        logger.info(
            "Product details extracted: %s",
            asin
        )

    except RuntimeError:
        raise

    except Exception as error:

        logger.warning(
            "Partial product details for %s: %s",
            asin,
            error
        )

        product["Details Status"] = "Partial"

    time.sleep(DETAIL_DELAY)

    return product


# =====================================================
# EXPORT EXCEL AND CSV
# =====================================================

def export_results(all_products):

    if not all_products:

        logger.warning(
            "No products to export."
        )

        return

    create_output_directory()

    dataframe = pd.DataFrame(
        all_products
    )

    dataframe.drop_duplicates(
        subset=["ASIN"],
        keep="first",
        inplace=True
    )

    dataframe.to_csv(
        CSV_FILE,
        index=False,
        encoding="utf-8-sig"
    )

    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl"
    ) as writer:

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
                category
            )[:31]

            category_df.to_excel(
                writer,
                sheet_name=sheet_name,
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

    logger.info(
        "Excel generated: %s",
        EXCEL_FILE
    )

    logger.info(
        "CSV generated: %s",
        CSV_FILE
    )

    logger.info(
        "Total exported products: %s",
        len(dataframe)
    )


# =====================================================
# MAIN APPLICATION
# =====================================================

def main():

    create_output_directory()

    print("\n======================================")
    print(" AMAZON INDIA PRODUCT RESEARCH TOOL")
    print("======================================")

    print("\nAffiliate ID:", AFFILIATE_TAG)

    # -------------------------------------------------
    # CATEGORY INPUT
    # -------------------------------------------------

    categories_from_env = os.environ.get(
        "SCRAPER_CATEGORIES",
        ""
    ).strip()

    if categories_from_env:

        raw_categories = categories_from_env

        logger.info(
            "Categories received from environment."
        )

    elif IS_CI:

        raise RuntimeError(
            "SCRAPER_CATEGORIES is missing. "
            "Start the workflow using Run workflow."
        )

    else:

        print(
            "\nEnter multiple categories separated by semicolon."
        )

        print(
            "Example: Wireless Earbuds;Smart Watches;Headphones"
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

        raise ValueError(
            "Please provide at least one category."
        )

    # -------------------------------------------------
    # PRODUCT COUNT INPUT
    # -------------------------------------------------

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
                f"\nProducts per category "
                f"(default {TARGET_PRODUCTS}): "
            ) or TARGET_PRODUCTS
        )

    if target <= 0:

        raise ValueError(
            "Product count must be greater than zero."
        )

    logger.info(
        "Categories: %s",
        categories
    )

    logger.info(
        "Products per category: %s",
        target
    )

    all_products = []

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

            # -------------------------------------------------
            # LOCAL BROWSER INITIALIZATION
            # -------------------------------------------------

            if not IS_CI:

                page.goto(
                    AMAZON_BASE_URL,
                    wait_until="domcontentloaded",
                    timeout=60000
                )

                print(
                    "\nAmazon browser opened."
                )

                print(
                    "Complete any normal consent prompt manually."
                )

                input(
                    "\nPress ENTER to start..."
                )

            # -------------------------------------------------
            # PROCESS CATEGORIES
            # -------------------------------------------------

            for category in categories:

                print(
                    f"\nProcessing category: {category}"
                )

                products = search_products(
                    page,
                    category,
                    target
                )

                print(
                    f"\nFound {len(products)} products."
                )

                for index, product in enumerate(
                    products,
                    start=1
                ):

                    print(
                        f"\nProduct {index}/{len(products)}:"
                    )

                    print(
                        product.get("Product Name", "")
                    )

                    detailed_product = (
                        scrape_product_details(
                            page,
                            product
                        )
                    )

                    all_products.append(
                        detailed_product
                    )

                export_results(
                    all_products
                )

                # Sync detailed products, not search-only products.
                try:

                    sync_result = sync_products_to_google_sheet(
                        products
                    )

                    logger.info(
                        "Google Sheets sync completed: %s records.",
                        sync_result
                    )

                except Exception:

                    logger.exception(
                        "Google Sheets sync failed. "
                        "Local exports are still available."
                    )

    except KeyboardInterrupt:

        logger.warning(
            "Scraping stopped by user."
        )

        print(
            "\nApplication stopped by user."
        )

    except RuntimeError as error:

        logger.error(
            "Amazon access restriction or runtime error: %s",
            error
        )

        print(
            "\nAmazon access restriction:",
            error
        )

        print(
            "Scraper stopped without attempting to bypass "
            "the restriction."
        )

    except Exception:

        logger.exception(
            "Application error."
        )

        raise

    finally:

        if all_products:

            export_results(
                all_products
            )

            try:

                sync_result = sync_products_to_google_sheet(
                    all_products
                )

                logger.info(
                    "Final Google Sheets sync: %s records.",
                    sync_result
                )

            except Exception:

                logger.exception(
                    "Final Google Sheets sync failed."
                )

        if browser is not None:

            try:

                browser.close()

            except Exception:

                logger.exception(
                    "Could not close browser cleanly."
                )

    print("\n======================================")
    print(" SCRAPING FINISHED")
    print("======================================")

    print(
        "\nTotal products:",
        len(all_products)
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
