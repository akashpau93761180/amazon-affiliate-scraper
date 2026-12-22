
import os
import re
import time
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

TARGET_PRODUCTS = 100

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

# Worksheet/tab ID from the URL's gid parameter.
GOOGLE_WORKSHEET_ID = 432452355

GOOGLE_SHEET_HEADERS = [
    "ProductId",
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

    return (
        f"{AMAZON_BASE_URL}/dp/{asin}/?{params}"
    )


def safe_text(locator):

    try:

        if locator.count() > 0:

            return clean_text(
                locator.first.inner_text(
                    timeout=3000
                )
            )

    except Exception:
        pass

    return ""


def safe_attribute(locator, attribute):

    try:

        if locator.count() > 0:

            return locator.first.get_attribute(
                attribute
            )

    except Exception:
        pass

    return ""


def create_output_directory():

    os.makedirs(
        OUTPUT_DIRECTORY,
        exist_ok=True
    )



# =====================================================
# GOOGLE SHEETS INTEGRATION
# =====================================================

def connect_google_sheet():
    """Connect to the configured Google Sheets worksheet."""

    if not os.path.isfile(GOOGLE_CREDENTIALS_FILE):
        raise FileNotFoundError(
            "Google credentials file not found: "
            f"{GOOGLE_CREDENTIALS_FILE}"
        )

    client = gspread.service_account(
        filename=GOOGLE_CREDENTIALS_FILE
    )

    spreadsheet = client.open_by_key(GOOGLE_SPREADSHEET_ID)
    worksheet = spreadsheet.get_worksheet_by_id(
        GOOGLE_WORKSHEET_ID
    )

    if worksheet is None:
        raise RuntimeError(
            "Could not find the worksheet. Check the gid in "
            "the Google Sheets URL."
        )

    return worksheet


def extract_asin(value):
    """Extract a 10-character ASIN from a product or affiliate URL."""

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

    if re.fullmatch(r"[A-Z0-9]{10}", value, re.IGNORECASE):
        return value.upper()

    return ""


def sync_products_to_google_sheet(products):
    """
    Append products to Google Sheets.

    Existing rows are not overwritten. Duplicate ASINs are skipped.
    Existing worksheet columns are preserved; ProductUrl is added
    at the end if it does not already exist.
    """

    if not products:
        logger.info("No products supplied for Google Sheets sync.")
        return 0

    worksheet = connect_google_sheet()

    headers = worksheet.row_values(1)

    if not headers:
        headers = GOOGLE_SHEET_HEADERS.copy()
        worksheet.update(
            values=[headers],
            range_name="A1"
        )
    else:
        # Keep the user's existing column order and add ProductUrl
        # only when it is missing.
        if "ProductUrl" not in headers:
            headers.append("ProductUrl")
            worksheet.update(
                values=[headers],
                range_name="A1"
            )

    existing_records = worksheet.get_all_records()

    existing_asins = set()
    max_product_id = 0

    for record in existing_records:
        asin = (
            extract_asin(record.get("ProductUrl"))
            or extract_asin(record.get("AffiliateUrl"))
        )

        if asin:
            existing_asins.add(asin)

        try:
            max_product_id = max(
                max_product_id,
                int(record.get("ProductId") or 0)
            )
        except (TypeError, ValueError):
            pass

    rows_to_append = []

    for product in products:
        asin = str(product.get("ASIN", "")).strip().upper()

        if not re.fullmatch(r"[A-Z0-9]{10}", asin):
            logger.warning(
                "Skipping product without a valid ASIN: %s",
                product.get("Product Name", "")
            )
            continue

        if asin in existing_asins:
            logger.info(
                "Google Sheets duplicate skipped: %s",
                asin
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

        max_product_id += 1

        # Map the scraper's field names to the spreadsheet's headers.
        row_data = {
            "ProductId": max_product_id,
            "ProductName": product.get("Product Name", ""),
            # This scraper does not collect price; leave it blank.
            "Price": "",
            "Category": product.get("Category", ""),
            "Keyword": product.get("Category", ""),
            "AffiliateUrl": affiliate_url,
            "ImageUrl": product.get("Image URL", ""),
            "Description": (
                product.get("Description", "")
                or product.get("Features", "")
            ),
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

        rows_to_append.append([
            row_data.get(header, "")
            for header in headers
        ])

        # Prevent duplicates within this same upload batch.
        existing_asins.add(asin)

    if not rows_to_append:
        logger.info("Google Sheets is already up to date; no new rows.")
        return 0

    worksheet.append_rows(
        rows_to_append,
        value_input_option="USER_ENTERED"
    )

    logger.info(
        "Uploaded %s new products to Google Sheets.",
        len(rows_to_append)
    )

    return len(rows_to_append)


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
            "Opening page %s",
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
                "Cards found: %s",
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
        "Extracting details for ASIN: %s",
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

        # Product name

        title = safe_text(
            page.locator("#productTitle")
        )

        if title:
            product["Product Name"] = title

        # Brand

        brand = safe_text(
            page.locator("#bylineInfo")
        )

        if brand:
            product["Brand"] = brand

        # Features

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

        # Rating

        rating = safe_text(
            page.locator("#acrPopover")
        )

        if rating:
            product["Rating"] = rating

        # Reviews

        reviews = safe_text(
            page.locator("#acrCustomerReviewText")
        )

        if reviews:
            product["Review Count"] = reviews

        # Image

        image = safe_attribute(
            page.locator("#landingImage"),
            "src"
        )

        if image:
            product["Image URL"] = image

        product["Details Status"] = "Success"

        logger.info(
            "Details extracted: %s",
            asin
        )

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
# EXPORT EXCEL AND CSV
# =====================================================

def export_results(all_products):

    if not all_products:
        logger.warning("No products to export.")
        return

    create_output_directory()

    dataframe = pd.DataFrame(all_products)

    dataframe.drop_duplicates(
        subset=["ASIN"],
        keep="first",
        inplace=True
    )

    # CSV export

    dataframe.to_csv(
        CSV_FILE,
        index=False,
        encoding="utf-8-sig"
    )

    # Excel export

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

        # Formatting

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
        "Total products: %s",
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

    print(
        "\nAffiliate ID:",
        AFFILIATE_TAG
    )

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

        print("Please enter at least one category.")

        return

    try:

        target = int(
            input(
                "\nProducts per category (default 100): "
            ) or TARGET_PRODUCTS
        )

        if target <= 0:
            raise ValueError

    except ValueError:

        print("Invalid product count.")

        return

    all_products = []

    with sync_playwright() as playwright:

        browser = playwright.chromium.launch(
            headless=False
        )

        context = browser.new_context(
            locale="en-IN",
            viewport={
                "width": 1366,
                "height": 900
            }
        )

        page = context.new_page()

        try:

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
                        product["Product Name"]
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

                # Save local files and sync the collected products
                # after each category so progress is not lost.
                export_results(all_products)

                try:
                    uploaded_count = sync_products_to_google_sheet(
                        all_products
                    )
                    logger.info(
                        "Google Sheets sync finished: %s new rows.",
                        uploaded_count
                    )
                except Exception:
                    logger.exception(
                        "Google Sheets sync failed for this category. "
                        "Local Excel/CSV exports are still available."
                    )

        except KeyboardInterrupt:

            print(
                "\nApplication stopped by user."
            )

        except RuntimeError as error:

            print(
                "\nAmazon access restriction:",
                error
            )

            print(
                "Scraper stopped without attempting "
                "to bypass the restriction."
            )

        except Exception as error:

            logger.exception(
                "Application error"
            )

            print(
                "\nError:",
                error
            )

        finally:

            if all_products:
                export_results(all_products)

                try:
                    sync_products_to_google_sheet(all_products)
                except Exception:
                    logger.exception(
                        "Final Google Sheets sync failed. "
                        "Check credentials and spreadsheet sharing."
                    )

            browser.close()

    print("\n======================================")
    print(" SCRAPING COMPLETED")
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


if __name__ == "__main__":
    main()
