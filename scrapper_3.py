import re
import time
import logging
import json
import os
from datetime import datetime
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager

# Import your MSAL-based authenticator + PPT handler
from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

# Global dictionary to track scraping status
SCRAPE_STATUS = {
    "status": "idle",      # "idle", "running", or "done"
    "progress": 0,         # number of URLs (or pages/products) scraped so far
    "total": 0,            # total URLs (or total tasks) we expect to scrape
    "message": ""
}

# This will hold all unique products across all URLs
all_product_details = {}

# Category-to-URL mapping
category_url_mapping = {
    "Premium Collection": "y-not-premiumbrands",
    "Drinkware & Accessories": "y-not-drinkware",
    "Bags": "y-not-bags",
    "Gift Sets & Kits": "y-not-giftsets",
    "Apparels": "y-not-apparel-accessories-jewelry",
    "Stationary, Photo Related & Technology Accessories": "y-not-stationary-photo-tech",
    "Wellness, Safety, Sports & Games": "y-not-wellness-sports-games",
    "Outdoor, Travel Related & Auto Accessories": "y-not-outdoor-travel-auto",
    "Eco-Friendly": "y-not-eco-friendly",
    "Houseware, Kitchenware & Food Gifts": "y-not-houseware-kitchenware",
    "Branded Accessories, Collectibles, Recognition Awards & Trophies": "y-not-brandedaccessories-collectibles-awards",
    "Seasonal": "y-not-seasonal",
    "Create Your Own Kit": "y-not-createyourownkit"
}

##############################################################################
# 1. Create a global GraphAuthenticator + GraphPowerPointHandler
#    that loads the same token_cache.json used by App_main.py.
##############################################################################
# Ensure authentication loads from token_cache.json
# Ensure authentication loads from token_cache.json
auth = GraphAuthenticator()
if not auth.ensure_valid_token():
    logger.info("Authentication failed.Run App_Main.py to authenticate")
    exit(1)

ppt_handler = GraphPowerPointHandler(auth)

def get_category_name(url):
    """Map URL to category name based on the slug found in the URL."""
    for category, identifier in category_url_mapping.items():
        if identifier in url:
            return category
    return "Unknown"

def setup_driver():
    """Configure Selenium WebDriver (headless)."""
    chrome_options = Options()
    chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=chrome_options
    )
    return driver

from selenium.common.exceptions import NoSuchElementException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

def dismiss_cookie_banner(driver):
    try:
        # Execute JavaScript to remove the cookie banner
        driver.execute_script("""
            var element = document.getElementById('cookieconsent:desc');
            if (element) {
                element.parentNode.removeChild(element);
            }
        """)
        time.sleep(2)
        logger.info("Dismissed cookie consent banner using JavaScript.")
    except Exception as e:
        logger.warning(f"Could not dismiss cookie banner: {e}")


from supabase_handler import SupabaseHandler

def save_to_supabase(data):
    """Save product data to Supabase database."""
    sup = SupabaseHandler()
    for product_id, product_data in data.items():
        try:
            # Prepare product data for Supabase
            product = {
                "id": product_id,
                "name": product_data["name"],
                "price": product_data["price"],
                "images": product_data["image_url"],
                "categories": product_data["stores"],
                "url": product_data["URL"]
            }
            
            # Check if product exists
            existing = sup.get_product(product_id)
            if existing:
                # Update existing product
                sup.update_product(product_id, product)
            else:
                # Create new product
                sup.create_product(product)
                
        except Exception as e:
            logger.error(f"Error saving product {product_id} to Supabase: {str(e)}")

def save_to_json(data, filename):
    """Save the scraped product data to a JSON file (backup)."""
    with open(filename, 'w', encoding='utf-8') as json_file:
        json.dump(data, json_file, indent=4)

def extract_universal_id(product_url_or_id):
    """
    Extract digits after productID= in the link,
    or fallback to the original string if there's no match.
    """
    match = re.search(r'productID=(\d+)', str(product_url_or_id))
    if match:
        return match.group(1)  # just the numeric part
    return str(product_url_or_id)

def extract_product_details(page_source, category, site_product_details):
    """
    Extract product details for one page from its HTML,
    updating 'site_product_details' in-place with store/category info.
    """
    logger.info(f"Extracting product details for category: {category}")
    soup = BeautifulSoup(page_source, 'html.parser')

    # Find the div with class="prodTileWrap"
    prod_tile_wrap = soup.find("div", class_="prodTileWrap")
    if not prod_tile_wrap:
        logger.warning(f"No product tiles found for category: {category}")
        return

    # Extract all product tiles: divs with class "col4 prodPannel"
    product_tiles = [child for child in prod_tile_wrap.find_all(recursive=False) if child.name == "div"]
    if not product_tiles:
        logger.warning(f"No product tiles found in the product tile wrapper for category: {category}")
        return
    else:
        logger.info(f"Found {len(product_tiles)} product tiles in category: {category}")

    for tile in product_tiles:
        # Product ID
        product_id_tag = tile.find("input", {"id": lambda x: x and "productId" in x})
        product_id = product_id_tag.get("value") if product_id_tag else None

        # Product Name
        name_tag = tile.find("span", {"id": lambda x: x and "lblTVProdName" in x})
        product_name = name_tag.text.strip() if name_tag else "Unknown"

        # Product Description
        descr_tag = tile.find("div", class_="prodDescr")
        product_descr = descr_tag.text.strip() if descr_tag else ""

        # Product Number (SKU)
        prod_no_tag = tile.find("span", {"id": lambda x: x and "litProdNo" in x})
        product_number = prod_no_tag.text.strip() if prod_no_tag else ""

        # Product Price
        price_tag = tile.find("span", {"id": lambda x: x and "lblPrice" in x})
        product_price = price_tag.text.strip() if price_tag else "N/A"

        # Product Image URLs
        image_tag = tile.find("img", {"id": lambda x: x and "imgProduct" in x})
        image_urls = []
        if image_tag:
            # Prefer data-original, fallback to data-fail, then src
            for attr in ["data-original", "data-fail", "src"]:
                url = image_tag.get(attr)
                if url and url not in image_urls:
                    image_urls.append(url)

        # Product URL (constructed)
        product_url = (
            "https://espweb.asicentral.com/Default.aspx?appCode=WESP"
            "&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults"
            "&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic"
            f"&PCUrl=1&productID={product_id}&autoLaunchVS=0&tab=TopSellerlist"
        ) if product_id else ""

        universal_id = product_id if product_id else product_name

        # Store the extracted data
        if universal_id not in site_product_details:
            site_product_details[universal_id] = {
                "image_url": image_urls,
                "name": product_name,
                "description": product_descr,
                "number": product_number,
                "price": product_price,
                "stores": [category],
                "URL": product_url
            }
        else:
            existing_product = site_product_details[universal_id]
            if existing_product["name"] != product_name:
                existing_product["name"] = product_name
            if existing_product.get("description", "") != product_descr:
                existing_product["description"] = product_descr
            if existing_product.get("number", "") != product_number:
                existing_product["number"] = product_number
            if existing_product["price"] != product_price:
                existing_product["price"] = product_price
            if category not in existing_product["stores"]:
                existing_product["stores"].append(category)
            for img in image_urls:
                if img and img not in existing_product["image_url"]:
                    existing_product["image_url"].append(img)
            if existing_product.get("URL") != product_url:
                existing_product["URL"] = product_url

def read_urls():
    """
    Read URLs from an input file or, for this example, inline. 
    Each URL leads to a distinct category site.
    """
    data = '''
https://y-not-premiumbrands.logoshop.com/ProductResults/
https://y-not-drinkware.logoshop.com/ProductResults/
https://y-not-bags.logoshop.com/ProductResults/
https://y-not-giftsets.logoshop.com/ProductResults/
https://y-not-apparel-accessories-jewelry.logoshop.com/ProductResults/
https://y-not-stationary-photo-tech.logoshop.com/ProductResults/
https://y-not-wellness-sports-games.logoshop.com/ProductResults/
https://y-not-outdoor-travel-auto.logoshop.com/ProductResults/
https://y-not-eco-friendly.logoshop.com/ProductResults/
https://y-not-houseware-kitchenware.logoshop.com/ProductResults/
https://y-not-brandedaccessories-collectibles-awards.logoshop.com/ProductResults/
https://y-not-seasonal.logoshop.com/ProductResults/
https://y-not-createyourownkit.logoshop.com/ProductResults/
'''
    urls = [line.strip() for line in data.split('\n') if line.strip()]
    return urls

def scrape_single_site(url, driver):
    """
    Scrape product details from a single site, following 'next page' links.
    Returns a dict of product data found on that site.
    """
    logger.info(f"Starting to scrape: {url}")
    driver.get(url)
    time.sleep(2)
    # Set items per page to 80 using JavaScript
    try:
        items_per_page_dropdown_id = "ctl03_ctl00_records_CmbNumberPerPage"
        target = "ctl03$ctl00$records$CmbNumberPerPage"
        argument = ""
        driver.execute_script(f"""
            var selectElement = document.getElementById('{items_per_page_dropdown_id}');
            if (selectElement) {{
                selectElement.value = '80';
                var event = new Event('change', {{
                    bubbles: true,
                    cancelable: true
                }});
                selectElement.dispatchEvent(event);
                setTimeout(function() {{
                    __doPostBack('{target}', '{argument}');
                }}, 0);
            }} else {{
                console.warn("Could not find items per page dropdown.");
            }}
        """)
        time.sleep(5)  # Wait for the page to reload
    except Exception as e:
        logger.warning(f"Could not set items per page: {{e}}")

    # Usage after loading any pagedriver.get(url)
    page_number = 1
    category = get_category_name(url)
    site_product_details = {}

    while True:
        logger.info(f"Scraping page {page_number} of category '{category}'")
        page_source = driver.page_source
        extract_product_details(page_source, category, site_product_details)
        #Call this Before trying click "Next"
        dismiss_cookie_banner(driver)
        # Check if there's a next page
        try:
            # Use a more robust selector for the Next button
            next_button = driver.find_element(By.XPATH, "//a[text()='>' and not(contains(@class, 'aspNetDisabled'))]")
            if next_button.is_displayed() and next_button.is_enabled():
                next_button.click()
                time.sleep(2)  # let next page load
                page_number += 1
            else:
                logger.info(f"No more pages at page {page_number}")
                break
        except Exception as e:
            logger.info(f"No more pages to scrape for {url}: {e}")
            break

    return site_product_details

def merge_into_global_dict(site_dict, global_dict):
    """
    Merge all items from 'site_dict' into the 'global_dict'.
    """
    for prod_id, details in site_dict.items():
        if prod_id not in global_dict:
            global_dict[prod_id] = details
        else:
            existing = global_dict[prod_id]
            for cat in details["stores"]:
                if cat not in existing["stores"]:
                    existing["stores"].append(cat)
            if existing["name"] != details["name"]:
                existing["name"] = details["name"]
            if existing["price"] != details["price"]:
                existing["price"] = details["price"]
            if "image_url" in details:
                for img_url in details["image_url"]:
                    if img_url and img_url not in existing["image_url"]:
                        existing["image_url"].append(img_url)
            if existing["URL"] in details and existing.get("URL") != details["URL"]:
                existing["URL"] = details["URL"]

def run_scraper():
    """
    Main scraping logic in a function so we can call it from a background thread
    or directly. Reuses global 'auth' and 'ppt_handler' to use the same token cache.
    """
    global SCRAPE_STATUS, all_product_details
    SCRAPE_STATUS["status"] = "running"
    SCRAPE_STATUS["progress"] = 0
    SCRAPE_STATUS["message"] = "Starting scrape..."

    driver = setup_driver()
    try:
        # Attempt to ensure we have valid Graph auth. This will load from token_cache.json

        urls = read_urls()
        SCRAPE_STATUS["total"] = len(urls)
        logger.info(f"Found {len(urls)} URLs to process.")
        SCRAPE_STATUS["message"] = f"Found {len(urls)} URLs to process."

        total_products = 0
        start_time = time.time()

        # Scrape each URL in turn
        for index, url in enumerate(urls, start=1):
            category = get_category_name(url)
            logger.info(f"Scraping URL {index}/{len(urls)}: {url}")
            SCRAPE_STATUS["message"] = f"Scraping {category} ({index}/{len(urls)})"

            site_product_details = scrape_single_site(url, driver)
            num_products_extracted = len(site_product_details)
            total_products += num_products_extracted

            logger.info(f"Extracted {num_products_extracted} products from URL {index}: {url}")

            merge_into_global_dict(site_product_details, all_product_details)

            SCRAPE_STATUS["progress"] = index
            SCRAPE_STATUS["message"] = f"Scraped {num_products_extracted} products from {category} (URL {index}/{len(urls)})"

        SCRAPE_STATUS["message"] = f"Scraped {total_products} products. Saving to Supabase..."
        SCRAPE_STATUS["status"] = "done"

        # Save all product details to Supabase
        save_to_supabase(all_product_details)
        logger.info(f"Saved {len(all_product_details)} products to Supabase")

        # Create JSON backup
        os.makedirs("Test", exist_ok=True)
        OUTPUT_FILE = "Test/all_products.json"
        save_to_json(all_product_details, OUTPUT_FILE)
        logger.info(f"Created backup JSON file at {OUTPUT_FILE}")

        # Create a timestamped backup
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        backup_file = f"Test/all_products_{timestamp}.json"
        save_to_json(all_product_details, backup_file)
        logger.info(f"Saved backup file: {backup_file}")

        # If ONEDRIVE_BACKUP_FOLDER is set, upload to OneDrive
        onedrive_folder_link = os.getenv("ONEDRIVE_BACKUP_FOLDER")
        if onedrive_folder_link:
            success = ppt_handler.upload_file_to_onedrive(backup_file, onedrive_folder_link)
            if success:
                logger.info(f"Uploaded {backup_file} to OneDrive")
            else:
                logger.warning("Failed to upload backup file to OneDrive")

    except Exception as e:
        logger.error(f"Error in run_scraper: {str(e)}")
        SCRAPE_STATUS["message"] = f"Error: {str(e)}"
    finally:
        driver.quit()
        SCRAPE_STATUS["status"] = "done"

def main():
    run_scraper()

if __name__ == "__main__":
    main()
