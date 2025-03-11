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

def get_category_name(url):
    """Map URL to category name based on the slug found in the URL."""
    for category, identifier in category_url_mapping.items():
        if identifier in url:
            return category
    return "Unknown"

def setup_driver():
    """Configure Selenium WebDriver (headless)."""
    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=chrome_options
    )
    return driver

def save_to_json(data, filename):
    """Save the scraped product data to a JSON file."""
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
    product_tiles = soup.find_all("div", class_="col4 prodPannel")

    for tile in product_tiles:
        product_id_tag = tile.find("input", {"id": lambda x: x and "productId" in x})
        name_tag = tile.find("span", {"id": lambda x: x and "lblTVProdName" in x})
        price_tag = tile.find("span", {"id": lambda x: x and "lblPrice" in x})
        image_tag = (
            tile.find("img", {"id": lambda x: x and "imgProduct" in x}) or
            tile.find("img", {"class": lambda x: x and ("prodImg" in x or "p_Img_Title" in x)})
        )

        if product_id_tag and name_tag and price_tag and image_tag:
            # raw "value" from input
            raw_id = product_id_tag.get("value")
            product_name = name_tag.text.strip() if name_tag else "Unknown"
            product_price = price_tag.text.strip() if price_tag else "N/A"

            # Attempt data-original first, then data-fail
            product_image_url = [
                image_tag.get("data-original"),
                image_tag.get("data-fail")
            ]

            if product_image_url:
                # Build the product URL as you normally do
                product_url = (
                    "https://espweb.asicentral.com/Default.aspx?appCode=WESP"
                    "&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults"
                    "&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic"
                    f"&PCUrl=1&productID={raw_id}&autoLaunchVS=0&tab=TopSellerlist"
                )

                # Convert that to a universal ID (the numeric portion after productID=)
                universal_id = extract_universal_id(product_url)

                # If product doesn't exist for this site yet, add it
                if universal_id not in site_product_details:
                    site_product_details[universal_id] = {
                        "image_url": [x for x in product_image_url if x],
                        "name": product_name,
                        "price": product_price,
                        "stores": [category],
                        "URL": product_url
                    }
                else:
                    # If it does exist, update store info and possibly name/price
                    existing_product = site_product_details[universal_id]
                    if existing_product["name"] != product_name:
                        existing_product["name"] = product_name
                    if existing_product["price"] != product_price:
                        existing_product["price"] = product_price
                    # Merge categories
                    if category not in existing_product["stores"]:
                        existing_product["stores"].append(category)
                    # Merge images
                    for img in product_image_url:
                        if img and img not in existing_product["image_url"]:
                            existing_product["image_url"].append(img)
                    # Also ensure URL is present
                    if existing_product.get("URL") != product_url:
                        existing_product["URL"] = product_url

def read_urls():
    """
    Read URLs from an input file or, for this example, inline. 
    Each URL leads to a distinct category site.
    """
    data = '''
https://y-not-apparel-accessories-jewelry.logoshop.com/ProductResults/?SearchTerms=Patagonia+Women%27s+Better+Sweater+1%2f4-Zip&referrerPage=Home&refPgId=531639733&referrerModule=QKSCHB
https://y-not-premiumbrands.logoshop.com/ProductResults/?SearchTerms=Patagonia+Women%27s+Better+Sweater+1%2f4-Zip&referrerPage=ProductResults&refPgId=531642003&referrerModule=QKSCHB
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

    page_number = 1
    category = get_category_name(url)
    site_product_details = {}

    while True:
        logger.info(f"Scraping page {page_number} of category '{category}'")
        page_source = driver.page_source
        
        # Extract product details into 'site_product_details'
        extract_product_details(page_source, category, site_product_details)

        # Check if there's a next page
        try:
            next_button = driver.find_element(By.ID, "ctl03_ctl00_records_EspPager1_ibNextPage")
            if next_button.is_displayed():
                next_button.click()
                time.sleep(2)  # let next page load
                page_number += 1
            else:
                logger.info(f"No more pages at page {page_number}")
                break
        except Exception:
            logger.info(f"No more pages to scrape for {url}")
            break

    return site_product_details

def merge_into_global_dict(site_dict, global_dict):
    """
    Merge all items from 'site_dict' into the 'global_dict'.
    If the product ID already exists in 'global_dict', 
    update stores (categories), name, and price as needed.
    """
    for prod_id, details in site_dict.items():
        if prod_id not in global_dict:
            # new product, add it directly
            global_dict[prod_id] = details
        else:
            # product ID already in global dict: update
            existing = global_dict[prod_id]
            # Merge categories
            for cat in details["stores"]:
                if cat not in existing["stores"]:
                    existing["stores"].append(cat)
            # If name changed, update
            if existing["name"] != details["name"]:
                existing["name"] = details["name"]
            # If price changed, update
            if existing["price"] != details["price"]:
                existing["price"] = details["price"]
            # Also unify image URLs
            if "image_url" in details:
                for img_url in details["image_url"]:
                    if img_url and img_url not in existing["image_url"]:
                        existing["image_url"].append(img_url)
            # Also ensure URL is present (last one might override the first)
            if "URL" in details and existing.get("URL") != details["URL"]:
                existing["URL"] = details["URL"]

def run_scraper():
    """
    Main scraping logic in a function so we can call it from a background thread.
    Updates SCRAPE_STATUS as it goes.
    """
    global SCRAPE_STATUS, all_product_details
    SCRAPE_STATUS["status"] = "running"
    SCRAPE_STATUS["progress"] = 0
    SCRAPE_STATUS["message"] = "Starting scrape..."

    driver = setup_driver()
    try:
        urls = read_urls()
        SCRAPE_STATUS["total"] = len(urls)
        logger.info(f"Found {len(urls)} URLs to process.")
        SCRAPE_STATUS["message"] = f"Found {len(urls)} URLs to process."

        total_products = 0
        start_time = time.time()

        # Scrape each URL in turn
        for index, url in enumerate(urls, start=1):
            logger.info(f"Scraping URL {index}/{len(urls)}: {url}")
            SCRAPE_STATUS["message"] = f"Scraping {index}/{len(urls)}: {get_category_name(url)}"

            site_product_details = scrape_single_site(url, driver)
            num_products_extracted = len(site_product_details)
            total_products += num_products_extracted

            logger.info(f"Extracted {num_products_extracted} products from URL {index}: {url}")

            merge_into_global_dict(site_product_details, all_product_details)

            SCRAPE_STATUS["progress"] = index
            SCRAPE_STATUS["message"] = f"Scraped {num_products_extracted} products (URL {index}/{len(urls)})"

        SCRAPE_STATUS["message"] = f"Scraped {total_products} products."
        SCRAPE_STATUS["status"] = "done"

        # Save all product details to JSON
        current_time = datetime.now().strftime("%H%M")
        OUTPUT_FILE = f"Test/all_products_{current_time}.json"
        os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
        save_to_json(all_product_details, OUTPUT_FILE)
        logger.info(f"Saved to {OUTPUT_FILE}")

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
