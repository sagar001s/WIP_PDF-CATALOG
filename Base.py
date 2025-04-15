import requests
import time
import datetime
import os
import json # Added for caching
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Define cache directory
CACHE_DIR = "api_cache"
os.makedirs(CACHE_DIR, exist_ok=True) # Ensure cache directory exists

# ASI API Credentials
API_BASE_URL = "https://api.asicentral.com/v1/products/"
CLIENT_ID = os.getenv("ASI_CLIENT_ID")
CLIENT_SECRET = os.getenv("ASI_CLIENT_SECRET")

# Correct ASI Authentication Header
auth_header = f"AsiMemberAuth client_id={CLIENT_ID}&client_secret={CLIENT_SECRET}"
headers = {"Authorization": auth_header, "Content-Type": "application/json"}

def fetch_product_data(product_id, max_retries=3, retry_delay=5, timeout=20):
    """
    Fetch product data from ASI API with caching, rate limit, timeout handling, and retries.
    """
    # --- Caching Logic ---
    cache_file_path = os.path.join(CACHE_DIR, f"{product_id}.json")
    
    # Check cache first
    if os.path.exists(cache_file_path):
        try:
            with open(cache_file_path, 'r', encoding='utf-8') as f:
                print(f"Cache hit for Product {product_id}. Loading from file.")
                return json.load(f)
        except (json.JSONDecodeError, IOError) as e:
            print(f"Error reading cache file {cache_file_path}: {e}. Fetching from API.")
            # Proceed to fetch from API if cache is corrupted

    # --- API Fetching Logic (if not cached or cache read failed) ---
    print(f"Cache miss for Product {product_id}. Fetching from API.")
    url = f"{API_BASE_URL}{product_id}.json"

    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(url, headers=headers, timeout=timeout)
            
            # Extract rate-limit headers
            rate_limit_remaining = int(response.headers.get("X-Rate-Limit-Remaining", 1))
            rate_limit_reset = int(response.headers.get("X-Rate-Limit-Reset", time.time()))

            # If rate limit is exceeded, wait until reset
            if rate_limit_remaining == 0:
                reset_time = datetime.datetime.utcfromtimestamp(rate_limit_reset)
                wait_time = max(1, rate_limit_reset - time.time())  # Ensure positive wait time
                print(f"Rate limit exceeded! Waiting until {reset_time} ({wait_time:.2f} sec)...")
                time.sleep(wait_time)
                continue  # Retry after waiting
            
            response.raise_for_status()  # Raise HTTPError for bad responses (4xx, 5xx)
            product_data = response.json()

            # --- Save successful response to cache ---
            try:
                with open(cache_file_path, 'w', encoding='utf-8') as f:
                    json.dump(product_data, f, indent=4) # Save with indentation
                print(f"Saved Product {product_id} data to cache.")
            except IOError as e:
                print(f"Error writing cache file {cache_file_path}: {e}")
            # --- End cache saving ---
                
            return product_data # Return the fetched data

        except requests.exceptions.Timeout:
            # Timeout Error - Retry with backoff
            if attempt < max_retries:
                backoff_time = retry_delay * (2 ** (attempt - 1))  # Exponential backoff
                print(f"Timeout on Product {product_id}. Attempt {attempt}/{max_retries}. Retrying in {backoff_time} sec...")
                time.sleep(backoff_time)
                continue  # Retry the request
            else:
                print(f"Timeout error after {max_retries} attempts for Product {product_id}. Skipping.")
                return None  # Skip after max retries

        except requests.exceptions.HTTPError as e:
            status_code = response.status_code

            # 404 - Product Not Found, Skip Retrying
            if status_code == 404:
                print(f"Product {product_id} not found. Skipping.")
                return None  

            # 500 - Internal Server Error, Retry
            elif status_code == 500:
                if attempt < max_retries:
                    backoff_time = retry_delay * (2 ** (attempt - 1))  # Exponential backoff
                    print(f"500 Error for Product {product_id}. Attempt {attempt}/{max_retries}. Retrying in {backoff_time} sec...")
                    time.sleep(backoff_time)
                    continue  # Retry the request
                else:
                    print(f"Failed to fetch Product {product_id} after {max_retries} attempts. Skipping.")
                    return None  # Return None after max retries

            # Other Errors - Raise Exception
            else:
                raise e  

    return None  # If all retries fail, return None
