import requests
import os
from dotenv import load_dotenv
from datetime import datetime
import json  # For saving data to a file

# Load environment variables (CLIENT_ID, CLIENT_SECRET)
load_dotenv()

# ASI API base URL
API_BASE_URL = "https://api.asicentral.com/v1/products/"

# Get ASI API credentials from environment variables
CLIENT_ID = os.getenv("ASI_CLIENT_ID")
CLIENT_SECRET = os.getenv("ASI_CLIENT_SECRET")

# Construct the ASI authentication header
auth_header = f"AsiMemberAuth client_id={CLIENT_ID}&client_secret={CLIENT_SECRET}"
headers = {"Authorization": auth_header, "Content-Type": "application/json"}

def fetch_deleted_products(since_date):
    """
    Fetch deleted products from the ASI API since a specified date.
    The 'since_date' should be in MM/DD/YYYY format (e.g., "03/01/2025").
    Returns the parsed JSON data on success, or None if an error occurs.
    """
    # Validate that 'since_date' is in MM/DD/YYYY format
    try:
        datetime.strptime(since_date, "%m/%d/%Y")
    except ValueError:
        raise ValueError("Date format should be MM/DD/YYYY (e.g., '03/01/2025')")

    # Build the request URL
    url = f"{API_BASE_URL}deleted.json?since={since_date}"

    try:
        response = requests.get(url, headers=headers)
        response.raise_for_status()  # Raise HTTPError for 4xx or 5xx statuses
        return response.json()       # Return the JSON response
    except requests.exceptions.HTTPError as e:
        print(f"HTTP error occurred: {e}")
        return None
    except requests.exceptions.RequestException as e:
        print(f"Error fetching deleted products: {e}")
        return None

def save_deleted_products_to_file(deleted_products, since_date):
    """
    Save the deleted products list to a JSON file named:
      deleted_products_since_MM-DD-YYYY.json
    """
    # Replace '/' with '-' in the date so the file name is valid
    safe_date_str = since_date.replace('/', '-')
    filename = f"deleted_products_since_{safe_date_str}.json"
    with open(filename, 'w', encoding='utf-8') as file:
        json.dump(deleted_products, file, indent=4)
    print(f"Deleted products saved to {filename}")
    return filename


if __name__ == "__main__":
    # Example usage:
    since_date = "03/01/2025"  # Example date in MM/DD/YYYY format
    deleted_products = fetch_deleted_products(since_date)

    if deleted_products:
        # Optionally save the results to a local JSON file
        save_deleted_products_to_file(deleted_products, since_date)
    else:
        print("No deleted products found or an error occurred.")
