import json
import os
import requests  # Assuming fetch_product_data makes an API request

# Import fetch_product_data if available, else define a dummy function
try:
    from Base import fetch_product_data
except ImportError:
    def fetch_product_data(pid):
        return None  # If fetch_product_data is unavailable, return None


def load_deleted_ids(deleted_file):
    """Load deleted product IDs from the JSON file."""
    with open(deleted_file, 'r') as file:
        deleted_data = json.load(file)
        return {str(item['Id']) for item in deleted_data}  # Use a set comprehension


def check_products_in_files(directory, deleted_ids):
    """Check deleted products against available JSON files and API response."""
    valid_deleted_ids = set(deleted_ids)  # Copy of deleted IDs to be checked
    report = {}
    
    for filename in os.listdir(directory):
        if filename.endswith('.json') and "all_products" in filename:
            file_path = os.path.join(directory, filename)
            with open(file_path, 'r', encoding='utf-8') as file:
                product_json = json.load(file)
            product_ids_in_file = set(product_json.keys()) if isinstance(product_json, dict) else set()


            # Check which deleted IDs are still in files
            deleted_ids_in_file = valid_deleted_ids.intersection(product_ids_in_file)
            # Check if product is still valid via API call
            verified_deleted_ids = []
            for prod_id in deleted_ids_in_file:
                response = fetch_product_data(prod_id)
                if response is not None:
                    valid_deleted_ids.discard(prod_id)  # Remove from deleted list if valid
                else:
                    verified_deleted_ids.append(prod_id)
            
            # Store report if any deleted IDs remain in file
            if verified_deleted_ids:
                report[filename] = verified_deleted_ids
    
    return report  # Ensure the second return value is always a list


if __name__ == "__main__":
    directory_path = 'Test'
    deleted_ids_file = 'deleted_products_since_02-13-2025.json'
    
    if os.path.exists(deleted_ids_file):
        deleted_ids = load_deleted_ids(deleted_ids_file)
        report= check_products_in_files(directory_path, deleted_ids)
        print(report)
        
        # Ensure report is a dictionary before iterating
        if not isinstance(report, dict):
            report = {}
        
        # Print the report of truly deleted product IDs
        print("\nReport of Verified Deleted Product IDs:")
        for file, deleted_ids_list in report.items():
            print(f"{file}: {', '.join(str(id) for id in deleted_ids_list)} (Total: {len(deleted_ids_list)})")
        
        # Save the updated list of deleted products
    else:
        print(f"Deleted IDs file not found: {deleted_ids_file}")
