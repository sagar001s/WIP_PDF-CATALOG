from dataclasses import dataclass, field
from typing import List, Dict, Optional, Union
import re
from datetime import datetime, timezone # Import timezone
from ppt_utils import fix_image_url
from supabase_handler import SupabaseHandler
from Base import fetch_product_data
import requests
from dotenv import load_dotenv
import os
import json
@dataclass
class ProductModel:
    id: str
    name: str
    description: str = ""
    price: str = "Price not available"
    cost: float = 0.0
    images: List[str] = field(default_factory=list)
    attributes: Dict[str, List[str]] = field(default_factory=dict)
    categories: List[str] = field(default_factory=list)
    last_updated: datetime = field(default_factory=lambda: datetime.now(timezone.utc)) # Use timezone-aware UTC now
    api_raw_data: Dict = field(default_factory=dict, repr=False)

    @classmethod
    def from_supabase(cls, product_id: str) -> Optional['ProductModel']:
        """Load product data from Supabase"""
        handler = SupabaseHandler()
        product_data = handler.get_product(product_id)
        if not product_data:
            return None
            
        return cls(
            id=str(product_data['id']),
            name=cls._sanitize_text(product_data.get('name', '')),
            description=cls._sanitize_text(product_data.get('description', '')),
            price=product_data.get('price', 'Price not available'),
            cost=float(product_data.get('cost', 0.0)),
            images=product_data.get('images', []),
            attributes=product_data.get('attributes', {}),
            categories=product_data.get('categories', []),
            last_updated=datetime.fromisoformat(product_data['last_updated']),
            api_raw_data=product_data
        )

    @classmethod
    def from_api_data(cls, api_data: Dict) -> 'ProductModel':
        if not api_data.get('Id'):
            raise ValueError("Invalid product data: missing ID")

        return cls(
            id=str(api_data['Id']),
            name=cls._sanitize_text(api_data.get('Name', '')),
            description=cls._sanitize_text(api_data.get('Description', '')),
            price=cls._calculate_price(api_data),
            cost=cls._extract_cost(api_data),
            images=cls._extract_images(api_data),
            attributes=cls._extract_attributes(api_data),
            categories=cls._extract_categories(api_data),
            api_raw_data=api_data
        )

    @staticmethod
    def _sanitize_text(text: str) -> str:
        return text.replace('\r\n', '\n').strip()

    @staticmethod
    def _extract_images(api_data: Dict) -> List[str]:
        image_urls = []
        if 'Images' in api_data and isinstance(api_data['Images'], list):
            image_urls = [url for img in api_data['Images'] if (url := fix_image_url(img)) is not None]
        elif 'ImageUrl' in api_data:
            main_image = api_data['ImageUrl']
            if isinstance(main_image, list):
                image_urls = [url for img in main_image if (url := fix_image_url(img)) is not None]
            else:
                fixed_url = fix_image_url(main_image)
                if fixed_url:
                    image_urls = [fixed_url]
        return image_urls

    @staticmethod
    def _extract_cost(api_data: Dict) -> float:
        prices = api_data.get("Prices") or (
            api_data.get("Variants", [{}])[-1].get("Prices", []) if api_data.get("Variants") else []
        )
        if prices and not prices[-1].get("IsQUR"):
            try:
                return float(prices[-1].get("Cost", 0.0))
            except Exception:
                return 0.0
        return 0.0

    @staticmethod
    def _calculate_price(api_data: Dict) -> str:
        prices = api_data.get("Prices") or (
            api_data.get("Variants", [{}])[-1].get("Prices", []) if api_data.get("Variants") else []
        )
        if not prices:
            return "Price not available"
        last = prices[-1]
        if last.get("IsQUR"):
            return "QUR"
        try:
            cost = float(last["Cost"])
            currency = last.get("CurrencyCode", "USD")
            symbol = {"USD": "$", "EUR": "€", "CAD": "C$"}.get(currency, "$")
            suffix = " and up" if len(prices) > 1 else ""
            return f"{symbol}{cost:.2f}{suffix}"
        except Exception:
            return "Price calculation error"

    @staticmethod
    def _extract_attributes(api_data: Dict) -> Dict[str, List[str]]:
        attrs = api_data.get("Attributes", {})
        return {
            "colors": [c.get("Name") for c in attrs.get("Colors", {}).get("Values", []) if c.get("Name")],
            "sizes": [s.get("Name") for s in attrs.get("Sizes", {}).get("Values", []) if s.get("Name")],
            "materials": [m.get("Name") for m in attrs.get("Materials", {}).get("Values", []) if m.get("Name")],
            "imprint methods": [
            im.get("Name")
            for im in api_data.get("Imprinting", {}).get("Methods", {}).get("Values", [])
            if im.get("Name") and not re.search(r"unimprinted", im.get("Name"), re.IGNORECASE)
            ],
        }

    @staticmethod
    def _extract_categories(api_data: Dict) -> List[str]:
        cats = api_data.get("Categories", [])
        return [c.get("Name", "") for c in cats if isinstance(c, dict) and c.get("Name")]

    def to_dict(self) -> Dict:
        return {
            "id": self.id,
            "name": self.name,
            "description": self.description,
            "price": self.price,
            "images": self.images,
            "attributes": self.attributes,
            "categories": self.categories,
            "last_updated": self.last_updated.isoformat()
        }

    def get_variants(self) -> List[Dict]:
        from itertools import product
        options = {
            'color': self.attributes.get('colors', []),
            'size': self.attributes.get('sizes', []),
            'material': self.attributes.get('materials', [])
        }
        return [dict(zip(options.keys(), combo)) for combo in product(*options.values())]

    def get_pricing_table_data(self) -> Dict[str, List[str]]:
        """
        Return structured table data as:
        {
            'Quantity': ['100', '250', ...],
            'Price': ['3.50', '3.25', ...],
            'Cost': ['2.00', '1.85', ...]
        }
        """
        pricing_data = self.api_raw_data.get("Prices") or (
            self.api_raw_data.get("Variants", [{}])[0].get("Prices", []) if self.api_raw_data.get("Variants") else []
        )
        if not pricing_data:
            return {"Quantity": [], "Price": [], "Cost": []}

        # Initialize columns
        table_columns = {
            "Quantity": [],
            "Price": [],
            "Cost": []
        }

        for entry in pricing_data:
            try:
                qty = str(entry.get("Quantity", {}).get("From", "N/A"))

                if entry.get("IsQUR"):
                    price = cost = "QUR"
                else:
                    price = f"{float(entry.get('Price', 0.0)):.2f}"
                    cost = f"{float(entry.get('Cost', 0.0)):.2f}"

                table_columns["Quantity"].append(qty)
                table_columns["Price"].append(price)
                table_columns["Cost"].append(cost)

            except Exception as e:
                print(f"Skipping malformed pricing entry: {e}")
                continue

        return table_columns

    def get_esp_link(self) -> str:
        """Constructs the ESPWeb link for the product."""
        if not self.id:
            return ""
        return f"https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID={self.id}&autoLaunchVS=0&tab=TopSellerlist"

    @property
    def URL(self) -> str:
        """Alias for get_esp_link() to match template mapping requirements."""
        return self.get_esp_link()

    @property
    def woo_link(self) -> str:
        """Returns the WooCommerce product URL for this product."""
        return f"https://y-notdesign.com/product/{self.id}/"

def productmodel_to_woocommerce(product: "ProductModel", category_ids: Optional[List[int]] = None) -> dict:
    """
    Convert a ProductModel instance to a WooCommerce-compatible product dict with all major WooCommerce features.

    Args:
        product (ProductModel): The product model instance.
        category_ids (Optional[List[int]]): List of WooCommerce category IDs to assign.

    Returns:
        dict: WooCommerce product data.
    """
    # Images: WooCommerce expects a list of dicts with 'src' (URL)
    images = [{"src": url} for url in product.images]

    # Attributes: WooCommerce expects a list of dicts with 'name', 'options', 'visible', 'variation'
    attributes = []
    for key, values in product.attributes.items():
        if values:
            attributes.append({
                "name": key.capitalize(),
                "options": values,
                "visible": True,
                "variation": key in ["colors", "sizes", "materials"]
            })

    # Categories: WooCommerce expects a list of dicts with 'id'
    categories = [{"id": cid} for cid in (category_ids or [])]

    # Stock and SKU (using id as SKU)
    # You can add stock_quantity, manage_stock, etc. if you have that info

    # Pricing: WooCommerce expects a string for regular_price
    regular_price = str(product.cost) if product.cost else "0.00"

    # Compose WooCommerce product dict with all main features
    woo_data = {
        "name": product.name,
        "type": "simple",  # or 'variable' if you want to support variations
        "sku": product.api_raw_data.get("Number",""),  # Use product ID as SKU
        "regular_price": regular_price,
        "description": product.description,
        "short_description": product.api_raw_data.get("ShortDescription", ''),
        "images": images,
        "categories": categories,
        "attributes": attributes,
        "status": "publish",
        "slug": product.id,  # Slug from name
        # Add more WooCommerce features as needed:
        # "manage_stock": True,
        # "stock_quantity": 100,
        # "weight": "0.5",
        # "dimensions": {"length": "10", "width": "5", "height": "3"},
        # "tags": [{"id": 1}],
        # "meta_data": [{"key": "esp_url", "value": product.URL}],
    }
    # Set slug if present in api_raw_data or as a sanitized name

    return woo_data


def productmodel_to_woocommerce_full(product: "ProductModel", category_ids: Optional[List[int]] = None, extra: Optional[dict] = None) -> dict:
    """
    Convert a ProductModel instance to a WooCommerce-compatible product dict, using all available data fields.

    Args:
        product (ProductModel): The product model instance.
        category_ids (Optional[List[int]]): List of WooCommerce category IDs to assign.
        extra (Optional[dict]): Extra data (e.g., from api_raw_data) for advanced mapping.

    Returns:
        dict: WooCommerce product data.
    """
    api_data = product.api_raw_data if hasattr(product, 'api_raw_data') else {}
    extra = extra or {}

    # Images
    images = [{"src": url} for url in product.images]

    # Attributes
    attributes = []
    for key, values in product.attributes.items():
        if values:
            attributes.append({
                "name": key.capitalize(),
                "options": values,
                "visible": True,
                "variation": key in ["colors", "sizes", "materials"]
            })

    # Categories
    categories = [{"id": cid} for cid in (category_ids or [])]

    # Stock and SKU
    sku = str(product.id)

    # Pricing
    regular_price = str(product.cost) if product.cost else "0.00"

    # Dimensions (if available)
    dimensions = None
    if api_data.get("Shipping", {}).get("Dimensions"):
        dims = api_data["Shipping"]["Dimensions"]
        dimensions = {
            "length": str(dims.get("Length", "")),
            "width": str(dims.get("Width", "")),
            "height": str(dims.get("Height", "")),
        }

    # Weight (if available)
    weight = None
    if api_data.get("Shipping", {}).get("Weight"):
        weight = str(api_data["Shipping"]["Weight"])

    # Tags (Themes, Origin, etc.)
    tags = []
    for tag in api_data.get("Themes", []):
        tags.append({"name": tag})
    for tag in api_data.get("Origin", []):
        tags.append({"name": tag})

    # Meta data (ESP link, supplier, etc.)
    meta_data = [
        {"key": "esp_url", "value": product.URL},
        {"key": "supplier_name", "value": api_data.get("Supplier", {}).get("Name", "")},
        {"key": "supplier_email", "value": api_data.get("Supplier", {}).get("Email", "")},
        {"key": "supplier_phone", "value": api_data.get("Supplier", {}).get("Phone", {}).get("Primary", "")},
        {"key": "asi_number", "value": api_data.get("Supplier", {}).get("AsiNumber", "")},
        {"key": "product_number", "value": api_data.get("Number", "")},
        {"key": "production_time", "value": str(api_data.get("ProductionTime", [{}])[0].get("Name", ""))},
        {"key": "packaging", "value": str(api_data.get("Packaging", [{}])[0].get("Values", [{}])[0].get("Name", ""))},
        {"key": "fob_point", "value": str(api_data.get("Shipping", {}).get("FOBPoints", {}).get("Values", [{}])[0].get("Name", ""))},
        {"key": "warnings", "value": str(api_data.get("Warnings", [{}])[0].get("Warning", ""))},
        {"key": "prop65", "value": api_data.get("Prop65AdditionalInfo", "")},
        {"key": "update_date", "value": api_data.get("UpdateDate", "")},
        {"key": "confirmed", "value": api_data.get("IsConfirmed", False)},
    ]

    # Compose WooCommerce product dict
    woo_data = {
        "slug": product.id,  # Use product ID as slug
        "name": product.name,
        "type": "simple",
        "sku": product.api_raw_data.get("Number",''),  # Use product ID as SKU
        "regular_price": regular_price,
        "description": product.description,
        "short_description": api_data.get("ShortDescription", product.description[:200]),
        "images": images,
        "categories": categories,
        "attributes": attributes,
        "status": "publish",
        "meta_data": meta_data,
    }
    if dimensions:
        woo_data["dimensions"] = dimensions
    if weight:
        woo_data["weight"] = weight
    if tags:
        woo_data["tags"] = tags
    # Optionally add stock, manage_stock, etc. if available
    return woo_data

def post_to_woocommerce_env(woo_data: dict) -> dict:
    """
    Post product data to WooCommerce using credentials from .env file.
    If a product with the same SKU exists, update it instead of creating a duplicate.

    Args:
        woo_data (dict): WooCommerce product data.

    Returns:
        dict: Response from WooCommerce API.
    """
    load_dotenv()
    wc_url = os.getenv("WC_URL")
    consumer_key = os.getenv("WC_CONSUMER_KEY")
    consumer_secret = os.getenv("WC_CONSUMER_SECRET")
    endpoint = f"{wc_url.rstrip('/')}/wp-json/wc/v3/products"
    # Check if product with same SKU exists
    sku = woo_data.get("sku")
    get_params = {"sku": sku}
    get_resp = requests.get(endpoint, auth=(consumer_key, consumer_secret), params=get_params, timeout=30)
    if get_resp.status_code == 200 and get_resp.json():
        # Product exists, update it
        product_id = get_resp.json()[0]["id"]
        update_endpoint = f"{endpoint}/{product_id}"
        put_resp = requests.put(
            update_endpoint,
            auth=(consumer_key, consumer_secret),
            json=woo_data,
            timeout=30
        )
        put_resp.raise_for_status()
        return put_resp.json()
    else:
        # Product does not exist, create new
        post_resp = requests.post(
            endpoint,
            auth=(consumer_key, consumer_secret),
            json=woo_data,
            timeout=30
        )
        post_resp.raise_for_status()
        return post_resp.json()

def test_post_to_woocommerce_env():
    """
    Example test: Load a product from JSON, convert to WooCommerce format, and post to WooCommerce using .env credentials.
    """
    import json
    # Path to a sample product JSON file (update as needed)
    json_path = "api_cache/555631489.json"
    with open(json_path, "r", encoding="utf-8") as f:
        api_data = json.load(f)
    product = ProductModel.from_api_data(api_data)
    woo_data = productmodel_to_woocommerce_full(product, category_ids=[1])
    print("Posting the following data to WooCommerce:")
    #print(json.dumps(woo_data, indent=2))
    # Uncomment the next line to actually post to WooCommerce
    response = post_to_woocommerce_env(woo_data)
    print("WooCommerce API response:", response)

def main():
    # Continue from the product ID after '552160831'
    SKIP_UPTO_ID = '552160831'
    skip_count = 0
    add_count = 0
    update_count = 0
    error_count = 0
    processed_files = 0
    for file in os.listdir("api_cache"):  # No sorting, preserve directory order
        if file.endswith(".json"):
            try:
                with open(os.path.join("api_cache", file), "r", encoding="utf-8") as f:
                    api_data = json.load(f)
                product = ProductModel.from_api_data(api_data)
                if product:
                    processed_files += 1
                    # Skip products with IDs <= SKIP_UPTO_ID
                    if str(product.id) <= SKIP_UPTO_ID:
                        skip_count += 1
                        continue
                    print(f"Product ID: {product.id}, Name: {product.name}")
                    woo_data = productmodel_to_woocommerce_full(product, category_ids=[1])
                    response = post_to_woocommerce_env(woo_data)
                    if response.get('id'):
                        if response.get('sku') == product.api_raw_data.get('Number', ''):
                            update_count += 1
                            print("Status: Updated")
                        else:
                            add_count += 1
                            print("Status: Added")
                    else:
                        error_count += 1
                        print("Status: Error")
                else:
                    print(f"Product not found for file: {file}")
                    error_count += 1
            except Exception as e:
                print(f"Exception processing file {file}: {e}")
                error_count += 1
    print(f"\nBatch import summary:")
    print(f"  Skipped: {skip_count}")
    print(f"  Added: {add_count}")
    print(f"  Updated: {update_count}")
    print(f"  Errors: {error_count}")
    print(f"  Total processed files: {processed_files}")

if __name__ == "__main__":
    main()
    # Uncomment the next line to run the test
    test_post_to_woocommerce_env()
