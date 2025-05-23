from dataclasses import dataclass, field
from typing import List, Dict, Optional, Union
import re
from datetime import datetime, timezone # Import timezone
from ppt_utils import fix_image_url
from supabase_handler import SupabaseHandler
from Base import fetch_product_data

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


def main():
    # Example usage
    product_id = "553196413"
    product = ProductModel.from_api_data(fetch_product_data(product_id))
    if product:
        print(product.attributes)
    else:
        print("Product not found")

if __name__ == "__main__":
    main()