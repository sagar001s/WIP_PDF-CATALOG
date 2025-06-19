# Utility functions for PowerPoint generation and data handling
from datetime import datetime
import requests
from io import BytesIO
from typing import Dict, List, Any
from pptx.slide import Slide
from pptx.enum.shapes import PP_PLACEHOLDER_TYPE

def fix_image_url(image_url):
    """Fix image URL by appending base URL if missing scheme."""
    if not image_url:
        return None # Return None if image_url is empty or None
    if not isinstance(image_url, str):
        # Handle cases where image_url might not be a string (e.g., if data is malformed)
        # print(f"Warning: Expected string for image_url, got {type(image_url)}. Value: {image_url}")
        return None 
        
    if not image_url.startswith("https://"):
        base_url = "https://media.asicdn.com/images/jpgb/"
        # Ensure we only filter digits if it's likely a partial URL needing the base
        # This check might need refinement based on actual partial URL patterns
        if not image_url.startswith("http") and any(char.isdigit() for char in image_url):
             number = ''.join(filter(str.isdigit, image_url))  # Extract numeric part
             if number: # Ensure number is not empty after filtering
                 image_url = f"{base_url}{number}.jpg"
             else:
                 # print(f"Warning: Could not extract number from partial URL: {image_url}")
                 return None # Or return a placeholder/default image URL
        # else:
            # If it doesn't start with https but isn't a pattern we expect, maybe log or return None
            # print(f"Warning: Unrecognized image URL format: {image_url}")
            # return None # Or return a placeholder/default image URL

    return image_url

def calculate_product_price(product_data):
    """Calculate product price from pricing data"""
    if not product_data:
        return "Price not available"
        
    try:
        # Prioritize 'Prices' directly under product_data, then check 'Variants'
        pricing_data = product_data.get("Prices", [])
        if not pricing_data and "Variants" in product_data and product_data["Variants"]:
            # Check the last variant if multiple exist, assuming it might be the primary one
            pricing_data = product_data["Variants"][-1].get("Prices", [])

        if not pricing_data:
             return "Price not available" # No pricing info found

        # Assume the last price tier is relevant (often lowest quantity price)
        last_price_tier = pricing_data[-1]
        is_qur = last_price_tier.get("IsQUR", False)

        if is_qur:
            return "QUR"
        else:
            cost = last_price_tier.get("Cost")
            if cost is None:
                # Maybe check other tiers if last one has no cost?
                # For now, stick to the original logic's behavior
                return "Price not available"
            
            # Ensure cost is treated as a number for formatting
            try:
                formatted_cost = f"{float(cost):.2f}"
            except (ValueError, TypeError):
                 # print(f"Warning: Could not format cost '{cost}' as float.")
                 return "Price calculation error"


        currency_code = last_price_tier.get("CurrencyCode", "USD")
        # Simple currency symbol mapping
        currency_symbols = {"USD": "$", "EUR": "€", "GBP": "£", "CAD": "C$"} # Add more as needed
        currency_symbol = currency_symbols.get(currency_code, "$") # Default to '$'

        # Consider if multiple price tiers exist to add "and up"
        price_suffix = " and up" if len(pricing_data) > 1 else ""
        
        return f"{currency_symbol}{formatted_cost}{price_suffix}"

    except (IndexError, KeyError, TypeError, AttributeError) as e:
        # Catch potential issues accessing nested data
        # print(f"Error calculating price: {type(e).__name__} - {str(e)}")
        return "Price calculation error"
    except Exception as e:
        # Catch any other unexpected errors
        # print(f"Unexpected error calculating price: {str(e)}")
        return "Price calculation error"


# --- Catalog/Category Functions (Moved from GraphPowerPointHandler) ---

def extract_main_category(product_data):
    """Extract and format categories in title case as 'MAIN CATEGORY, Parent-Subcategory' format"""
    if not product_data or 'Categories' not in product_data or not product_data['Categories']:
        return ""
    
    categories = product_data['Categories']
    main_category = ""
    subcategory = ""
    
    # Extract main category (first category without parent)
    for cat in categories:
        if 'Parent' not in cat:
            main_category = cat.get('Name', '').upper()  # Uppercase for main category
            break
    
    # Extract subcategory (category with parent)
    for cat in categories:
        if 'Parent' in cat:
            parent_name = cat['Parent'].get('Name', '')
            sub_name = cat.get('Name', '')
            subcategory = f"{parent_name}-{sub_name}"  # Parent-Sub format
            break
    
    # Format the final string
    if main_category and subcategory:
        return f"{main_category}, {subcategory}"
    elif main_category:
        return main_category
    elif subcategory:
        return subcategory
    return ""

def create_catalog_product_data(product_data):
    """Create catalog-ready product data dict from raw product_data"""
    if not product_data:
        return None
    
    # Use fix_image_url from this module
    image_urls = []
    if 'Images' in product_data and isinstance(product_data['Images'], list):
        # Filter out None results from fix_image_url
        image_urls = [url for img in product_data['Images'] if (url := fix_image_url(img)) is not None]
    elif 'ImageUrl' in product_data:
        main_image = product_data['ImageUrl']
        if isinstance(main_image, list):
             image_urls = [url for img in main_image if (url := fix_image_url(img)) is not None]
        else:
            fixed_url = fix_image_url(main_image)
            if fixed_url:
                 image_urls = [fixed_url]
    
    # Fallback image if none available or fixed
    if not image_urls:
        # Using a placeholder path; ensure this image exists where needed or use a full URL
        image_urls = ["/static/images/ImageNotInCatalog.png"] # Adjusted path assuming static serving
    
    # Get product URL
    product_id = product_data.get("Id", "")
    product_link = f"https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID={product_id}&autoLaunchVS=0&tab=TopSellerlist" if product_id else ""

    
    # Create catalog product structure
    catalog_product = {
        "id": str(product_id),
        "name": product_data.get("Name", "Unnamed Product"),
        "price": calculate_product_price(product_data), # Use calculate_product_price from this module
        "image_url": image_urls,
        "URL": product_link,
        "description": product_data.get("Description", ""),
        "category": extract_main_category(product_data), # Use extract_main_category from this module
        "created_at": datetime.now().isoformat()
    }
    
    return catalog_product

def map_placeholders(slide: Slide, layout_ph_info: List[Dict], slide_ph_info: List[Dict]) -> Dict[str, Any]:
    """Original function to map layout placeholders to slide placeholders"""
    mapping = {'mapping': {}, 'errors': [], 'warnings': []}
    
    # Create lookup by index for slide placeholders
    slide_by_index = {ph['index']: ph for ph in slide_ph_info}
    
    for layout_ph in layout_ph_info:
        if not layout_ph.get('name'):
            continue
            
        # Find matching slide placeholder by index
        if layout_ph['index'] in slide_by_index:
            slide_ph = slide_by_index[layout_ph['index']]
            
            # Verify types match
            if layout_ph['type'] == slide_ph['type']:
                try:
                    shape = slide.shapes[slide_ph['index']]
                    mapping['mapping'][layout_ph['name']] = {
                        'slide_shape': shape,
                        'slide_index': slide_ph['index'],
                        'slide_type': slide_ph['type'],
                        'layout_type': layout_ph['type']
                    }
                except Exception as e:
                    mapping['errors'].append(f"Error mapping {layout_ph['name']}: {str(e)}")
            else:
                mapping['warnings'].append(
                    f"Type mismatch for {layout_ph['name']}: "
                    f"layout={layout_ph['type']} vs slide={slide_ph['type']}"
                )
    
    return mapping

def validate_template_mappings(grouped_placeholders: Dict, user_mappings: Dict) -> List[str]:
    """Validate template mappings against layout placeholders
    
    Args:
        grouped_placeholders: Output from generate_placeholder_mapping
        user_mappings: Dictionary of {base_name: data_source}
        
    Returns:
        List of error messages or empty list if valid
    """
    errors = []
    
    # Check required groups exist
    required_groups = {'name', 'Picture', 'attributes', 'Table', 'link'}
    missing = required_groups - set(grouped_placeholders.keys())
    if missing:
        errors.append(f"Missing required placeholder groups: {', '.join(missing)}")
    
    # Get expected product count from first product group (skip Title)
    product_count = None
    for base_name, group in grouped_placeholders.items():
        if base_name == 'Title':
            continue
        if product_count is None:
            product_count = group['count']
        elif group['count'] != product_count:
            errors.append(f"Inconsistent counts: {group['count']} {base_name} placeholders (expected {product_count})")
    
    # Validate each mapped group
    for base_name, data_source in user_mappings.items():
        if base_name not in grouped_placeholders:
            errors.append(f"Unknown placeholder group: {base_name}")
            continue
            
        group = grouped_placeholders[base_name]
        
        # Validate each placeholder in group
        for ph in group['placeholders']:
            expected_type = group['expected_type'].upper()
            actual_type = ph['type_name'].upper()
            
            if expected_type != actual_type:
                errors.append(f"Type mismatch for {ph['name']}: expected {expected_type} but found {actual_type}")
    
    return errors


#Image quality function
def get_best_quality_url(base_url: str) -> str:
    """
    Tries to construct and test variants of the image URL to prioritize higher quality.
    Uses GET with stream=True to validate presence of image without downloading it all.
    """
    from urllib.parse import urlparse, parse_qs, urlencode, urlunparse

    parsed = urlparse(base_url)
    query = parse_qs(parsed.query)

    # Remove existing size param (if any)
    query.pop("size", None)
    base_query = urlencode(query, doseq=True)
    clean_url = urlunparse(parsed._replace(query=base_query))

    # Try in order of preference
    for quality in ["large", "medium"]:
        candidate_url = f"{clean_url}&size={quality}" if base_query else f"{clean_url}?size={quality}"
        try:
            resp = requests.get(candidate_url, stream=True, timeout=5)
            if resp.status_code == 200:
                resp.close()
                return candidate_url
        except requests.RequestException:
            continue  # Try next

    return base_url  # Fall back
