import os
import json
from pptx import Presentation
from pptx.util import Inches
from Base import fetch_product_data
from io import BytesIO
import requests
from Main_app import extract_product_ids

def fix_image_url(image_url):
    """Fix image URL by appending base URL if missing scheme."""
    if not image_url.startswith("https://"):
        base_url = "https://media.asicdn.com/images/jpgb/"
        number = ''.join(filter(str.isdigit, image_url))  # Extract numeric part
        image_url = f"{base_url}{number}.jpg"
    return image_url

def calculate_product_price(product_data):
    """Calculate product price from pricing data"""
    try:
        pricing_data = product_data.get("Prices", []) or product_data.get("Variants", [{}])[-1].get("Prices", [])
        last_price_tier = pricing_data[-1]
        is_qur = last_price_tier.get("IsQUR", False)
        if is_qur:
            return "QUR"
        else:
            cost = last_price_tier.get("Cost")
            if cost is None:
                return "Price not available"
            formatted_cost = f"{float(cost):.2f}"
        currency_code = last_price_tier.get("CurrencyCode", "USD")
        currency_symbol = "$"
        if currency_code == "EUR":
            currency_symbol = "€"
        elif currency_code == "GBP":
            currency_symbol = "£"
        return f"{currency_symbol}{formatted_cost} and up"
    except Exception:
        return "Price not available"

def create_product_presentation(product_ids, output_path, slide_title=None):
    """Appends product slides to an existing PowerPoint or creates a new one from template."""
    
    # Clean and validate output path early
    output_path = output_path.strip('"\'')  # Remove any quotes
    output_path = output_path.replace('\\', '/')  # Normalize path separators
    template_path = r"C:\Users\Nikhil\OneDrive - INDIA Y-NOT DESIGN AND MANUFACTURING PRIVATE\Documents\Powerpoint_automate\GOOGLE - Copy.pptx"
    
    # Try loading existing presentation, fallback to template
    try:
        # Check if file exists before trying to load
        if os.path.exists(output_path):
            prs = Presentation(output_path)
            # print(f"Loaded existing presentation: {output_path}") # Removed debug print
        else:
            # print(f"Output file '{output_path}' not found. Creating new presentation from template.") # Removed debug print
            prs = Presentation(template_path)
            # If creating new, ensure output directory exists
            # Check if dirname is not empty before creating
            dir_name = os.path.dirname(output_path)
            if dir_name: 
                os.makedirs(dir_name, exist_ok=True)
            
    except Exception as e:
        # Handle potential errors loading either existing file or template
        print(f"Error loading presentation: {e}")
        print("Please ensure the template file exists and paths are correct.")
        return

    # Find the desired layout in the loaded presentation (either existing or template)
    slide_layout = None
    # print("\nSearching for '1product' layout in the loaded presentation...") # Removed debug print
    for layout in prs.slide_layouts:
        if layout.name == "1product":
            slide_layout = layout
            # print(f"Found layout '{layout.name}'.") # Removed debug print
            break
            
    if not slide_layout:
        available_layouts = "\n".join(l.name for l in prs.slide_layouts if l.name)
        print(f"Error: Slide layout '1product' not found in the loaded presentation.") # Keep error print
        print(f"Available layouts:\n{available_layouts}") # Keep error print
        # Attempt to use a default blank layout as a last resort? Or just fail? Let's fail for now.
        return
    
    # Add slides for each product
    for product_id in product_ids:
        # print(f"\nProcessing product ID: {product_id}") # Removed debug print
        product_data = fetch_product_data(product_id)
        if not product_data:
            print(f"Warning: No data found for product ID: {product_id}") # Keep warning print
            continue
            
        # print(f"Product data: {product_data.get('Name')}") # Removed debug print
        slide = prs.slides.add_slide(slide_layout)
        
        # Debug: Print all shapes in slide
        # print(f"Slide shapes: {[shape.name for shape in slide.shapes if shape.name]}") # Removed debug print
        
        # Get layout placeholder info (needed for mapping)
        layout_ph_info = []
        for idx, ph in enumerate(slide_layout.placeholders):
            ph_info = {
                'index': idx,
                'ph_idx': ph.placeholder_format.idx,
                'type': ph.placeholder_format.type,
                'name': ph.name,
                'shape_type': type(ph).__name__
            }
            layout_ph_info.append(ph_info)
        
        # Get slide placeholder info (needed for mapping)
        slide_ph_info = []
        for idx, ph in enumerate(slide.placeholders):
            ph_info = {
                'index': idx,
                'ph_idx': ph.placeholder_format.idx,
                'type': ph.placeholder_format.type,
                'name': ph.name,
                'shape_type': type(ph).__name__
            }
            slide_ph_info.append(ph_info)
        
        # Build mapping between layout and slide placeholders
        layout_ph_map = {}
        slide_ph_map = {}
        
        # Map layout placeholders by name and index
        for ph in layout_ph_info:
            if ph['name']:  # Only consider named placeholders
                layout_ph_map[ph['name']] = ph['index']
        
        # Map slide placeholders by index
        for ph in slide_ph_info:
            slide_ph_map[ph['index']] = ph
            
        # Find corresponding slide placeholders for named layout placeholders
        slide_placeholders = {}
        for name, layout_idx in layout_ph_map.items():
            if layout_idx in slide_ph_map:
                slide_ph = slide_ph_map[layout_idx]
                # Verify placeholder types match
                layout_ph = layout_ph_info[layout_idx]
                if slide_ph['type'] == layout_ph['type']:
                    slide_placeholders[name] = slide.shapes[slide_ph['index']]
                else:
                    # Keep warning about type mismatch if it occurs
                    print(f"Warning: Type mismatch for placeholder '{name}': layout={layout_ph['type']} vs slide={slide_ph['type']}") 
        
        # Populate content based on layout mapping
        try:
            # Set product name
            if 'product_name' in slide_placeholders:
                text = product_data.get("Name", "Name not available")
                slide_placeholders['product_name'].text = text
                # print(f"Set product name: {text}") # Removed debug print
            
            # Set price and description
            price = calculate_product_price(product_data)
            desc = product_data.get("Description", "Description not available")
            if 'product_description' in slide_placeholders:
                slide_placeholders['product_description'].text = f"{price}\n{desc}"
            
            # Set slide title
            if slide_title:
                if 'product_title' in slide_placeholders:
                    slide_placeholders['product_title'].text = slide_title
            
            # Handle image insertion with more robust checks
            if 'product_image' in slide_placeholders:
                ph = slide_placeholders['product_image']
                
                if product_data.get("Images"):
                    image_url = fix_image_url(product_data["Images"][0])
                    
                    if image_url.startswith("http"):
                        try:
                            # Verify placeholder can accept pictures
                            if hasattr(ph, 'insert_picture'):
                                response = requests.get(image_url, timeout=10)
                                response.raise_for_status()
                                image_stream = BytesIO(response.content)
                                ph.insert_picture(image_stream)
                            else:
                                print(f"Warning: Placeholder '{ph.name}' does not support image insertion.") # Keep warning
                        except requests.RequestException as e:
                            print(f"Error: Failed to download image '{image_url}': {str(e)}") # Keep error
                        except Exception as e:
                            print(f"Error: Failed to insert image '{image_url}' into placeholder '{ph.name}': {str(e)}") # Keep error
                    else:
                        print(f"Warning: Invalid image URL format: {image_url}") # Keep warning
                else:
                    print(f"Warning: No product images available for product {product_id}") # Keep warning
            else:
                print("Warning: No 'product_image' placeholder found in slide layout.") # Keep warning
        except Exception as e:
            print(f"Error processing placeholders: {str(e)}")
            continue
    
    # Clean and validate output path
    output_path = output_path.strip('"\'')  # Remove any quotes
    output_path = output_path.replace('\\', '/')  # Normalize path separators
    
    # Create directory if it doesn't exist
    # Check if dirname is not empty before creating
    dir_name = os.path.dirname(output_path)
    if dir_name: 
        os.makedirs(dir_name, exist_ok=True)
    
    try:
        # Save the presentation
        prs.save(output_path)
        print(f"Presentation successfully saved to {output_path}") # Keep final success message
    except PermissionError:
        print(f"Error: Permission denied when trying to save to {output_path}") # Keep error
        print("Please choose a different location or check your permissions.") # Keep error
    except Exception as e:
        print(f"Error saving presentation: {str(e)}") # Keep error

if __name__ == "__main__":
    # Example usage
    # Get product URLs
    print("\n Enter product URLs (one per line, press Enter twice when done):")
    urls = []
    while True:
        line = input()
        if not line:
            break
        urls.append(line)
    
    urls_text = "\n".join(urls)
    product_ids = extract_product_ids(urls_text)
    print(f"Extracted {len(product_ids)} product IDs")

    output_path = input("Enter output file path (e.g., test_presentation.pptx): ")
    slide_title = input("Enter slide title (optional): ") or None
    
    create_product_presentation(
        product_ids=product_ids,
        output_path=output_path,
        slide_title=slide_title
    )
