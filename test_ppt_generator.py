import os
import json
from pptx import Presentation
from pptx.util import Inches
from Base import fetch_product_data
from io import BytesIO
import requests
from Main_app import extract_product_ids
# Import create_catalog_product_data as well
from ppt_utils import fix_image_url, calculate_product_price, create_catalog_product_data 

from typing import Optional, List, Union, Tuple, Dict # Add Dict for catalog list type hint

# ... other imports ...

def create_product_presentation(product_ids: List[str], 
                                output_path: Optional[str] = None, 
                                slide_title: Optional[str] = None, 
                                create_catalog: bool = False, # Parameter already exists
                                file_content: Optional[bytes] = None) -> Tuple[Optional[bytes], List[Dict]]:
    """
    Appends product slides to an existing PowerPoint (from path or bytes) or creates a new one from template.
    Returns a tuple containing:
        - The generated presentation content as bytes (or None on error).
        - A list of catalog product data dictionaries (if create_catalog is True).
    Optionally saves the presentation to output_path.
    """
    
    # Clean and validate output path if provided
    if output_path:
        output_path = output_path.strip('"\'')  # Remove any quotes
        output_path = output_path.replace('\\', '/')  # Normalize path separators
    template_path = r"C:\Users\Nikhil\OneDrive - INDIA Y-NOT DESIGN AND MANUFACTURING PRIVATE\Documents\Powerpoint_automate\GOOGLE - Copy.pptx"
    
    # Try loading existing presentation, fallback to template
    try:
        if file_content:
            # If file_content is provided, use it to create a new presentation
            prs = Presentation(BytesIO(file_content))
        # Check if file exists before trying to load
        elif os.path.exists(output_path):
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
        return None, [] # Return None bytes and empty list on error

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
        print(f"Error: Slide layout '1product' not found in the loaded presentation.")
        print(f"Available layouts:\n{available_layouts}")
        # Attempt to use a default blank layout as a last resort? Or just fail? Let's fail for now.
        return None, [] # Return None bytes and empty list if layout not found
    
    # Initialize catalog list
    catalog_products = []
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
            
        # Optionally create catalog data for the product
        if create_catalog:
            catalog_product = create_catalog_product_data(product_data)
            if catalog_product:
                catalog_products.append(catalog_product)

    # Save presentation to an in-memory buffer
    pptx_bytes_io = BytesIO()
    try:
        prs.save(pptx_bytes_io)
        pptx_bytes = pptx_bytes_io.getvalue()
    except Exception as e:
        print(f"Error saving presentation to memory buffer: {str(e)}")
        return None, catalog_products # Return None bytes, but potentially populated catalog list

    # Optionally save to output_path if provided
    if output_path:
        # Clean and validate output path again before saving
        output_path = output_path.strip('"\'')
        output_path = output_path.replace('\\', '/')
        
        # Create directory if it doesn't exist
        dir_name = os.path.dirname(output_path)
        if dir_name: 
            os.makedirs(dir_name, exist_ok=True)
            
        try:
            with open(output_path, 'wb') as f:
                f.write(pptx_bytes)
            print(f"Presentation successfully saved to {output_path}")
        except PermissionError:
            print(f"Error: Permission denied when trying to save to {output_path}")
            print("Please choose a different location or check your permissions.")
            # Decide if we should still return bytes even if saving fails
            # return pptx_bytes, catalog_products # Option 1: Return bytes anyway
            return None, catalog_products       # Option 2: Return None bytes if saving fails
        except Exception as e:
            print(f"Error saving presentation to file '{output_path}': {str(e)}")
            # Decide if we should still return bytes even if saving fails
            # return pptx_bytes, catalog_products # Option 1: Return bytes anyway
            return None, catalog_products       # Option 2: Return None bytes if saving fails

    # Return the presentation content as bytes and the catalog list
    return pptx_bytes, catalog_products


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

    output_path = input("Enter output file path (e.g., test_presentation.pptx, leave blank to skip saving): ") or None
    slide_title = input("Enter slide title (optional): ") or None
    create_catalog_input = input("Create catalog data? (yes/no): ").lower()
    create_catalog_flag = create_catalog_input == 'yes'

    # Example usage demonstrating returning bytes and catalog list, and optional saving
    presentation_bytes, catalog_data = create_product_presentation(
        product_ids=product_ids,
        output_path=output_path, 
        slide_title=slide_title,
        create_catalog=create_catalog_flag
    )

    if presentation_bytes:
        print(f"\nSuccessfully generated presentation content ({len(presentation_bytes)} bytes).")
        if output_path:
             print(f"Presentation saved to: {output_path}")
        else:
             print("Presentation not saved to a file (output_path was not provided).")

        if create_catalog_flag:
            print(f"Generated catalog data for {len(catalog_data)} products:")
            # Optionally print catalog data (can be long)
            # import pprint
            # pprint.pprint(catalog_data) 
        else:
             print("Catalog data creation was skipped.")

        # You can now use presentation_bytes, e.g., send it in an HTTP response
        # If output_path was provided, it should also be saved to the file.
        
        # Example: Save bytes to another file if needed (demonstration)
        # with open("returned_presentation.pptx", "wb") as f:
        #     f.write(presentation_bytes)
        # print("Saved returned bytes to returned_presentation.pptx")
    else:
        print("Failed to generate presentation.")
