import os
import json
from pptx import Presentation
from pptx.util import Inches, Pt # Added Pt import
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN # Added enum imports
# Placeholder type constants (assuming standard values, adjust if needed)
from pptx.enum.shapes import MSO_SHAPE_TYPE,PP_PLACEHOLDER_TYPE # Import if using symbolic names
PP_PLACEHOLDER_TYPE_TITLE = 1
PP_PLACEHOLDER_TYPE_BODY = 2
PP_PLACEHOLDER_TYPE_PICTURE = 18
PP_PLACEHOLDER_TYPE_TABLE = 12

from Base import fetch_product_data
from io import BytesIO
import requests
from Main_app import extract_product_ids
from product_model import ProductModel # Import ProductModel
# Import create_catalog_product_data and map_placeholders as well
from ppt_utils import fix_image_url, calculate_product_price, create_catalog_product_data, map_placeholders

from typing import Optional, List, Union, Tuple, Dict # Add Dict for catalog list type hint

from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

def insert_dynamic_table_in_placeholder(slide, placeholder_shape, data: List[Dict[str, str]]):
    """
    Insert a dynamic table in place of a table placeholder, preserving position and theme.
    Applies 7pt font size to all cells.
    """
    if not data:
        print(f" No pricing data provided to populate table.")
        return

    # Use placeholder dimensions
    left = placeholder_shape.left
    top = placeholder_shape.top
    width = placeholder_shape.width
    height = placeholder_shape.height

    rows = len(data) + 1  # +1 for headers
    cols = 3  # Quantity, Price, Cost

    # Optional: remove the placeholder shape before replacing
    sp = placeholder_shape
    slide.shapes._spTree.remove(sp._element)

    # Insert new table
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table

    # Header row
    headers = ["Quantity", "Price", "Cost"]
    for col_idx, header in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.text = header
        paragraph = cell.text_frame.paragraphs[0]
        paragraph.font.bold = True
        paragraph.font.size = Pt(7)  # Set font size
        paragraph.alignment = PP_ALIGN.CENTER
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Data rows
    for row_idx, price_data in enumerate(data, start=1):
        row_values = [
            price_data.get("Quantity", "N/A"),
            price_data.get("Price", "N/A"),
            price_data.get("Cost", "N/A")
        ]
        for col_idx, val in enumerate(row_values):
            cell = table.cell(row_idx, col_idx)
            cell.text = val
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.font.size = Pt(7)  # Set font size
            paragraph.alignment = PP_ALIGN.CENTER
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
from math import ceil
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
        # Calculate number of slides needed
    template_path = r"C:\Users\Nikhil\Downloads\PPT TEMPLATE - PROJECT REQUESTS1.pptx"  # Path to the template presentation
    # Find the desired layout in the loaded presentation (either existing or template)
    prs = Presentation(template_path)
    slide_layout = None
    # print("\nSearching for '4Product' layout in the loaded presentation...") # Corrected layout name
    for layout in prs.slide_layouts:
        if layout.name == "4Product": # Ensure this matches your template layout name
            slide_layout = layout
            # print(f"Found layout '{layout.name}'.") # Removed debug print
            break

    if not slide_layout:
        available_layouts = "\n".join(l.name for l in prs.slide_layouts if l.name)
        print(f"Error: Slide layout '4Product' not found in the loaded presentation.") # Corrected layout name
        print(f"Available layouts:\n{available_layouts}")
        # Attempt to use a default blank layout as a last resort? Or just fail? Let's fail for now.
        return None, [] # Return None bytes and empty list if layout not found

    # Initialize catalog list
    catalog_products = []
    PRODUCTS_PER_SLIDE = 4  # Number of products per slide

    for i in range(0, len(product_ids), PRODUCTS_PER_SLIDE):
        group = product_ids[i:i + PRODUCTS_PER_SLIDE]
        slide = prs.slides.add_slide(slide_layout)

        layout_ph_info = [{
            'index': idx,
            'ph_idx': ph.placeholder_format.idx,
            'type': ph.placeholder_format.type,
            'name': ph.name,
            'shape_type': type(ph).__name__
        } for idx, ph in enumerate(slide_layout.placeholders)]

        slide_ph_info = [{
            'index': idx,
            'ph_idx': ph.placeholder_format.idx,
            'type': ph.placeholder_format.type,
            'name': ph.name,
            'shape_type': type(ph).__name__
        } for idx, ph in enumerate(slide.placeholders)]

        placeholder_map = map_placeholders(slide, layout_ph_info, slide_ph_info)

        for j, product_id in enumerate(group):
            suffix = str(j + 1)
            product_data = fetch_product_data(product_id)
            if not product_data:
                continue

            try:
                product = ProductModel.from_api_data(product_data)
            except Exception as e:
                print(f"Failed to parse product model: {e}")
                continue

            mappings = {
                f'name{suffix}': product.name,
                f'Picture{suffix}': product.images[0] if product.images else None,
                f'attributes{suffix}': "\n".join([
                    f"Color: {', '.join(product.attributes.get('colors', []))}",
                    f"Size: {', '.join(product.attributes.get('sizes', []))}",
                    f"Material: {', '.join(product.attributes.get('materials', []))}"
                ]),
                f'Table{suffix}': product.get_pricing_table_data(),
                f'link{suffix}': f"https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID={product.id}&autoLaunchVS=0&tab=TopSellerlist"
            }

            for key, val in mappings.items():
                if key not in placeholder_map:
                    continue

                shape = placeholder_map[key]['slide_shape']
                ph_type = placeholder_map[key]['slide_type']

                if ph_type in (PP_PLACEHOLDER_TYPE.TITLE, PP_PLACEHOLDER_TYPE.BODY):
                    shape.text = str(val)
                elif ph_type == PP_PLACEHOLDER_TYPE.PICTURE and val:
                    try:
                        response = requests.get(val)
                        image_stream = BytesIO(response.content)
                        shape.insert_picture(image_stream)
                    except Exception as e:
                        print(f"Image load failed: {e}")
                elif ph_type == PP_PLACEHOLDER_TYPE_TABLE:
                    if val and isinstance(val, dict):
                        try:
                            insert_dynamic_table_in_placeholder(slide, shape, [
                                {"Quantity": val["Quantity"][i], "Price": val["Price"][i], "Cost": val["Cost"][i]}
                                for i in range(len(val["Quantity"]))
                            ])
                        except Exception as e:
                            print(f"Error inserting dynamic table in placeholder : {e}")
                    else:
                        print(f" No valid data for table placeholder '{key}'")

            if catalog_product := create_catalog_product_data(product_data):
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
