import json
import requests
from io import BytesIO
from pptx import Presentation
from pptx.util import Pt, Inches
from Base import fetch_product_data  # Importing from Base.py
import re
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
import xml.etree.ElementTree as ET
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import xml.etree.ElementTree as ET

def create_custom_table_style(table_shape):
    """Apply custom XML styling to the PowerPoint table to prevent SharePoint formatting changes."""
    table_element = table_shape._element  #  Access the shape element instead of table directly
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}

    # Find and modify table properties
    tbl_pr = table_element.find(".//a:tblPr", nsmap)
    if tbl_pr is None:
        tbl_pr = ET.SubElement(table_element, "{http://schemas.openxmlformats.org/drawingml/2006/main}tblPr")

    # Apply a custom table style ID
    tbl_pr.set("styleId", "CustomTableStyle")



def fix_image_url(image_url):
    """Fix image URL by appending base URL if missing scheme."""
    if not image_url.startswith("https://"):
        base_url = "https://media.asicdn.com/images/jpgb/"
        number = ''.join(filter(str.isdigit, image_url))  # Extract numeric part from the URL
        image_url = f"{base_url}{number}.jpg"
    return image_url

def download_image(image_url):
    """Download image from a URL and return a file-like object."""
    fixed_url = fix_image_url(image_url)
    try:
        response = requests.get(fixed_url)
        response.raise_for_status()
        return BytesIO(response.content)
    except Exception as e:
        print(f"Failed to download image: {e}")
        return None

def truncate_attributes(attribute_list, max_length=10):
    """Truncate attributes to a maximum number with '...' at the end if exceeding."""
    if not attribute_list:
        return "N/A"
    return ", ".join([attr["Name"] for attr in attribute_list[:max_length]]) + ("..." if len(attribute_list) > max_length else "")

def create_product_card(slide, product_data, left, top, table_style=None):
    """Creates a single product card with Image, Attributes, Pricing, and Link."""
    
    # Adjust top position to use more of the slide space
    top = top - Inches(0.5)  # Move everything up by 0.5 inches
    
    # Product Name
    name_box = slide.shapes.add_textbox(left, top, Inches(3), Inches(0.5))
    name_frame = name_box.text_frame
    name_frame.word_wrap = True
    name_frame.text = product_data.get("Name", "N/A")
    name_frame.paragraphs[0].font.size = Pt(14)
    name_frame.paragraphs[0].font.bold = True
    
    # Product Image
    image_url = product_data.get("ImageUrl")
    if image_url:
        image_stream = download_image(image_url)
        if image_stream:
            slide.shapes.add_picture(image_stream, left, top + Inches(0.6), Inches(2.5), Inches(2.5))
    
    # Product Attributes Block
    attributes = product_data.get("Attributes", {})
    details_text = f"Size: {truncate_attributes(attributes.get('Sizes', {}).get('Values', []))}\n"
    details_text += f"Material: {truncate_attributes(attributes.get('Materials', {}).get('Values', []))}\n"
    details_text += f"Color: {truncate_attributes(attributes.get('Colors', {}).get('Values', []))}"
    
    details_box = slide.shapes.add_textbox(left, top + Inches(3.2), Inches(2.5), Inches(1.2))
    details_frame = details_box.text_frame
    details_frame.word_wrap = True
    details_frame.text = details_text.strip()
    
    for paragraph in details_frame.paragraphs:
        paragraph.font.size = Pt(10)
        paragraph.font.bold = False
    
    # Pricing Table
    pricing_data = product_data.get("Prices", []) or product_data.get("Variants", [{}])[0].get("Prices", [])
    if not pricing_data[0]["IsQUR"]:
        rows, cols = len(pricing_data) + 1, 3
        table_shape = slide.shapes.add_table(rows, cols, left, top + Inches(4.3), Inches(2.5), Inches(1.2))
        table = table_shape.table

        # Apply custom table styling
        create_custom_table_style(table_shape)

        # Header row
        headers = ["Quantity", "Price", "Cost"]
        for col_idx, header in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.text = header
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.font.size = Pt(8)
            paragraph.font.bold = True
            paragraph.alignment = PP_ALIGN.CENTER
            cell.text_frame.auto_size = False
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

        # Data rows
        for row_idx, price_data in enumerate(pricing_data, start=1):
            row_data = [
                str(price_data['Quantity']['From']),
                f"{price_data['Price']:.2f}",
                f"{price_data['Cost']:.2f}"
            ]
            for col_idx, value in enumerate(row_data):
                cell = table.cell(row_idx, col_idx)
                cell.text = value
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.font.size = Pt(8)
                paragraph.alignment = PP_ALIGN.CENTER
                cell.text_frame.auto_size = False
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    else: 
        rows, cols = len(pricing_data) + 1, 1
        table_shape = slide.shapes.add_table(rows, cols, left, top + Inches(4.3), Inches(2.5), Inches(1.2))
        table = table_shape.table

        # Apply custom table styling
        create_custom_table_style(table_shape)

        # Header row
        headers = ["Quantity"]
        for col_idx, header in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.text = header
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.font.size = Pt(8)
            paragraph.font.bold = True
            paragraph.alignment = PP_ALIGN.CENTER
            cell.text_frame.auto_size = False
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

        # Data rows
        for row_idx, price_data in enumerate(pricing_data, start=1):
            row_data = [
                str(price_data['Quantity']['From']),

            ]
            for col_idx, value in enumerate(row_data):
                cell = table.cell(row_idx, col_idx)
                cell.text = value
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.font.size = Pt(8)
                paragraph.alignment = PP_ALIGN.CENTER
                cell.text_frame.auto_size = False
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Product Link (moved up slightly)
    product_id = product_data.get("Id", "")
    product_link = f"https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID={product_id}&autoLaunchVS=0&tab=TopSellerlist"
    link_box = slide.shapes.add_textbox(left, top + Inches(5.8), Inches(2.5), Inches(0.4))  # Moved up from 6.2
    link_frame = link_box.text_frame
    link_frame.word_wrap = True
    link_run = link_frame.paragraphs[0].add_run()
    link_run.text = f"{product_link}"
    link_run.hyperlink.address = product_link
    link_frame.paragraphs[0].font.size = Pt(5)

def create_presentation(product_ids, output_path, sharepoint_url=None, existing_prs=None):
    """Creates a PowerPoint presentation and fills it with product data from the API.
    
    Args:
        product_ids: List of product IDs to include in the presentation
        output_path: Path where the presentation will be saved
        sharepoint_url: Optional SharePoint URL to include on the first slide
        existing_prs: Optional existing Presentation object to append slides to
    
    Returns:
        The path to the saved presentation
    """
    if existing_prs:
        prs = existing_prs
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.33)
        prs.slide_height = Inches(7.5)
    
    # Add first slide for SharePoint URL if provided and we're creating a new presentation
    if sharepoint_url and not existing_prs:
        title_slide = prs.slides.add_slide(prs.slide_layouts[6])
        url_box = title_slide.shapes.add_textbox(Inches(0.5), Inches(3), Inches(12), Inches(1))
        url_frame = url_box.text_frame
        url_frame.word_wrap = True
        url_run = url_frame.paragraphs[0].add_run()
        url_run.text = "SharePoint Link: "
        url_run.font.bold = True
        url_run.font.size = Pt(14)
        link_run = url_frame.paragraphs[0].add_run()
        link_run.text = sharepoint_url
        link_run.hyperlink.address = sharepoint_url
        link_run.font.size = Pt(14)
    
    max_products_per_slide = 4
    fetched_products = []
    
    for product_id in product_ids:
        product_data = fetch_product_data(product_id)
        if product_data:
            fetched_products.append(product_data)
            print(f"Fetched data for product ID: {product_id}")
        else:
            print(f"Failed to fetch data for product ID: {product_id}")
    
    positions = [(Inches(0.5) + Inches(i * 3.3), Inches(1)) for i in range(max_products_per_slide)]
    
    for idx, product_data in enumerate(fetched_products):
        if idx % max_products_per_slide == 0:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            print(f"Added new slide for products {idx+1}-{min(idx+max_products_per_slide, len(fetched_products))}")
        
        create_product_card(slide, product_data, *positions[idx % max_products_per_slide])
    
    prs.save(output_path)
    print(f"Presentation created and saved to {output_path}")
    return output_path

def extract_product_ids(urls):
    """Extracts product IDs from a list of URLs separated by new lines and returns them as a list."""
    product_ids = []
    pattern = re.compile(r'(?<=productID=)\d+')  # Adjust regex based on URL pattern
    
    url_list = urls.strip().split('\n')  # Split URLs by new lines
    
    for url in url_list:
        match = pattern.search(url)
        if match:
            product_ids.append(match.group())
    
    return product_ids

def add_product_slides(prs, fetched_products):
    """Add product slides to the presentation."""
    # Define positions for product cards (4 per slide)
    max_products_per_slide = 4
    positions = [(Inches(0.5) + Inches(i * 3.3), Inches(1)) for i in range(max_products_per_slide)]
    
    # Add product cards to new slides
    for idx, product_data in enumerate(fetched_products):
        if idx % max_products_per_slide == 0:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            print(f"Added new slide for products {idx+1}-{min(idx+max_products_per_slide, len(fetched_products))}")
        
        create_product_card(slide, product_data, *positions[idx % max_products_per_slide])

def main():
    # Example usage
    urls = """

https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID=551291015&autoLaunchVS=0&tab=list
https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID=7245609&autoLaunchVS=0&tab=list
https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID=554273419&autoLaunchVS=0&tab=list
https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID=555654818&autoLaunchVS=0&tab=list
"""
    
    product_ids = extract_product_ids(urls)
    print(f"Extracted product IDs: {product_ids}")
    
    # Output File Path
    output_pptx = input("Enter output file name (e.g., product_catalog.pptx): ")
    
    # Get user input for SharePoint URL
    print("Please paste the SharePoint URL (press Enter to skip):")
    sharepoint_url = input().strip()
    
    # Run Automation
    create_presentation(product_ids, output_pptx, sharepoint_url if sharepoint_url else None)

if __name__ == "__main__":
    main()
