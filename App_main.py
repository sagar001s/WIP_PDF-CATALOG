import json
import os
# Added send_file, BytesIO, requests, Inches
from flask import Flask, render_template, redirect, request, url_for, session, flash, send_from_directory, jsonify, current_app, send_file
from pptx import Presentation # Moved import here and aliased
from pptx.util import Inches # Needed for image handling potentially
from functools import wraps
import threading
from flask_cors import CORS
from datetime import datetime
import threading # Needed for threading
from io import BytesIO # Needed for in-memory file handling
from typing import List # Import List for type annotations
import requests # Needed for downloading images
import re # Needed for regex in dynamic mapping inference

# Existing imports from your code
from Main_app import extract_product_ids
# Import necessary functions from utils and base
from ppt_utils import fix_image_url, calculate_product_price, create_catalog_product_data 
from Base import fetch_product_data
from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler
from scrapper_3 import SCRAPE_STATUS, run_scraper
from template_models import TemplateConfig, LayoutConfig, PlaceholderInfo, PlaceholderMapping 
from PIL import Image, ImageDraw

# NEW imports for the “deleted products” feature
from check_deleted_products import check_products_in_files
from fetch_deleted_products import fetch_deleted_products, save_deleted_products_to_file

# Import TemplateProcessor and models
from template_processor import TemplateProcessor
from product_model import ProductModel # Import ProductModel

app = Flask(__name__, static_url_path='/static', static_folder='static')
app.config['SEND_FILE_MAX_AGE_DEFAULT'] = 0  # Disable caching for dev
app.secret_key = os.urandom(24)  # For session management
CORS(app)
def create_catalog_from_presentation(catalog_name, product_ids):
    """Create a new catalog from presentation data"""
    try:
        # Load all products
        products_file = os.path.join(current_app.root_path, "Test", "all_products.json")
        if not os.path.exists(products_file):
            return False
        
        with open(products_file, 'r', encoding='utf-8') as f:
            all_products = json.load(f)
        
        # Get product details for each ID
        catalog_products = []
        for pid in product_ids:
            product = all_products.get(str(pid))
            if product:
                catalog_products.append({
                    'id': pid,
                    'name': product.get('name', ''),
                    'price': product.get('price', ''),
                    'image_url': product.get('image_url', []),
                    'URL': product.get('URL', '')
                })
        
        # Create catalog data
        catalog_data = {
            'name': catalog_name,
            'description': f'Created from presentation on {datetime.now().strftime("%Y-%m-%d")}',
            'products': catalog_products
        }
        
        # Load or create catalogs file
        catalogs_file = os.path.join(current_app.root_path, "Test", "catalogs.json")
        catalogs = {}
        if os.path.exists(catalogs_file):
            with open(catalogs_file, 'r', encoding='utf-8') as f:
                catalogs = json.load(f)
        
        # Generate new catalog ID
        new_id = f"catalog_{len(catalogs) + 1}"
        catalogs[new_id] = {
            'id': new_id,
            **catalog_data,
            'created_at': datetime.now().isoformat()
        }
        
        # Save back to file
        with open(catalogs_file, 'w', encoding='utf-8') as f:
            json.dump(catalogs, f, indent=4)
        
        return True
    
    except Exception as e:
        current_app.logger.error(f"Error creating catalog: {str(e)}")
        return False
# Initialize authentication and handler
auth = GraphAuthenticator(redirect_uri="http://localhost:5000/callback")
ppt_handler = GraphPowerPointHandler(auth)

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('authenticated'):
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

@app.route('/', methods=['GET', 'POST'])
@login_required
def index():
    product_urls = request.form.get("product_urls", "").strip()  # Get product URLs if sent via POST
    
    # Get available template configuration names
    template_dir = os.path.join(current_app.root_path, "templates_data")
    available_templates = []
    if os.path.exists(template_dir):
        # List .json files and remove the extension
        available_templates = sorted([
            f.replace('.json', '') 
            for f in os.listdir(template_dir) 
            if f.endswith('.json') and os.path.exists(os.path.join(template_dir, f.replace('.json', '.pptx')))
        ])
                               
    # Pass templates to the template context
    return render_template('index.html', 
                           product_urls=product_urls, 
                           available_templates=available_templates) # Pass the list


@app.route('/login')
def login():
    if not session.get('authenticated'):
        auth_url = auth.get_auth_url()
        return render_template('login.html', auth_url=auth_url)
    return redirect(url_for('index'))

@app.route('/callback')
def callback():
    code = request.args.get('code')
    if code:
        if auth.get_token_from_code(code):
            session['authenticated'] = True
            flash('Successfully authenticated!', 'success')
            auth.save_token_cache()
            return redirect(url_for('index'))
    flash('Authentication failed!', 'error')
    return redirect(url_for('login'))
@app.route('/generate', methods=['POST'])
def generate_presentation():
    try:
        shared_link = request.form.get('shared_link', '').strip()
        presentation_title = request.form.get('presentation_title', '').strip()
        product_urls = request.form.get('product_urls', '').strip()
        template_name = request.form.get('template_name', '')
        layout_name = request.form.get('layout_name', '') # <-- Get selected layout name
        add_to_catalog = request.form.get('add_to_catalog') == 'on'  # Checkbox value

        if not shared_link or not presentation_title or not product_urls or not template_name or not layout_name: # Added layout_name check
            flash('Please provide shared link, title, product URLs, select a template, and select a layout', 'error')
            # Re-render with existing values if possible
            template_dir = os.path.join(current_app.root_path, "templates_data")
            available_templates = []
            if os.path.exists(template_dir):
                available_templates = sorted([
                    f.replace('.json', '')
                    for f in os.listdir(template_dir)
                    if f.endswith('.json') and os.path.exists(os.path.join(template_dir, f.replace('.json', '.pptx')))
                ])
            # We don't easily know the layouts for the previously selected template here, so layout dropdown won't be repopulated on error
            return render_template('index.html', shared_link=shared_link,
                                presentation_title=presentation_title,
                                product_urls=product_urls,
                                available_templates=available_templates,
                                selected_template=template_name) # Pass back selected template

        # Get template path if specified
        template_path = None
        if template_name:
            template_dir = os.path.join(current_app.root_path, "templates_data")
            template_path = os.path.join(template_dir, f"{template_name}.json")

        if not shared_link or not presentation_title or not product_urls:
            flash('Please provide shared link, title, and product URLs', 'error')
            return render_template('index.html', shared_link=shared_link, 
                                presentation_title=presentation_title, 
                                product_urls=product_urls)

        if not ppt_handler.ensure_authenticated():
            flash('Authentication failed!', 'error')
            return render_template('index.html', shared_link=shared_link, 
                                presentation_title=presentation_title, 
                                product_urls=product_urls)

        # Extract product IDs
        product_ids = extract_product_ids(product_urls)
        if not product_ids:
            flash('No valid product IDs found in URLs', 'error')
            return render_template('index.html', shared_link=shared_link, 
                                presentation_title=presentation_title, 
                                product_urls=product_urls)

        # --- New Workflow: Process Directly on Target ---
        try:
            # 1. Load Template Configuration
            config_path = os.path.join(current_app.root_path, "templates_data", f"{template_name}.json")
            if not os.path.exists(config_path):
                 flash(f"Template configuration '{template_name}.json' not found.", 'error')
                 return render_template('index.html', shared_link=shared_link,
                                presentation_title=presentation_title,
                                product_urls=product_urls)
            try:
                # Load the raw config dictionary
                with open(config_path, 'r', encoding='utf-8') as f:
                    template_config_dict = json.load(f)
                # We pass the dictionary to the handler, which passes it to the processor
                # The processor itself can validate/parse using Pydantic if needed within its methods
            except Exception as e:
                 flash(f"Error loading template configuration '{template_name}.json': {e}", 'error')
                 return render_template('index.html', shared_link=shared_link,
                                presentation_title=presentation_title,
                                product_urls=product_urls)

            # 2. Fetch and Parse Product Data directly from API
            fetched_products: List[ProductModel] = []
            print(f"Fetching and parsing data for {len(product_ids)} product IDs...")
            for pid in product_ids:
                try:
                    # Fetch data using the function from Base.py
                    product_api_data = fetch_product_data(pid)

                    if not product_api_data:
                        print(f"Warning: No data returned from API for product ID {pid}. Skipping.")
                        current_app.logger.warning(f"No API data found for {pid}")
                        continue # Skip to next product ID

                    # Parse the fetched API data using the classmethod
                    # The from_api_data method already handles checking for 'Id'
                    product = ProductModel.from_api_data(product_api_data)
                    fetched_products.append(product)
                    print(f"Successfully fetched and parsed product {pid}")

                except ValueError as ve: # Catch validation errors from from_api_data
                    print(f"Warning: Failed to parse product model for {pid} due to validation error: {ve}")
                    current_app.logger.warning(f"Product parsing failed for {pid}: {ve}")
                except Exception as e: # Catch other API fetch or parsing errors
                    print(f"Warning: Error fetching or parsing data for product {pid}: {e}")
                    current_app.logger.warning(f"Error fetching/parsing product {pid}: {e}")

            print(f"Successfully fetched data for {len(fetched_products)} products.")

            if not fetched_products:
                 flash("No valid product data could be fetched or parsed for the provided IDs.", 'error')
                 return render_template('index.html', shared_link=shared_link,
                                presentation_title=presentation_title,
                                product_urls=product_urls)

            # 3. Call Graph Handler to Download, Process Directly, and Upload
            # Pass the raw config dict and list of ProductModel objects
            # NOTE: append_product_data_to_ppt now returns (bool, Optional[str], Optional[List[Dict]])
            success, error_msg, catalog_products = ppt_handler.append_product_data_to_ppt(
                sharing_url=shared_link,
                template_config=template_config_dict, # Pass the loaded config dict
                product_data=fetched_products,
                presentation_title=presentation_title,
                selected_layout_name=layout_name # <-- Pass selected layout name
            )
        except Exception as proc_e:
             current_app.logger.error(f"Error during direct processing or SharePoint interaction: {proc_e}", exc_info=True)
             flash(f'Error processing template or updating SharePoint: {proc_e}', 'error')
             return redirect(url_for('index'))

        # --- Handle Result ---
        # Restore catalog creation logic
        if success:
            if add_to_catalog and catalog_products:
                # Create new catalog with these products
                catalog_created = create_catalog_from_products(presentation_title, catalog_products)
                if catalog_created:
                    flash('Presentation updated and catalog created successfully!', 'success')
                else:
                    flash('Presentation updated, but catalog creation failed', 'warning')
            else:
                flash('Presentation updated successfully!', 'success')
            return redirect(url_for('index'))
        else:
            flash(error_msg or 'Failed to update presentation', 'error')
            return render_template('index.html', shared_link=shared_link,
                                presentation_title=presentation_title, 
                                product_urls=product_urls)

    except Exception as e:
        flash(f'Error generating presentation: {str(e)}', 'error')
        return render_template('index.html', shared_link=shared_link, 
                            presentation_title=presentation_title, 
                            product_urls=product_urls)
def create_catalog_from_products(catalog_name, products):
    """Create a new catalog from product data"""
    try:
        # Load or create catalogs file
        catalogs_file = os.path.join(current_app.root_path, "Test", "catalogs.json")
        catalogs = {}
        if os.path.exists(catalogs_file):
            with open(catalogs_file, 'r', encoding='utf-8') as f:
                catalogs = json.load(f)
        
        # Generate new catalog ID
        new_id = f"catalog_{len(catalogs) + 1}"
        catalogs[new_id] = {
            'id': new_id,
            'name': catalog_name,
            'description': f'Created from presentation on {datetime.now().strftime("%Y-%m-%d")}',
            'products': products,
            'created_at': datetime.now().isoformat()
        }
        
        # Save back to file
        with open(catalogs_file, 'w', encoding='utf-8') as f:
            json.dump(catalogs, f, indent=4)
        
        return True
    
    except Exception as e:
        current_app.logger.error(f"Error creating catalog: {str(e)}")
        return False
    
@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


# --- Template Management Routes ---


@app.route('/templates')
@login_required
def templates():
    """
    Endpoint for template management.
    Returns a list of templates with metadata and preview URLs for the frontend.
    """
    template_dir = os.path.join(current_app.root_path, "templates_data")
    templates = []

    if os.path.exists(template_dir):
        for fname in os.listdir(template_dir):
            if fname.endswith('.json'):
                json_path = os.path.join(template_dir, fname)
                try:
                    with open(json_path, 'r', encoding='utf-8') as f:
                        config_data = json.load(f)
                    config = TemplateConfig.model_validate(config_data)
                    # Gather preview URLs from layouts
                    preview_urls = []
                    for layout in config.layouts:
                        if layout.preview_url:
                            preview_path = os.path.join(current_app.root_path, layout.preview_url.lstrip('/'))
                            if os.path.exists(preview_path):
                                preview_urls.append(layout.preview_url)
                            else:
                                current_app.logger.warning(f"Preview image not found: {preview_path}")
                    
                    templates.append({
                        "name": config.template_name,
                        "description": config.description or "",
                        "layout_count": len(config.layouts),
                        "preview_urls": preview_urls,
                        "has_previews": len(preview_urls) > 0
                    })
                except Exception as e:
                    current_app.logger.warning(f"Failed to load template config {fname}: {e}")

    return render_template('templates.html', templates=templates)

# Import PlaceholderMapping along with other models


@app.route('/templates/upload', methods=['POST'])
@login_required
def upload_template():
    """
    Handle PPTX file upload, analyze layouts/placeholders, generate preview images,
    and create a TemplateConfig instance.
    """
    if 'template' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['template']
    if not file.filename.lower().endswith('.pptx'):
        return jsonify({'error': 'Only .pptx files are allowed'}), 400

    try:
        template_name = os.path.splitext(file.filename)[0]
        template_dir = os.path.join(current_app.root_path, "templates_data")
        os.makedirs(template_dir, exist_ok=True)
        target_pptx_path = os.path.join(template_dir, f"{template_name}.pptx")
        file.save(target_pptx_path)

        prs = Presentation(target_pptx_path)
        temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
        os.makedirs(temp_dir, exist_ok=True)

        layouts = []
        for idx, layout in enumerate(prs.slide_layouts):
            placeholders = []
            for ph_idx, ph in enumerate(layout.placeholders):
                placeholders.append(PlaceholderInfo(
                    index=ph_idx,
                    ph_idx=ph.placeholder_format.idx,
                    type=str(ph.placeholder_format.type),
                    name=ph.name or f'placeholder_{ph.placeholder_format.idx}',
                    shape_type=type(ph).__name__
                ).model_dump())
            # Generate preview image
                # Ensure temp directory exists
                os.makedirs(temp_dir, exist_ok=True)
                
                img_path = os.path.join(temp_dir, f"{template_name}_layout_{idx}.png")
                slide = prs.slides.add_slide(layout)
                
                try:
                    # Get slide dimensions (in inches)
                    slide_width = prs.slide_width.inches
                    slide_height = prs.slide_height.inches
                    
                    # Convert to pixels (assuming 96 DPI)
                    width_px = int(slide_width * 96)
                    height_px = int(slide_height * 96)
                    img = Image.new('RGB', (width_px, height_px), color='white')
                    draw = ImageDraw.Draw(img)
                    
                    # Draw placeholder representations
                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            # Draw text placeholder
                            left = int(shape.left.inches * 96)
                            top = int(shape.top.inches * 96)
                            width = int(shape.width.inches * 96)
                            height = int(shape.height.inches * 96)
                            draw.rectangle([left, top, left+width, top+height], 
                                         outline='blue', width=2)
                            draw.text((left+5, top+5), shape.name or 'Text', fill='blue')
                        elif shape.shape_type == 13:  # Picture placeholder
                            # Draw image placeholder
                            left = int(shape.left.inches * 96)
                            top = int(shape.top.inches * 96)
                            width = int(shape.width.inches * 96)
                            height = int(shape.height.inches * 96)
                            draw.rectangle([left, top, left+width, top+height],
                                         outline='green', width=2)
                            draw.text((left+5, top+5), 'Image', fill='green')
                    
                    # Save the preview image
                    img.save(img_path, 'PNG', quality=100)
                    print(f"Created layout preview at: {img_path}")
                    
                except Exception as e:
                    print(f"Error creating layout preview: {str(e)}")
                    # Create a simple fallback image
                    img = Image.new('RGB', (800, 600), color='lightgray')
                    draw = ImageDraw.Draw(img)
                    draw.text((50, 50), f"Layout {idx+1}", fill='black')
                    img.save(img_path, 'PNG')
            
            preview_url = f"/static/temp_layouts/{template_name}_layout_{idx}.png"

            # --- Dynamic Product Count & Mapping Inference ---
            inferred_product_count = 0
            inferred_mappings = []
            processed_base_names = set() # To avoid duplicate base mappings

            # Infer mappings based on common patterns
            common_mappings = {
                "Title": {"data_source": "presentation_title", "applies": False},
                "name": {"data_source": "product.name", "applies": True},
                "Picture": {"data_source": "product.images[0]", "applies": True},
                "attributes": {"data_source": "product.attributes", "applies": True},
                "Table": {"data_source": "product.get_pricing_table_data()", "applies": True},
                "link": {"data_source": "product.URL", "applies": True},
                # Add more common patterns here if needed
            }

            for ph_info in placeholders:
                placeholder_name = ph_info['name']
                # Check for indexed patterns (e.g., name1, Picture2)
                match = re.match(r"([a-zA-Z_]+)(\d+)$", placeholder_name)
                if match:
                    base_name = match.group(1)
                    index = int(match.group(2))
                    inferred_product_count = max(inferred_product_count, index)

                    if base_name in common_mappings and base_name not in processed_base_names:
                        mapping_info = common_mappings[base_name]
                        inferred_mappings.append(PlaceholderMapping(
                            placeholder_name_pattern=f"{base_name}\\d+", # Use regex pattern
                            data_source=mapping_info["data_source"],
                            mapping_type='expression',
                            applies_to_product_index=mapping_info["applies"],
                            is_required=False # Default to not required
                        ).model_dump())
                        processed_base_names.add(base_name)
                # Check for non-indexed patterns (e.g., Title)
                elif placeholder_name in common_mappings and placeholder_name not in processed_base_names:
                     mapping_info = common_mappings[placeholder_name]
                     # Only add if it doesn't apply per product index (avoids adding 'name' if 'name1' exists)
                     if not mapping_info["applies"]:
                         inferred_mappings.append(PlaceholderMapping(
                             placeholder_name_pattern=placeholder_name, # Exact name
                             data_source=mapping_info["data_source"],
                             mapping_type='expression',
                             applies_to_product_index=mapping_info["applies"],
                             is_required=False
                         ).model_dump())
                         processed_base_names.add(placeholder_name)

            # If no indexed placeholders were found, but there are placeholders, assume count is 1
            if inferred_product_count == 0 and len(placeholders) > 0:
                 # Check if any non-indexed, product-related mappings were added
                 has_product_mapping = any(
                     m['applies_to_product_index'] for m in inferred_mappings
                 )
                 if has_product_mapping:
                     inferred_product_count = 1 # Assume 1 product if relevant placeholders exist but aren't indexed

            layouts.append(LayoutConfig(
                name=layout.name or f'layout_{len(layouts)+1}',
                product_count=inferred_product_count, # Use inferred count
                mappings=inferred_mappings, # Use inferred mappings
                placeholders=placeholders, # Keep original placeholder list
                required_placeholders=[], # Keep empty for now
                preview_url=preview_url
            ).model_dump())
            # --- End Dynamic Inference ---

        # Create TemplateConfig and save as JSON
        config = TemplateConfig(
            template_name=template_name,
            file_path=target_pptx_path,
            description=f"Auto-generated configuration for {template_name}",
            layouts=layouts
        )
        config_path = os.path.join(template_dir, f"{template_name}.json")
        with open(config_path, 'w', encoding='utf-8') as f:
            f.write(config.model_dump_json(indent=4))

        return jsonify({
            'template_name': template_name,
            'layouts': layouts
        })

    except Exception as e:
        return jsonify({'error': f'Error processing PPT: {str(e)}'}), 500

def cleanup_temp_files(template_name):
    """Remove temporary layout preview images."""
    temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
    if os.path.exists(temp_dir):
        for filename in os.listdir(temp_dir):
            if filename.startswith(f"{template_name}_layout_") and filename.endswith(".png"):
                file_path = os.path.join(temp_dir, filename)
                try:
                    os.remove(file_path)
                    print(f"Deleted temporary file: {filename}")
                except Exception as e:
                    print(f"Error deleting temporary file {filename}: {str(e)}")

@app.route('/templates/save', methods=['POST'])
@login_required
def save_template():
    """
    Save template data to file, validating with TemplateConfig (pydantic).
    """
    try:
        template_data = request.get_json()
        if not template_data:
            return jsonify({'error': 'No data provided'}), 400
            
        # Validate required fields
        if not template_data.get('template_name'):
            return jsonify({'error': 'Template name required'}), 400
        if not template_data.get('file_path'):
            return jsonify({'error': 'File path required'}), 400

        # Validate using TemplateConfig
        config = TemplateConfig.model_validate(template_data)
        template_name = config.template_name

        template_dir = os.path.join(current_app.root_path, "templates_data")
        os.makedirs(template_dir, exist_ok=True)

        file_path = os.path.join(template_dir, f"{template_name}.json")
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(config.model_dump_json(indent=4))

        return jsonify({'message': 'Template saved successfully'}), 200

    except Exception as e:
        # Return 400 for validation errors, 500 for server errors
        if isinstance(e, ValueError):
            return jsonify({'error': str(e)}), 400
        return jsonify({'error': 'Internal server error'}), 500

@app.route('/templates/load')
@login_required
def load_template():
    """
    Load template data from file and return as dict (validated by TemplateConfig).
    """
    try:
        template_name = request.args.get('name')
        if not template_name:
            return jsonify({'error': 'Template name required'}), 400

        template_dir = os.path.join(current_app.root_path, "templates_data")
        file_path = os.path.join(template_dir, f"{template_name}.json")

        if not os.path.exists(file_path):
            return jsonify({'error': 'Template not found'}), 404

        with open(file_path, "r", encoding="utf-8") as f:
            config = TemplateConfig.model_validate_json(f.read())
        # Removed cleanup_temp_files(template_name) call to prevent premature deletion of previews
        return jsonify(config.model_dump()), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/templates/layouts')
@login_required
def get_template_layouts():
    """
    Returns a list of layout names for a given template.
    """
    template_name = request.args.get('name')
    if not template_name:
        return jsonify({'error': 'Template name required'}), 400

    template_dir = os.path.join(current_app.root_path, "templates_data")
    config_path = os.path.join(template_dir, f"{template_name}.json")

    if not os.path.exists(config_path):
        return jsonify({'error': 'Template configuration not found'}), 404

    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            config_data = json.load(f)
        
        # Basic validation of loaded data
        if not isinstance(config_data, dict) or 'layouts' not in config_data or not isinstance(config_data['layouts'], list):
             raise ValueError("Invalid config format: missing or invalid 'layouts' list.")

        layout_names = [layout.get('name') for layout in config_data['layouts'] if isinstance(layout, dict) and layout.get('name')]
        
        return jsonify(layout_names)

    except json.JSONDecodeError:
        current_app.logger.error(f"Error decoding JSON for template: {template_name}")
        return jsonify({'error': 'Invalid template configuration file format.'}), 500
    except ValueError as e:
         current_app.logger.error(f"Invalid config data for template {template_name}: {e}")
         return jsonify({'error': str(e)}), 500
    except Exception as e:
        current_app.logger.error(f"Error loading layouts for template {template_name}: {e}", exc_info=True)
        return jsonify({'error': 'Failed to load template layouts.'}), 500


# --- Sync & Product Routes ---

scrape_thread = None  # We'll store the background thread here
@app.route('/sync', methods=['POST'])
def start_sync():
    """
    Existing route to start the scraping process in a background thread.
    """
    global scrape_thread
    # Check if there's a job already running
    if scrape_thread and scrape_thread.is_alive():
        return jsonify({
            "status": "error",
            "message": "Scrape already in progress."
        }), 400

    # Reset status to idle before we begin
    SCRAPE_STATUS["status"] = "idle"
    SCRAPE_STATUS["progress"] = 0
    SCRAPE_STATUS["total"] = 0
    SCRAPE_STATUS["message"] = ""

    # Start the scraping in a background thread
    scrape_thread = threading.Thread(target=run_scraper)
    scrape_thread.start()

    return jsonify({
        "status": "started", 
        "message": "Scraping started in background."
    }), 200

@app.route('/sync-status', methods=['GET'])
def get_sync_status():
    """
    Existing route to retrieve scraping status from scrapper_3.py
    """
    return jsonify({
        "status": SCRAPE_STATUS["status"],
        "progress": SCRAPE_STATUS["progress"],
        "total": SCRAPE_STATUS["total"],
        "message": SCRAPE_STATUS["message"]
    }), 200

# Register the products blueprint
@app.route('/products', methods=['GET'])
@login_required
def show_products():
    """
    Displays products from all_products.json or a chosen version if ?version= is provided.
    If ?format=json is present, returns raw JSON data instead of HTML.
    """
    # NEW: check for a 'version' query param
    version = request.args.get('version', None)
    if version:
        file_name = f"all_products_{version}.json"
    else:
        file_name = "all_products.json"

    file_path = os.path.join(current_app.root_path, "Test", file_name)
    
    # If the requested file doesn't exist, fall back to all_products.json
    if not os.path.exists(file_path):
        file_path = os.path.join(current_app.root_path, "Test", "all_products.json")
        version=None

    with open(file_path, encoding='utf-8') as f:
        products_data = json.load(f)

    # If the user wants JSON, return it directly
    if request.args.get('format') == 'json':
        return jsonify(products_data)
    
    # Otherwise, render the template
    return render_template('products.html', products=products_data,version=version)

@app.route('/products/list', methods=['GET'])
@login_required
def list_products():
    """
    Returns a list of all products from the main product file for the selection modal.
    """
    # TODO: Consider switching to Supabase fetch later if needed
    file_path = os.path.join(current_app.root_path, "Test", "all_products.json")
    
    if not os.path.exists(file_path):
        return jsonify({"error": "Product data file not found."}), 404
        
    try:
        with open(file_path, encoding='utf-8') as f:
            products_data_dict = json.load(f)
        
        # Convert dictionary to list, adding product_id to each object
        products_list = []
        for product_id, product_details in products_data_dict.items():
            product_details['product_id'] = product_id # Ensure product_id is part of the object
            products_list.append(product_details)
            
        return jsonify(products_list)
    except Exception as e:
        current_app.logger.error(f"Error loading or processing products for list: {str(e)}")
        return jsonify({"error": "Failed to load product data."}), 500

# NEW: Route to list all available product history
@app.route('/products/history', methods=['GET'])
@login_required
def products_history():
    """
    Lists all timestamped all_products_YYYYMMDD_HHMM.json files
    so users can pick which version to view.
    Returns a JSON response with {"history_files": [...]}
    """
    onedrive_folder_link = os.getenv("ONEDRIVE_BACKUP_FOLDER")
    # Grab files that match the pattern all_products_YYYYmmdd_HHMM.json
    history_files = ppt_handler.List_files_in_onedrive(onedrive_folder_link)

    return jsonify({"history_files": history_files})

# NEW: Route to load a specific history file for preview or full load
@app.route('/products/load-history', methods=['GET'])
@login_required
def load_history_file():
    file_name = request.args.get('file')
    onedrive_folder_link = os.getenv("ONEDRIVE_BACKUP_FOLDER")

    data = ppt_handler.get_file_content_from_onedrive(onedrive_folder_link,file_name)

    # Return full data as JSON
    return jsonify(data)
@app.route('/catalogs', methods=['GET', 'POST'])
@login_required
def catalogs():
    catalogs_file = os.path.join(current_app.root_path, "Test", "catalogs.json")
    
    if request.method == 'GET':
        if not os.path.exists(catalogs_file):
            return jsonify({}), 200
        
        with open(catalogs_file, 'r', encoding='utf-8') as f:
            catalogs_data = json.load(f)
        
        if request.args.get('format') == 'json':
            return jsonify(catalogs_data)
        
        return render_template('catalogs.html', catalogs=catalogs_data)
    
    elif request.method == 'POST':
        # Handle catalog creation
        data = request.get_json()
        
        # Load existing catalogs or create new dict
        if os.path.exists(catalogs_file):
            with open(catalogs_file, 'r', encoding='utf-8') as f:
                catalogs_data = json.load(f)
        else:
            catalogs_data = {}
        
        # Generate new ID
        new_id = f"catalog_{len(catalogs_data) + 1}"
        
        # Add new catalog
        catalogs_data[new_id] = {
            'id': new_id,
            'name': data.get('name'),
            'description': data.get('description'),
            'products': []
        }
        
        # Save back to file
        with open(catalogs_file, 'w', encoding='utf-8') as f:
            json.dump(catalogs_data, f, indent=4)
        
        return jsonify({'id': new_id}), 201

@app.route('/catalogs/<catalog_id>', methods=['PUT', 'DELETE'])
@login_required
def catalog(catalog_id):
    catalogs_file = os.path.join(current_app.root_path, "Test", "catalogs.json")
    
    if not os.path.exists(catalogs_file):
        return jsonify({'error': 'No catalogs exist'}), 404
    
    with open(catalogs_file, 'r', encoding='utf-8') as f:
        catalogs_data = json.load(f)
    
    if catalog_id not in catalogs_data:
        return jsonify({'error': 'Catalog not found'}), 404
    
    if request.method == 'PUT':
        # Update catalog
        data = request.get_json()
        catalogs_data[catalog_id].update({
            'name': data.get('name', catalogs_data[catalog_id]['name']),
            'description': data.get('description', catalogs_data[catalog_id]['description'])
        })
        
        with open(catalogs_file, 'w', encoding='utf-8') as f:
            json.dump(catalogs_data, f, indent=4)
        
        return jsonify({'message': 'Catalog updated'}), 200
    
    elif request.method == 'DELETE':
        # Delete catalog
        del catalogs_data[catalog_id]
        
        with open(catalogs_file, 'w', encoding='utf-8') as f:
            json.dump(catalogs_data, f, indent=4)
        
        return jsonify({'message': 'Catalog deleted'}), 200

# NEW: Route to show and back up "deleted products"
@app.route('/deleted_products', methods=['GET'])
@login_required
def show_deleted_products():
    """
    1. Get ?since=<MM/DD/YYYY> from query params.
    2. Fetch or generate the deleted_products_since_YYYYMMDD.json file.
    3. Compare with existing product data using check_deleted_products.
    4. Create a new backup file and upload it to OneDrive.
    5. Return JSON structured with filenames as keys and product details as values.
    """
    since_date_str = request.args.get('since', None)
    if not since_date_str:
        return jsonify({"error": "Missing 'since' query parameter. Use ?since=MM/DD/YYYY"}), 400

    safe_date_str = since_date_str.replace('/', '-')
    deleted_file_path = f"deleted_products_since_{safe_date_str}.json"

    # Ensure deleted file exists or generate it
    if not os.path.exists(deleted_file_path):
        deleted_products = fetch_deleted_products(since_date_str)
        deleted_file_path = save_deleted_products_to_file(deleted_products, since_date_str)

    # Check if deleted file exists
    if not os.path.exists(deleted_file_path):
        return jsonify({"error": f"No deleted products file found for {since_date_str}"}), 404

    with open(deleted_file_path, 'r', encoding='utf-8') as df:
        deleted_data = json.load(df)

    # If no deleted products, return an empty response
    if not deleted_data:
        return jsonify({"message": "No deleted products found"}), 200

    # Extract deleted product IDs
    deleted_ids = {str(item['Id']) for item in deleted_data}

    # Compare deleted IDs with existing products
    directory_to_check = os.path.join(current_app.root_path, "Test")
    report = check_products_in_files(directory_to_check, deleted_ids)

    def load_data(file_name):
        file_path = os.path.join(current_app.root_path, "Test", file_name)
        with open(file_path, "r") as f:
            product_data = json.load(f)
            return product_data

    # Build the structured response (filename as key, product details as values)
    final_deleted_data = {}
    for filename, deleted_in_file in report.items():
        if deleted_in_file:
            final_deleted_data[filename] = []
            all_products = load_data(filename)
            for did in deleted_in_file:
                product_details = all_products.get(str(did), None)
                if product_details:
                    final_deleted_data[filename].append(product_details)
                else:
                    # If product details are missing, return a placeholder
                    final_deleted_data[filename].append({
                        "product_id": did,
                        "name": "Unknown",
                        "price": "N/A",
                        "image_url": [],
                        "stores": [],
                        "URL": "Not Available"
                    })

    if not final_deleted_data:
        return jsonify({"message": "No deleted products were found in the given timeframe"}), 200

    # Create a backup file
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    deleted_report_filename = f"deleted_products_report_{timestamp}.json"
    deleted_report_path = os.path.join(directory_to_check, deleted_report_filename)

    with open(deleted_report_path, 'w', encoding='utf-8') as backup_file:
        json.dump(final_deleted_data, backup_file, indent=4)

    # Upload to OneDrive if needed
    onedrive_folder_link = os.getenv("ONEDRIVE_DELETED_FOLDER")
    if onedrive_folder_link:
        ppt_handler.upload_file_to_onedrive(deleted_report_path, onedrive_folder_link)

    # Return the structured JSON response
    return jsonify(final_deleted_data), 200



def cleanup_temp_files(template_name):
    """Remove temporary layout preview images."""
    temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
    if os.path.exists(temp_dir):
        for filename in os.listdir(temp_dir):
            if filename.startswith(f"{template_name}_layout_") and filename.endswith(".png"):
                file_path = os.path.join(temp_dir, filename)
                try:
                    os.remove(file_path)
                    print(f"Deleted temporary file: {filename}")
                except Exception as e:
                    print(f"Error deleting temporary file {filename}: {str(e)}")

    
@app.route('/templates/delete/<template_name>', methods=['DELETE'])
@login_required
def delete_template(template_name):
    """Delete template configuration (.json) and associated .pptx file."""
    if not template_name:
        return jsonify({'error': 'Template name required'}), 400

    template_dir = os.path.join(current_app.root_path, "templates_data")
    json_path = os.path.join(template_dir, f"{template_name}.json")
    pptx_path = os.path.join(template_dir, f"{template_name}.pptx")

    deleted_files = []
    errors = []

    # Attempt to delete JSON file
    try:
        if os.path.exists(json_path):
            os.remove(json_path)
            deleted_files.append(f"{template_name}.json")
        else:
            errors.append(f"File not found: {template_name}.json")
    except Exception as e:
        errors.append(f"Error deleting {template_name}.json: {str(e)}")

    # Attempt to delete PPTX file
    try:
        if os.path.exists(pptx_path):
            os.remove(pptx_path)
            deleted_files.append(f"{template_name}.pptx")
        else:
            # It's okay if the pptx doesn't exist, maybe it wasn't saved previously
            pass 
    except Exception as e:
        errors.append(f"Error deleting {template_name}.pptx: {str(e)}")

    if errors:
        # Return error if deletion failed for JSON or encountered issues with PPTX
        return jsonify({'error': '; '.join(errors), 'deleted': deleted_files}), 500
    elif not deleted_files:
         # If neither file existed
         return jsonify({'error': f"Template '{template_name}' not found."}), 404
    else:
        # Return success if at least the JSON was deleted without critical errors
        return jsonify({'message': f"Deleted: {', '.join(deleted_files)}"}), 200

# NEW Endpoint for Template Generation with Product Selection
# TODO: Implement the actual generation logic using TemplateProcessor
@app.route('/templates/generate_presentation', methods=['POST'])
@login_required
def generate_presentation_from_template_and_products():
    """
    Generates a presentation using a selected template and a list of product IDs.
    """
    try:
        data = request.get_json()
        template_name = data.get('template_name')
        product_ids = data.get('product_ids')

        if not template_name or not product_ids:
            return jsonify({"error": "Missing template_name or product_ids"}), 400

        current_app.logger.info(f"Received request to generate presentation for template '{template_name}' with products: {product_ids}")

        # --- Implementation ---
        
        # 1. Construct config path and check existence
        template_dir = os.path.join(current_app.root_path, "templates_data")
        config_path = os.path.join(template_dir, f"{template_name}.json")
        
        if not os.path.exists(config_path):
            current_app.logger.error(f"Template config not found: {config_path}")
            return jsonify({"error": f"Template configuration '{template_name}.json' not found."}), 404

        # 2. Instantiate TemplateProcessor (will also check for .pptx file)
        try:
            processor = TemplateProcessor(config_path)
        except ValueError as e:
            current_app.logger.error(f"Failed to initialize TemplateProcessor for {template_name}: {e}")
            return jsonify({"error": f"Failed to load template '{template_name}': {e}"}), 500
            
        # 3. Fetch product data (using logic similar to /products/list for now)
        #    TODO: Switch to Supabase fetch later
        products_file_path = os.path.join(current_app.root_path, "Test", "all_products.json")
        if not os.path.exists(products_file_path):
             current_app.logger.error(f"Product data file not found: {products_file_path}")
             return jsonify({"error": "Product data file not found."}), 500
        
        try:
            with open(products_file_path, encoding='utf-8') as f:
                all_products_dict = json.load(f)
        except Exception as e:
             current_app.logger.error(f"Error reading product data file: {e}")
             return jsonify({"error": "Failed to read product data."}), 500

        # Filter and validate product data for the requested IDs
        products_to_process = []
        for pid in product_ids:
            product_api_data = all_products_dict.get(str(pid)) # Ensure ID is string for lookup
            if product_api_data:
                try:
                    # Add product_id if missing before validation
                    # Instantiate ProductModel using the classmethod
                    product = ProductModel.from_api_data(product_api_data) 
                    products_to_process.append(product)
                except Exception as e: # Catch instantiation/parsing errors
                    current_app.logger.warning(f"Skipping product {pid} due to instantiation/parsing error: {e}")
            else:
                current_app.logger.warning(f"Product ID {pid} not found in data file. Skipping.")

        if not products_to_process:
             return jsonify({"error": "No valid product data found for the selected IDs."}), 400

        # 4. Generate presentation into buffer
        output_buffer = BytesIO()
        # Using template_name as presentation_title for now, as it's not passed from frontend
        success = processor.generate_presentation(
            product_ids=[p.id for p in products_to_process], # Correct attribute is p.id
            output_buffer=output_buffer, 
            presentation_title=template_name # Use template name as title
        )

        # 5. Check success and return file
        if not success:
            current_app.logger.error(f"TemplateProcessor failed to generate presentation for {template_name}")
            return jsonify({"error": "Failed to generate presentation."}), 500

        output_filename = f"{template_name}_generated_{datetime.now().strftime('%Y%m%d%H%M')}.pptx"
        
        return send_file(
            output_buffer,
            as_attachment=True,
            download_name=output_filename,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )

    except Exception as e:
        current_app.logger.error(f"Error in /templates/generate_presentation: {str(e)}", exc_info=True)
        return jsonify({"error": f"An unexpected error occurred: {str(e)}"}), 500


# Old route for generating presentation from template (kept for reference/potential reuse)
@app.route('/generate_from_template', methods=['POST'])
@login_required
def generate_from_template():
    """Generates a new presentation from a stored template and product data."""
    try:
        # --- 1. Get Data from Form ---
        template_name = request.form.get('template_name', '').strip()
        presentation_title = request.form.get('presentation_title', '').strip()
        product_urls = request.form.get('product_urls', '').strip()
        add_to_catalog = request.form.get('add_to_catalog') == 'on'

        if not template_name or not presentation_title or not product_urls:
            flash('Please select a template, provide a title, and product URLs', 'error')
            # Redirect back to index, preserving form data if possible
            return redirect(url_for('index', 
                                    product_urls=product_urls, 
                                    presentation_title=presentation_title))

        # --- 2. Load Template Files ---
        template_dir = os.path.join(current_app.root_path, "templates_data")
        json_path = os.path.join(template_dir, f"{template_name}.json")
        pptx_path = os.path.join(template_dir, f"{template_name}.pptx")

        if not os.path.exists(json_path) or not os.path.exists(pptx_path):
            flash(f"Template files for '{template_name}' not found.", 'error')
            return redirect(url_for('index', 
                                    product_urls=product_urls, 
                                    presentation_title=presentation_title))

        # Load JSON configuration
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
            layout_name = config.get('layout_name')
            # --- Use new mapping structure ---
            user_mappings = config.get('mappings') 
            product_count = config.get('product_count')
            if not layout_name or not user_mappings or not product_count:
                raise ValueError("Invalid template configuration: missing layout_name, mappings, or product_count.")
        except Exception as e:
            flash(f"Error loading template configuration '{template_name}.json': {str(e)}", 'error')
            return redirect(url_for('index', 
                                    product_urls=product_urls, 
                                    presentation_title=presentation_title))

        # Load Base Presentation
        try:
            prs = Presentation(pptx_path)
        except Exception as e:
            flash(f"Error loading template presentation '{template_name}.pptx': {str(e)}", 'error')
            return redirect(url_for('index', 
                                    product_urls=product_urls, 
                                    presentation_title=presentation_title))

        # --- 3. Determine Slide Layout Dynamically ---
        num_products = len(extract_product_ids(product_urls))
        if num_products <= 4:
            layout_name = "4Product"
        elif num_products <= 8:
            layout_name = "8Product"
        else:
            layout_name = "4Product"  # Default layout

        slide_layout = None
        for layout in prs.slide_layouts:
            if layout.name == layout_name:
                slide_layout = layout
                break

        if not slide_layout:
            flash(f"Slide layout '{layout_name}' not found in template '{template_name}.pptx'.", 'error')
            return redirect(url_for('index',
                                    product_urls=product_urls,
                                    presentation_title=presentation_title))

        # --- 4. Process Products ---
        product_ids = extract_product_ids(product_urls)
        if not product_ids:
            flash('No valid product IDs found in URLs', 'error')
            return redirect(url_for('index', 
                                    product_urls=product_urls, 
                                    presentation_title=presentation_title))

        catalog_products = [] # For optional catalog creation

        for product_id in product_ids:
            product_data = fetch_product_data(product_id)
            if not product_data:
                print(f"Warning: No data found for product ID: {product_id}") # Log warning
                continue

            slide = prs.slides.add_slide(slide_layout)

            # --- 5. Populate Placeholders using Saved Mappings ---
            # Get placeholder shapes from the slide
            slide_placeholders = {ph.name: ph for ph in slide.placeholders if ph.name}

            # Loop through products for this slide (up to product_count)
            num_products_on_slide = len(product_ids) # Assuming one product per slide for now, adjust if needed
            
            # TODO: Adjust logic if multiple products per slide based on product_count
            # This example assumes one product per slide for simplicity
            
            product_index = 1 # Assuming product index starts at 1 for suffixes like name1, Picture1

            # Iterate through the saved mappings (base_name -> data_source)
            for base_name, data_source in user_mappings.items():
                placeholder_name = f"{base_name}{product_index}" # Construct specific placeholder name
                
                if placeholder_name in slide_placeholders:
                    shape = slide_placeholders[placeholder_name]
                    
                    # Get data based on data_source string
                    value = None
                    if data_source == "product.name":
                        value = product_data.get("Name", "N/A")
                    elif data_source == "product.description":
                         value = product_data.get("Description", "N/A")
                    elif data_source == "product.price":
                         value = calculate_product_price(product_data)
                    elif data_source == "product.images[0]" and product_data.get("Images"):
                         value = fix_image_url(product_data["Images"][0])
                    elif data_source == "product.link":
                         product_id_str = str(product_data.get("Id", ""))
                         value = f"https://espweb.asicentral.com/Default.aspx?productID={product_id_str}" if product_id_str else ""
                    # Add more data source evaluations as needed (attributes, table)
                    
                    # Populate based on placeholder type
                    if shape.has_text_frame:
                        shape.text = str(value) if value is not None else ""
                    elif shape.shape_type == 13 and value and isinstance(value, str) and value.startswith("http"): # Picture placeholder
                        try:
                            response = requests.get(value, timeout=10)
                            response.raise_for_status()
                            image_stream = BytesIO(response.content)
                            shape.insert_picture(image_stream)
                        except Exception as e:
                            print(f"Warning: Failed to handle image {value}: {str(e)}")
                    # Add logic for TABLE placeholders if needed, using data_source like 'product.get_pricing_table_data()'
                    
                else:
                     print(f"Warning: Placeholder '{placeholder_name}' defined in mapping but not found on slide.")

            # Set slide title (if mapped)
            title_data_source = user_mappings.get("Title") # Assuming 'Title' is the base name used
            if title_data_source == "presentation_title" and presentation_title:
                 # Find the title placeholder shape (often idx 0 or specific name)
                 title_shape = None
                 for ph in slide.placeholders:
                     # Heuristic: Title is often the first placeholder or has 'Title' in its name
                     if ph.placeholder_format.idx == 0 or 'Title' in ph.name: 
                         title_shape = ph
                         break
                 if title_shape:
                     try:
                         title_shape.text = presentation_title
                     except Exception as title_e:
                         print(f"Warning: Error setting slide title: {str(title_e)}")

            # Optionally create catalog data
            if add_to_catalog:
                catalog_product = create_catalog_product_data(product_data)
                if catalog_product:
                    catalog_products.append(catalog_product)

        # --- 6. Save and Return Presentation ---
        output_buffer = BytesIO()
        prs.save(output_buffer)
        output_buffer.seek(0)

        # Optionally create catalog if requested
        if add_to_catalog and catalog_products:
             catalog_created = create_catalog_from_products(presentation_title, catalog_products)
             if catalog_created:
                 flash('Catalog created successfully!', 'success')
             else:
                 flash('Catalog creation failed.', 'warning')


        # Determine filename for download
        output_filename = f"{presentation_title.replace(' ', '_')}_{template_name}.pptx"

        return send_file(
            output_buffer,
            as_attachment=True,
            download_name=output_filename,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )

    except Exception as e:
        # Log the full error for debugging
        current_app.logger.error(f"Error in generate_from_template: {str(e)}", exc_info=True) 
        flash(f'An unexpected error occurred: {str(e)}', 'danger')
        return redirect(url_for('index'))


if __name__ == '__main__':
    app.run(debug=True, port=5000)
