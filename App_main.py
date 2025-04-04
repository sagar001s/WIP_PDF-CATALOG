import json
import os
from flask import Flask, render_template, redirect, request, url_for, session, flash, send_from_directory, jsonify, current_app
from pptx import Presentation  # For PPT file analysis
from functools import wraps
import threading
from flask_cors import CORS
from datetime import datetime

# Existing imports from your code
from Main_app import extract_product_ids
from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler
from scrapper_3 import SCRAPE_STATUS, run_scraper

# NEW imports for the “deleted products” feature
from check_deleted_products import check_products_in_files
from fetch_deleted_products import fetch_deleted_products, save_deleted_products_to_file

app = Flask(__name__, static_url_path='/static', static_folder='static')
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
    return render_template('index.html', product_urls=product_urls)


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
        add_to_catalog = request.form.get('add_to_catalog') == 'on'  # Checkbox value
        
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

        # Generate presentation
        success, error_msg, catalog_products = ppt_handler.append_product_data_to_ppt(
            sharing_url=shared_link,
            product_ids=product_ids,
            slide_title=presentation_title,
            create_catalog=add_to_catalog
        )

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

@app.route('/templates')
@login_required
def templates():
    """Endpoint for template management"""
    template_dir = os.path.join(current_app.root_path, "templates_data")
    templates = []
    
    if os.path.exists(template_dir):
        templates = [f.replace('.json', '') 
                    for f in os.listdir(template_dir) 
                    if f.endswith('.json')]
    
    return render_template('templates.html', templates=templates)

@app.route('/templates/upload', methods=['POST'])
@login_required
def upload_template():
    """Handle PPT file upload and extract layout/placeholder info"""
    if 'template' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
        
    file = request.files['template']
    if not file.filename.lower().endswith('.pptx'):
        return jsonify({'error': 'Only .pptx files are allowed'}), 400

    try:
        # Save temp file
        temp_dir = os.path.join(current_app.root_path, "temp")
        os.makedirs(temp_dir, exist_ok=True)
        temp_path = os.path.join(temp_dir, file.filename)
        file.save(temp_path)

        # Analyze PPT
        prs = Presentation(temp_path)
        layouts = []
        
        for layout in prs.slide_layouts:
            placeholders = []
            for ph in layout.placeholders:
                placeholders.append({
                    'id': ph.placeholder_format.idx,
                    'name': ph.name or f'placeholder_{ph.placeholder_format.idx}',
                    'type': str(ph.placeholder_format.type)
                })
            
            layouts.append({
                'name': layout.name or f'layout_{len(layouts)+1}',
                'placeholders': placeholders
            })

        # Clean up temp file
        os.remove(temp_path)

        # Generate template name from filename
        template_name = os.path.splitext(file.filename)[0]
        
        return jsonify({
            'template_name': template_name,
            'layouts': layouts
        })

    except Exception as e:
        return jsonify({'error': f'Error processing PPT: {str(e)}'}), 500

@app.route('/templates/save', methods=['POST'])
@login_required
def save_template():
    """Save template data to file"""
    try:
        template_data = request.get_json()
        # Use 'template_name' key consistent with frontend
        template_name = template_data.get('template_name') 
        
        if not template_name:
            return jsonify({'error': 'Template name required'}), 400
            
        template_dir = os.path.join(current_app.root_path, "templates_data")
        os.makedirs(template_dir, exist_ok=True)
        
        file_path = os.path.join(template_dir, f"{template_name}.json")
        with open(file_path, 'w') as f:
            json.dump(template_data, f, indent=4) # Added indent for readability
            
        return jsonify({'message': 'Template saved successfully'}), 200
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/templates/load')
@login_required
def load_template():
    """Load template data from file"""
    try:
        template_name = request.args.get('name')
        if not template_name:
            return jsonify({'error': 'Template name required'}), 400

        template_dir = os.path.join(current_app.root_path, "templates_data")
        file_path = os.path.join(template_dir, f"{template_name}.json")

        if not os.path.exists(file_path):
            return jsonify({'error': 'Template not found'}), 404

        with open(file_path, 'r') as f:
            template_data = json.load(f)
            
        return jsonify(template_data), 200
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500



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

if __name__ == '__main__':
    app.run(debug=True, port=5000)
