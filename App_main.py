import json
import os
from flask import Flask, render_template, redirect, request, url_for, session, flash, send_from_directory, jsonify, current_app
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

# Initialize authentication and handler
auth = GraphAuthenticator(redirect_uri="https://power-automate.onrender.com/callback")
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
@login_required
def generate_presentation():
    try:
        shared_link = request.form.get('shared_link', '').strip()
        presentation_title = request.form.get('presentation_title', '').strip()
        product_urls = request.form.get('product_urls', '').strip()
        if not shared_link or not presentation_title or not product_urls:
            flash('Please provide shared link, title, and product URLs', 'error')
            return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)
        
        if not ppt_handler.ensure_authenticated():
            flash('Authentication failed!', 'error')
            return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)
            
        # Extract product IDs from URLs
        product_ids = extract_product_ids(product_urls)
        if not product_ids:
            flash('No valid product IDs found in URLs', 'error')
            return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)
            
        # Append product data to the shared presentation
        try:
            if ppt_handler.append_product_data_to_ppt(
                sharing_url=shared_link,
                product_ids=product_ids,
                slide_title=presentation_title
            ):
                flash('Presentation updated successfully!', 'success')
                return redirect(url_for('index'))  # Only redirect on success
            else:
                flash('Failed to update presentation', 'error')
                return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)
        except Exception as e:
            print(f"Error in presentation generation: {str(e)}")
            flash('Error while updating presentation', 'error')
            return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)
        
    except Exception as e:
        flash(f'Error generating presentation: {str(e)}', 'error')
        return render_template('index.html', shared_link=shared_link, presentation_title=presentation_title, product_urls=product_urls)

    
@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/favicon.ico')
def favicon():
    return send_from_directory(
        os.path.join(app.root_path, 'static', 'images'),
        'favicon.ico',
        mimetype='image/vnd.microsoft.icon'
    )

@app.route('/static/<path:filename>')
def static_files(filename):
    return send_from_directory('static', filename)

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
@app.route('/catalogs')
@login_required
def catalogs():
    return render_template('catalogs.html')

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
    app.run(debug=False, port=5000)
