import json
from flask import Flask, render_template, redirect, request, url_for, session, flash, send_from_directory,jsonify,current_app
from Main_app import extract_product_ids
from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler
import os
from functools import wraps
import threading
from scrapper_3 import run_scraper, SCRAPE_STATUS
from flask_cors import CORS

app = Flask(__name__, static_url_path='/static', static_folder='static')
app.secret_key = os.urandom(24)  # For session management
CORS(app)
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

@app.route('/')
@login_required
def index():
    return render_template('index.html')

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
            return redirect(url_for('index'))
    flash('Authentication failed!', 'error')
    return redirect(url_for('login'))

@app.route('/generate', methods=['POST'])
@login_required
def generate_presentation():
    try:
        # Get form data
        shared_link = request.form.get('shared_link')
        presentation_title = request.form.get('presentation_title')
        product_urls = request.form.get('product_urls', '').strip()
        
        if not shared_link or not presentation_title or not product_urls:
            flash('Please provide shared link, title and product URLs', 'error')
            return redirect(url_for('index'))
        
        if not ppt_handler.ensure_authenticated():
            flash('Authentication failed!', 'error')
            return redirect(url_for('login'))
            
        # Extract product IDs from URLs
        product_ids = extract_product_ids(product_urls)
        if not product_ids:
            flash('No valid product IDs found in URLs', 'error')
            return redirect(url_for('index'))
            
        # Append product data to the shared presentation with font size preservation
        try:
            if ppt_handler.append_product_data_to_ppt(
                sharing_url=shared_link,
                product_ids=product_ids,
                slide_title=presentation_title
            ):
                flash('Presentation updated successfully!', 'success')
            else:
                flash('Failed to update presentation', 'error')
        except Exception as e:
            print(f"Error in presentation generation: {str(e)}")
            flash('Error while updating presentation', 'error')
            
        return redirect(url_for('index'))
        
    except Exception as e:
        flash(f'Error generating presentation: {str(e)}', 'error')
        return redirect(url_for('index'))
    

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
    # Return the status from SCRAPE_STATUS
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
    If ?format=json is present in the query string, return raw JSON data.
    Otherwise, render the template as before.
    """
    file_path = os.path.join(current_app.root_path, "Test", "all_products.json")
    with open(file_path, encoding='utf-8') as f:
        products_data = json.load(f)

    # Check if the user wants JSON (e.g., /products?format=json)
    if request.args.get('format') == 'json':
        return jsonify(products_data)  # <--- Return JSON directly

    # Otherwise, do the normal HTML template render
    return render_template('products.html', products=products_data)


# Register the blueprint only once

if __name__ == '__main__':
    app.run(debug=True, port=5000) 
