import json,os,sys,logging
# Added send_file, BytesIO, requests, Inches
from flask import Flask, render_template, redirect, request, url_for, session, flash, send_from_directory, jsonify, current_app, send_file, g
from pptx import Presentation # Moved import here and aliased
from pptx.util import Inches # Needed for image handling potentially
from functools import wraps
import threading
from flask_cors import CORS
from datetime import datetime
import threading # Needed for threading
from io import BytesIO # Needed for in-memory file handling
from typing import List,Callable,Any # Import List for type annotations
import requests # Needed for downloading images
import re # Needed for regex in dynamic mapping inference
from flask_session import Session
import redis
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

# NEW imports for the "deleted products" feature
from check_deleted_products import check_products_in_files
from fetch_deleted_products import fetch_deleted_products, save_deleted_products_to_file

# Import TemplateProcessor and models
from template_processor import TemplateProcessor
from product_model import ProductModel # Import ProductModel
import requests
from dotenv import load_dotenv
import jwt
from jwt.algorithms import RSAAlgorithm


load_dotenv()
site_url = os.getenv("SITE_URL")

app = Flask(__name__, static_url_path='/static', static_folder='static')
# Flask-Session setup with Redis
app.config['SESSION_TYPE'] = 'redis'
app.config['SESSION_PERMANENT'] = False
app.config['SESSION_USE_SIGNER'] = True
app.config['SESSION_COOKIE_SECURE'] = True  # for HTTPS
app.config['SESSION_COOKIE_HTTPONLY'] = True # Prevent XSS
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax' #Safe login flow
app.config['SESSION_KEY_PREFIX'] = 'user_session:'
app.config['SESSION_REDIS'] = redis.Redis(
    host='localhost',
    port=6379,
    db=0,
    password=None
)
Session(app)

app.secret_key = os.getenv("FLASK_SECRET_KEY", "fallback-secret-key")

if not app.debug:
    for handler in logging.root.handlers[:]:
        logging.root.removeHandler(handler)

    handler = logging.StreamHandler(sys.stdout)
    handler.setLevel(logging.INFO)
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
    handler.setFormatter(formatter)

    app.logger.setLevel(logging.INFO)
    app.logger.addHandler(handler)

@app.before_request
def load_token_for_every_request():
    """
    Loads the token cache from the Flask session when needed.
    Only validates session/token mismatch when authentication is required.
    """
    # Skip for login and static routes
    if request.endpoint in ['login', 'static']:
        return
        
    # Only proceed if session indicates authentication is needed
    if not session.get('authenticated') or 'user_id' not in session:
        return
        
    user_id = session['user_id']
    try:
        # Load token cache only once per request
        if not hasattr(g, 'token_loaded'):
            auth.load_token_cache_from_session(session, user_id)
            g.token_loaded = True
            
        # Only validate user match if token was refreshed
        if hasattr(auth, 'token_was_refreshed') and auth.token_was_refreshed:
            token_user = auth.get_user_info()
            if token_user.get('id') != user_id:
                flash('Session user does not match token user. Please log in again.', 'error')
                session.clear()
                return redirect(url_for('login'))
    except Exception as e:
        current_app.logger.error(f"Token validation error: {str(e)}")
        session.clear()
        return redirect(url_for('login'))

   

if not app.debug:
    # Clear any existing handlers
    for handler in logging.root.handlers[:]:
        logging.root.removeHandler(handler)

    handler = logging.StreamHandler(sys.stdout)
    handler.setLevel(logging.INFO)
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
    handler.setFormatter(formatter)

    app.logger.setLevel(logging.INFO)
    app.logger.addHandler(handler)

app.secret_key = os.getenv("FLASK_SECRET_KEY", "fallback-secret-key")  # For session management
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
auth = GraphAuthenticator(redirect_uri=f'{site_url}/callback')
ppt_handler = GraphPowerPointHandler(auth)

def login_required(
    f: Callable[..., Any],
    session_key: str = 'authenticated',
    redirect_url: str = 'login',
    message: str = 'Please log in to access this page.'
) -> Callable[..., Any]:
    """
    Decorator to ensure authentication via either:
      - Flask session (for web users)
      - Microsoft Bearer token (for API clients)
    """
    @wraps(f)
    def decorated_function(*args: Any, **kwargs: Any):
        # ---- CASE 1: Web session user ----
        if session.get(session_key):
            return f(*args, **kwargs)

        # ---- CASE 2: Bearer token authentication ----
        auth_header = request.headers.get("Authorization", "")
        print(f"[DEBUG] Authorization header: {auth_header}")
        if auth_header:
            # Use the new validate_bearer_token function for cleaner validation
            validation_result = auth.validate_bearer_token(auth_header)
            
            if validation_result.get("success"):
                # Attach validated user info to the request object for use in the route
                request.user = {
                    "user_id": validation_result.get("user_id"),
                    "user_principal": validation_result.get("user_principal"),
                    "user_name": validation_result.get("user_name"),
                    "claims": validation_result.get("claims"),
                    "token_version": validation_result.get("version")
                }
                app.logger.info(f"API access granted to user: {request.user.get('user_name')}")
                
                return f(*args, **kwargs)
            else:
                # Token validation failed
                error_msg = validation_result.get("error", "Token validation failed")
                app.logger.warning(f"Bearer token validation failed: {error_msg}")
                return jsonify({
                    "error": "Unauthorized",
                    "message": error_msg,
                    "status": "error"
                }), validation_result.get("status_code", 401)

        # ---- CASE 3: Unauthorized ----
        if request.path.startswith("/api/"):
            return jsonify({"error": "Unauthorized"}), 401
        else:
            flash(message, "error")
            return redirect(url_for(redirect_url))
    return decorated_function

@app.route('/images/<path:filename>', methods=['GET'])
def serve_image(filename):
    return send_from_directory('images', filename)

@app.route('/', methods=['GET', 'POST'])
@login_required
def index():
    if request.method == 'POST':
        # Get product URLs from the form submission
        product_urls = request.form.get("product_urls", "").strip()
        # Save to session for persistence
        session['last_product_urls'] = product_urls
    else:
        # Retrieve product URLs from session if available
        product_urls = session.get('last_product_urls', '')

    shared_link = session.get('last_shared_link', '')
    presentation_title = session.get('last_presentation_title', '')
    selected_template = session.get('last_selected_template', '')
    selected_layout = session.get('last_selected_layout', '')
    add_to_catalog = session.get('last_add_to_catalog', False)
    
                               
    # Pass templates to the template context
    return render_template('index.html', 
                           product_urls=product_urls,
                           shared_link=shared_link,
                           presentation_title=presentation_title,
                           selected_template=selected_template,
                           selected_layout=selected_layout,
                           add_to_catalog=add_to_catalog)

@app.route('/login')
def login():
    # Skip authentication check if already logged in via session
    if session.get('authenticated'):
        return redirect(url_for('index'))
    
    # Show login prompt¨
    auth_url = auth.get_auth_url()
    return render_template('login.html', auth_url=auth_url)


@app.route('/callback')
def callback():
    code = request.args.get('code')
    if not code:
        flash('Missing authorization code.', 'error')
        return redirect(url_for('login'))
    # Clear session to avoid stale data
    session.clear()

    # Step 1: Exchange code for token
    token_result = auth.exchange_code_for_token(code)
    if not token_result:
        flash('Token exchange failed.', 'error')
        return redirect(url_for('login'))

    # Step 2: Fetch user info
    user_info = auth.get_user_info()
    user_id = user_info.get('id') or user_info.get('userPrincipalName') or 'unknown_user'
    user_name = user_info.get('displayName') or user_info.get('userPrincipalName') or 'Unknown'

    # Step 3: Store session + token
    session.clear()
    session['authenticated'] = True
    session['user_id'] = user_id
    session['user_name'] = user_name
    auth.save_token_cache_to_session(session, user_id)

    print(f"[DEBUG] Login complete for user {user_id} ({user_name})")
    return redirect(url_for('index'))


# Add a context processor to inject user_name into all templates
def get_user_name():
    return session.get('user_name', None)

@app.context_processor
def inject_user_name():
    return dict(user_name=get_user_name())

@app.route('/generate', methods=['POST'])
@login_required
def generate_presentation():
    # Define available_templates early so it's in scope for error rendering
    template_dir = os.path.join(current_app.root_path, "templates_data")
    available_templates = []
    if os.path.exists(template_dir):
        available_templates = sorted([
            f.replace('.json', '')
            for f in os.listdir(template_dir)
            if f.endswith('.json') and os.path.exists(os.path.join(template_dir, f.replace('.json', '.pptx')))
        ])

    try:
        # Get form data
        shared_link = request.form.get('shared_link', '').strip()
        presentation_title = request.form.get('presentation_title', '').strip()
        product_urls = request.form.get('product_urls', '').strip()
        template_name = request.form.get('template_name', '')
        layout_name = request.form.get('layout_name', '') # <-- Get selected layout name
        add_to_catalog = request.form.get('add_to_catalog') == 'on'  # Checkbox value
        
        # Save form data to session for error recovery
        session['last_product_urls'] = product_urls
        session['last_shared_link'] = shared_link
        session['last_presentation_title'] = presentation_title
        session['last_selected_template'] = template_name
        session['last_selected_layout'] = layout_name
        session['last_add_to_catalog'] = add_to_catalog

        if not shared_link or not presentation_title or not product_urls or not template_name or not layout_name: # Added layout_name check
            flash('Please provide shared link, title, product URLs, select a template, and select a layout', 'error')
            # Re-render with existing values if possible
            # available_templates is already defined above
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

        # Always load the token cache from the session before using ppt_handler/auth
        user_id = session.get('user_id')
        if user_id:
            auth.load_token_cache_from_session(session, user_id)
        if not ppt_handler.ensure_authenticated(session):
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
            # NOTE: append_product_data_to_ppt now returns (bool, Optional[str], Optional[str], Optional[List[Dict]])
            # success, status_msg, local_save_path, catalog_products
            success, status_msg, local_save_path, catalog_products = ppt_handler.append_product_data_to_ppt(
                sharing_url=shared_link,
                template_config=template_config_dict, # Pass the loaded config dict
                product_data=fetched_products,
                presentation_title=presentation_title,
                selected_layout_name=layout_name # <-- Pass selected layout name
            )
        except Exception as proc_e:
             current_app.logger.error(f"Error during direct processing or SharePoint interaction: {proc_e}", exc_info=True)
             flash(f'Error processing template or updating SharePoint: {proc_e}', 'error')
             return render_template('index.html',
                                   product_urls=session.get('last_product_urls', ''),
                                   shared_link=session.get('last_shared_link', ''),
                                   presentation_title=session.get('last_presentation_title', ''),
                                   available_templates=available_templates,
                                   selected_template=session.get('last_selected_template', ''),
                                   selected_layout=session.get('last_selected_layout', ''),
                                   add_to_catalog=session.get('last_add_to_catalog', False))
        except Exception as e:
            current_app.logger.error(f"Unexpected error during presentation generation: {e}", exc_info=True)
            flash(f'Unexpected error generating presentation: {e}', 'error')
            return render_template('index.html',
                                   product_urls=session.get('last_product_urls', ''),
                                   shared_link=session.get('last_shared_link', ''),
                                   presentation_title=session.get('last_presentation_title', ''),
                                   available_templates=available_templates,
                                   selected_template=session.get('last_selected_template', ''),
                                   selected_layout=session.get('last_selected_layout', ''),
                                   add_to_catalog=session.get('last_add_to_catalog', False))

        # --- Handle Result ---
        if success:
            # Clear last saved state on success
            session.pop('last_product_urls', None)
            session.pop('last_shared_link', None)
            session.pop('last_presentation_title', None)
            session.pop('last_selected_template', None)
            session.pop('last_selected_layout', None)
            session.pop('last_add_to_catalog', None)

            if add_to_catalog and catalog_products:
                # Create new catalog with these products
                try:
                    catalog_created = create_catalog_from_products(presentation_title, catalog_products)
                    if catalog_created:
                        flash('Presentation updated and catalog created successfully!', 'success')
                    else:
                        flash('Presentation updated, but catalog creation failed', 'error')
                except Exception as e:
                    flash(f'Error creating catalog: {str(e)}', 'error')
            else:
                flash('Presentation updated successfully!', 'success')
            return redirect(url_for('index'))  # Add redirect here - Ensures redirect to index page even if catalog creation fails
        # --- Handle Lock Scenario ---
        elif not success and status_msg == "locked" and local_save_path:
            # Extract just the filename for the download link
            locked_filename = os.path.basename(local_save_path)
            flash(f'Presentation generated but upload failed: File is locked. Please close the file on OneDrive/SharePoint and download the generated version below to upload manually.', 'error')
            # Re-render index, passing the filename for the download link
            # We still use the session data to repopulate the form
            return render_template('index.html',
                                   product_urls=session.get('last_product_urls', ''),
                                   shared_link=session.get('last_shared_link', ''),
                                   presentation_title=session.get('last_presentation_title', ''),
                                   available_templates=available_templates, # Need to fetch these again
                                   selected_template=session.get('last_selected_template', ''),
                                   selected_layout=session.get('last_selected_layout', ''),
                                   add_to_catalog=session.get('last_add_to_catalog', False),
                                   locked_download_filename=locked_filename) # Pass filename for download link
        # --- Handle Other Failures ---
        else:
            flash(status_msg or 'Failed to update presentation', 'error')
            # Re-render using session data
            return render_template('index.html',
                                   product_urls=session.get('last_product_urls', ''),
                                   shared_link=session.get('last_shared_link', ''),
                                   presentation_title=session.get('last_presentation_title', ''),
                                   available_templates=available_templates, # Need to fetch these again
                                   selected_template=session.get('last_selected_template', ''),
                                   selected_layout=session.get('last_selected_layout', ''),
                                   add_to_catalog=session.get('last_add_to_catalog', False))

    except Exception as e:
        flash(f'Error generating presentation: {str(e)}', 'error')
        return render_template('index.html', shared_link=shared_link, 
                            presentation_title=presentation_title, 
                            product_urls=product_urls)

@app.route("/api/generate", methods=["POST"])
@login_required 
def api_generate_presentation():
    """
    JSON-based API for PowerPoint generation using product IDs.
    """
    try:
        # --- STEP 1: Parse request JSON safely ---
        data = request.get_json(force=True)
        if not data:
            return jsonify({
                "status": "error",
                "message": "Invalid or empty JSON body. Use Content-Type: application/json."
            }), 400

        # --- STEP 2: Extract fields ---
        shared_link = (data.get("shared_link") or "").strip()
        presentation_title = (data.get("presentation_title") or "").strip()
        template_name = (data.get("template_name") or "").strip()
        layout_name = (data.get("layout_name") or "").strip()
        product_ids = data.get("product_ids") or []
        add_to_catalog = bool(data.get("add_to_catalog", False))

        # --- STEP 3: Validate required inputs ---
        missing = [k for k, v in {
            "shared_link": shared_link,
            "presentation_title": presentation_title,
            "template_name": template_name,
            "layout_name": layout_name,
            "product_ids": product_ids
        }.items() if not v]
        if missing:
            return jsonify({
                "status": "error",
                "message": f"Missing required fields: {', '.join(missing)}"
            }), 400

        # --- STEP 4: Load template configuration ---
        config_path = os.path.join(current_app.root_path, "templates_data", f"{template_name}.json")
        if not os.path.exists(config_path):
            return jsonify({
                "status": "error",
                "message": f"Template configuration '{template_name}.json' not found."
            }), 404

        with open(config_path, "r", encoding="utf-8") as f:
            template_config_dict = json.load(f)



        # --- STEP 6: Fetch and parse product data ---
        fetched_products = []
        for pid in product_ids:
            try:
                product_api_data = fetch_product_data(pid)
                if not product_api_data:
                    current_app.logger.warning(f"No data returned for product ID: {pid}")
                    continue
                product = ProductModel.from_api_data(product_api_data)
                fetched_products.append(product)
            except ValueError as ve:
                current_app.logger.warning(f"Validation error for {pid}: {ve}")
            except Exception as e:
                current_app.logger.warning(f"Error fetching/parsing {pid}: {e}")

        if not fetched_products:
            return jsonify({
                "status": "error",
                "message": "No valid product data found for provided IDs."
            }), 400

        # --- STEP 7: Generate PPT and upload ---
        success, status_msg, local_save_path, catalog_products = ppt_handler.append_product_data_to_ppt(
            sharing_url=shared_link,
            template_config=template_config_dict,
            product_data=fetched_products,
            presentation_title=presentation_title,
            selected_layout_name=layout_name
        )

        if not success:
            if status_msg == "locked" and local_save_path:
                locked_filename = os.path.basename(local_save_path)
                return jsonify({
                    "status": "locked",
                    "message": "The target file is locked on SharePoint. Manual upload required.",
                    "locked_download_filename": locked_filename
                }), 423
            return jsonify({
                "status": "error",
                "message": status_msg or "Failed to update presentation."
            }), 500

        # --- STEP 8: Create catalog (optional) ---
        catalog_created = False
        if add_to_catalog and catalog_products:
            try:
                catalog_created = create_catalog_from_products(presentation_title, catalog_products)
            except Exception as e:
                current_app.logger.error(f"Error creating catalog: {e}")

        # --- STEP 9: Return success JSON ---
        return jsonify({
            "status": "success",
            "message": f"Presentation generated successfully with {len(fetched_products)} products.",
            "file_path": local_save_path,
            "catalog_created": catalog_created
        }), 200

    except Exception as e:
        current_app.logger.error(f"/api/generate failed: {e}", exc_info=True)
        return jsonify({
            "status": "error",
            "message": f"Unexpected server error: {str(e)}"
        }), 500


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
    
@app.route("/api/templates", methods=["GET"])
@login_required
def api_templates():
    """
    Public endpoint to fetch template and layout info for dropdowns.
    """
    try:
        template_dir = os.path.join(current_app.root_path, "templates_data")
        templates_data = {}

        if not os.path.exists(template_dir):
            return jsonify({"status": "error", "message": "templates_data folder not found"}), 404

        for file_name in os.listdir(template_dir):
            if file_name.endswith(".json"):
                template_name = file_name.replace(".json", "")
                json_path = os.path.join(template_dir, file_name)
                try:
                    with open(json_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    # Extract layout names cleanly
                    layouts = [layout.get("name") for layout in data.get("layouts", []) if isinstance(layout, dict)]
                    templates_data[template_name] = {
                        "layouts": layouts
                    }
                except Exception as e:
                    current_app.logger.error(f"Error reading template {file_name}: {e}")
                    templates_data[template_name] = {"name": template_name, "layouts": []}

        return jsonify({
            "templates": templates_data,
            "count": len(templates_data),
            "status": "success"
        }), 200

    except Exception as e:
        current_app.logger.error(f"/api/templates failed: {e}", exc_info=True)
        return jsonify({"status": "error", "message": str(e)}), 500
    
@app.route('/logout')
def logout():
    user_id = session.get('user_id')
    if user_id:
        session.pop(f'token_cache_{user_id}', None)
    # Redis session cleanup
    session.clear()
    #Logout successful, redirect to login
    flash('You have been logged out successfully.', 'success')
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
    Handles PPTX file upload, analyzes layouts/placeholders, generates preview images,
    and creates a TemplateConfig instance.

    This endpoint accepts a `.pptx` PowerPoint template, extracts its layouts and placeholders,
    generates preview images for each layout, and saves a corresponding JSON config.

    It auto-maps:
      - Placeholders like 'Picture1', 'Picture2', etc. to 'product.images[0]', 'product.images[1]', ...
      - Placeholders like 'Picture1.2', 'Picture2.4', etc. to 'product.images'
      
    Returns:
        flask.Response: JSON with template info and layout details on success,
                        or an error message and status code on failure.

    Request:
        POST with form-data containing a file field named 'template'.

    Example Response:
        {
            "template_name": "MyTemplate",
            "layouts": [
                {
                    "name": "Title Slide",
                    "product_count": 1,
                    "mappings": [...],
                    "placeholders": [...],
                    "required_placeholders": [],
                    "preview_url": "/static/temp_layouts/MyTemplate_layout_0.png"
                },
                ...
            ]
        }
    """

    import re

    def save_uploaded_file(file, template_name, template_dir):
        os.makedirs(template_dir, exist_ok=True)
        target_pptx_path = os.path.join(template_dir, f"{template_name}.pptx")
        file.save(target_pptx_path)
        return target_pptx_path

    def extract_placeholders(layout):
        results = []
        for ph_idx, ph in enumerate(layout.placeholders):
            results.append(PlaceholderInfo(
                index=ph_idx,
                ph_idx=ph.placeholder_format.idx,
                type=str(ph.placeholder_format.type),
                name=ph.name or f'placeholder_{ph.placeholder_format.idx}',
                shape_type=type(ph).__name__
            ).model_dump())
        return results

    def generate_preview_image(prs, layout, template_name, idx, temp_dir):
        img_path = os.path.join(temp_dir, f"{template_name}_layout_{idx}.png")
        slide = prs.slides.add_slide(layout)
        try:
            slide_width = prs.slide_width.inches
            slide_height = prs.slide_height.inches
            width_px = int(slide_width * 96)
            height_px = int(slide_height * 96)
            img = Image.new('RGB', (width_px, height_px), color='white')
            draw = ImageDraw.Draw(img)
            for shape in slide.shapes:
                if shape.has_text_frame:
                    left = int(shape.left.inches * 96)
                    top = int(shape.top.inches * 96)
                    width = int(shape.width.inches * 96)
                    height = int(shape.height.inches * 96)
                    draw.rectangle([left, top, left+width, top+height], outline='blue', width=2)
                    draw.text((left+5, top+5), shape.name or 'Text', fill='blue')
                elif shape.shape_type == 13:  # Picture placeholder
                    left = int(shape.left.inches * 96)
                    top = int(shape.top.inches * 96)
                    width = int(shape.width.inches * 96)
                    height = int(shape.height.inches * 96)
                    draw.rectangle([left, top, left+width, top+height], outline='green', width=2)
                    draw.text((left+5, top+5), 'Image', fill='green')
            img.save(img_path, 'PNG', quality=100)
        except Exception as e:
            current_app.logger.error(f"Error creating layout preview: {str(e)}")
            img = Image.new('RGB', (800, 600), color='lightgray')
            draw = ImageDraw.Draw(img)
            draw.text((50, 50), f"Layout {idx+1}", fill='black')
            img.save(img_path, 'PNG')
        return f"/static/temp_layouts/{template_name}_layout_{idx}.png"

    def infer_layout_mappings(placeholders):
        """
        Infers product count and mappings for a layout, based on placeholder names.
        Returns (inferred_product_count, inferred_mappings)
        """
        # Common mappings
        common_mappings = {
            "Title": {"data_source": "presentation_title", "applies": False},
            "name": {"data_source": "product.name", "applies": True},
            "Picture": {"data_source": "product.images[0]", "applies": True},
            "attributes": {"data_source": "product.attributes", "applies": True},
            "Table": {"data_source": "product.get_pricing_table_data()", "applies": True},
            "link": {"data_source": "product.URL", "applies": True},
            "woo_link": {"data_source": "product.woo_link", "applies": True},
        }
        # Automated Picture\d+\.\d+ mapping
        regex_picture_multi = re.compile(r"Picture\d+\.\d+")

        inferred_product_count = 0
        inferred_mappings = []
        processed_base_names = set()
        has_picture_multi = False

        for ph_info in placeholders:
            placeholder_name = ph_info['name']
            # PictureX.Y pattern (e.g., Picture1.2)
            if regex_picture_multi.fullmatch(placeholder_name):
                has_picture_multi = True
            # PictureX pattern (e.g., Picture1)
            match_pic_index = re.match(r"Picture(\d+)$", placeholder_name)
            if match_pic_index:
                base_name = "Picture"
                index = int(match_pic_index.group(1))
                inferred_product_count = max(inferred_product_count, index)
                if base_name in common_mappings and base_name not in processed_base_names:
                    mapping_info = common_mappings[base_name]
                    inferred_mappings.append(PlaceholderMapping(
                        placeholder_name_pattern=f"{base_name}\\d+",
                        data_source=mapping_info["data_source"],
                        mapping_type='expression',
                        applies_to_product_index=mapping_info["applies"],
                        is_required=False
                    ).model_dump())
                    processed_base_names.add(base_name)
            # Standard indexed pattern (e.g., name1)
            match = re.match(r"([a-zA-Z_]+)(\d+)$", placeholder_name)
            if match and not match_pic_index:
                base_name = match.group(1)
                index = int(match.group(2))
                inferred_product_count = max(inferred_product_count, index)
                if base_name in common_mappings and base_name not in processed_base_names:
                    mapping_info = common_mappings[base_name]
                    inferred_mappings.append(PlaceholderMapping(
                        placeholder_name_pattern=f"{base_name}\\d+",
                        data_source=mapping_info["data_source"],
                        mapping_type='expression',
                        applies_to_product_index=mapping_info["applies"],
                        is_required=False
                    ).model_dump())
                    processed_base_names.add(base_name)
            # Non-indexed (e.g., Title)
            elif placeholder_name in common_mappings and placeholder_name not in processed_base_names:
                mapping_info = common_mappings[placeholder_name]
                if not mapping_info["applies"]:
                    inferred_mappings.append(PlaceholderMapping(
                        placeholder_name_pattern=placeholder_name,
                        data_source=mapping_info["data_source"],
                        mapping_type='expression',
                        applies_to_product_index=mapping_info["applies"],
                        is_required=False
                    ).model_dump())
                    processed_base_names.add(placeholder_name)
        # Automated Picture\d+\.\d+ mapping
        if has_picture_multi:
            inferred_mappings.append(PlaceholderMapping(
                placeholder_name_pattern="Picture\\d+\\.\\d+",
                data_source="product.images",
                mapping_type='expression',
                applies_to_product_index=True,
                is_required=False
            ).model_dump())
        if inferred_product_count == 0 and len(placeholders) > 0:
            has_product_mapping = any(
                m['applies_to_product_index'] for m in inferred_mappings
            )
            if has_product_mapping:
                inferred_product_count = 1
        return inferred_product_count, inferred_mappings

    # --- Main logic starts here ---
    if 'template' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['template']
    if not file.filename.lower().endswith('.pptx'):
        return jsonify({'error': 'Only .pptx files are allowed'}), 400

    try:
        template_name = os.path.splitext(file.filename)[0]
        template_dir = os.path.join(current_app.root_path, "templates_data")
        target_pptx_path = save_uploaded_file(file, template_name, template_dir)
        prs = Presentation(target_pptx_path)
        temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
        os.makedirs(temp_dir, exist_ok=True)

        layouts = []
        for idx, layout in enumerate(prs.slide_layouts):
            placeholders = extract_placeholders(layout)
            preview_url = generate_preview_image(prs, layout, template_name, idx, temp_dir)
            inferred_product_count, inferred_mappings = infer_layout_mappings(placeholders)
            layouts.append(LayoutConfig(
                name=layout.name or f'layout_{len(layouts)+1}',
                product_count=inferred_product_count,
                mappings=inferred_mappings,
                placeholders=placeholders,
                required_placeholders=[],
                preview_url=preview_url
            ).model_dump())

        # Save template config as JSON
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
        current_app.logger.error(f"Error processing template: {str(e)}",exc_info=True)
        return jsonify({'error': f'Error processing PPT: {str(e)}'}), 500
    

def cleanup_temp_files(template_name):
    """
    Remove temporary layout preview images for a specific template.

    Args:
        template_name (str): The name of the template whose preview images should be deleted

    Returns:
        tuple: (deleted_count, error_count) - Number of files deleted and errors encountered
    """
    try:
        if not template_name:
            current_app.logger.warning("No template name provided for cleanup")
            return 0, 0

        temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
        deleted_count = 0
        error_count = 0

        if not os.path.exists(temp_dir):
            current_app.logger.warning(f"Temp directory does not exist: {temp_dir}")
            return 0, 0

        # Log available files for debug
        current_app.logger.debug(f"Scanning directory: {temp_dir}")
        for filename in os.listdir(temp_dir):
            current_app.logger.debug(f"Evaluating file: {filename}")
            if filename.startswith(f"{template_name}_layout_") and filename.endswith(".png"):
                file_path = os.path.join(temp_dir, filename)
                try:
                    os.remove(file_path)
                    deleted_count += 1
                    current_app.logger.info(f"Deleted preview image: {filename}")
                except Exception as e:
                    error_count += 1
                    current_app.logger.error(f"Error deleting preview image {filename}: {str(e)}")

        current_app.logger.info(f"Cleanup complete for '{template_name}': {deleted_count} deleted, {error_count} failed")
        return deleted_count, error_count

    except Exception as e:
        current_app.logger.error(f"Unexpected error in cleanup_temp_files(): {str(e)}")
        return 0, 1  # Always return a tuple!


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
    user_id = session.get('user_id')
    if user_id:
        auth.load_token_cache_from_session(session, user_id)
    onedrive_folder_link = os.getenv("ONEDRIVE_BACKUP_FOLDER")
    # Grab files that match the pattern all_products_YYYYmmdd_HHMM.json
    history_files = ppt_handler.List_files_in_onedrive(onedrive_folder_link)
    return jsonify({"history_files": history_files})

# NEW: Route to load a specific history file for preview or full load
@app.route('/products/load-history', methods=['GET'])
@login_required
def load_history_file():
    user_id = session.get('user_id')
    if user_id:
        auth.load_token_cache_from_session(session, user_id)
    file_name = request.args.get('file')
    onedrive_folder_link = os.getenv("ONEDRIVE_BACKUP_FOLDER")
    data = ppt_handler.get_file_content_from_onedrive(onedrive_folder_link,file_name)

    # Return full data as JSON
    return jsonify(data)

@app.route('/products/compare', methods=['GET'])
@login_required
def compare_product_versions():
    """
    Compare two product versions and return added, removed, and changed products (with details).
    Query params: versionA, versionB (use '' for current version)
    Returns: {added: [...], removed: [...], changed: [...]}
    """
    versionA = request.args.get('versionA', '')
    versionB = request.args.get('versionB', '')
    
    def load_products(version):
        if version:
            fname = f"all_products_{version}.json"
        else:
            fname = "all_products.json"
        fpath = os.path.join(current_app.root_path, "Test", fname)
        if not os.path.exists(fpath):
            return {}
        with open(fpath, encoding='utf-8') as f:
            return json.load(f)
    
    productsA = load_products(versionA)
    productsB = load_products(versionB)
    
    setA = set(productsA.keys())
    setB = set(productsB.keys())
    
    added_ids = list(setB - setA)
    removed_ids = list(setA - setB)
    changed_ids = [pid for pid in setA & setB if productsA[pid] != productsB[pid]]
    
    # Return full product details for each category
    added = [productsB[pid] for pid in added_ids]
    removed = [productsA[pid] for pid in removed_ids]
    changed = [productsB[pid] for pid in changed_ids]
    
    return jsonify({
        "added": added,
        "removed": removed,
        "changed": changed
    })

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
        auth.load_token_cache_from_session(session, user_id=session.get('user_id'))
        ppt_handler.upload_file_to_onedrive(deleted_report_path, onedrive_folder_link)

    # Return the structured JSON response
    return jsonify(final_deleted_data), 200



def cleanup_temp_files(template_name):
    """
    Remove temporary layout preview images for a specific template.
    
    Args:
        template_name (str): The name of the template whose preview images should be deleted
        
    Returns:
        tuple: (deleted_count, error_count) - Number of files deleted and errors encountered
    """
    if not template_name:
        current_app.logger.warning("No template name provided for cleanup")
        return 0, 0
        
    temp_dir = os.path.join(current_app.root_path, "static", "temp_layouts")
    deleted_count = 0
    error_count = 0
    
    if not os.path.exists(temp_dir):
        current_app.logger.warning(f"Temp directory does not exist: {temp_dir}")
        return 0, 0
        
    for filename in os.listdir(temp_dir):
        if filename.startswith(f"{template_name}_layout_") and filename.endswith(".png"):
            file_path = os.path.join(temp_dir, filename)
            try:
                os.remove(file_path)
                deleted_count += 1
                current_app.logger.info(f"Deleted preview image: {filename}")
            except Exception as e:
                error_count += 1
                current_app.logger.error(f"Error deleting preview image {filename}: {str(e)}")
                
    current_app.logger.info(f"Cleanup for template '{template_name}': {deleted_count} files deleted, {error_count} errors")
    return deleted_count, error_count

    
@app.route('/templates/delete/<template_name>', methods=['DELETE'])
@login_required
def delete_template(template_name):
    """Delete template configuration (.json), associated .pptx file, and related .png files."""
    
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
    
    # Attempt to clean up jpg/PNG files
    try:
        deleted_count, error_count = cleanup_temp_files(template_name)
        if deleted_count > 0:
            deleted_files.append(f"PNG files associated with {template_name}")
        if error_count > 0:
            errors.append(f"Error cleaning up some PNG files for {template_name}")
    except FileNotFoundError:
        # If the directory doesn't exist, it's okay, just log it
        current_app.logger.info(f"Temporary directory for {template_name} does not exist.")
    except Exception as e:
        errors.append(f"Error cleaning up temporary files: {str(e)}")

    # Return appropriate response based on success or errors
    if errors:
        # Return error if deletion failed for JSON or encountered issues with PPTX or PNG files
        return jsonify({'error': '; '.join(errors), 'deleted': deleted_files}), 500
    elif not deleted_files:
         # If neither file existed
         return jsonify({'error': f"Template '{template_name}' not found."}), 404
    else:
        # Return success if at least the JSON was deleted without critical errors
        return jsonify({'message': f"Deleted: {', '.join(deleted_files)}"}), 200

# --- New Download Route for Locked Files ---
@app.route('/download_generated/<path:filename>')
@login_required
def download_generated_file(filename):
    """Provides download for locally saved files when upload was locked."""
    # Construct the directory path relative to the app root
    directory = os.path.join(current_app.root_path, 'temp_generated_files')
    try:
        # Use send_from_directory for security
        return send_from_directory(directory, filename, as_attachment=True)
    except FileNotFoundError:
        flash(f"Error: Could not find the generated file '{filename}' for download.", "error")
        return redirect(url_for('index'))
    except Exception as e:
        current_app.logger.error(f"Error sending file {filename}: {e}")
        flash("An unexpected error occurred while trying to download the file.", "error")
        return redirect(url_for('index'))

# --- New API Route to Get PPTX File Name from Shared Link ---
@app.route('/api/get-ppt-filename', methods=['POST'])
def get_ppt_filename():
    auth_header = request.headers.get("Authorization", "")
    if not session.get('authenticated') and not auth_header.startswith("Bearer "):
        return jsonify({'error': 'User not authenticated'}), 401

    data = request.get_json()
    shared_link = data.get('shared_link')
    if not shared_link:
        return jsonify({'error': 'Missing shared_link'}), 400

    # Assume you have a handler object, or instantiate it as needed
    auth.load_token_cache_from_session(session, user_id=session.get('user_id'))
    file_name = ppt_handler.get_ppt_filename_from_share_link(shared_link)
    if file_name:
        return jsonify({'name': file_name})
    else:
        return jsonify({'error': 'Could not retrieve file name'}), 500
