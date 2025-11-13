# pmt_main.py

from flask import Blueprint, request, jsonify, current_app, session
from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler
from Base import fetch_product_data
from template_models import TemplateConfig
from product_model import ProductModel
from ppt_utils import fix_image_url
import os, json
from datetime import datetime
from typing import List
from dotenv import load_dotenv

load_dotenv()

# -------------------------------------------------
# BLUEPRINT SETUP
# -------------------------------------------------
pmt_api = Blueprint("pmt_api", __name__)

# -------------------------------------------------
# GRAPH AUTH & PPT HANDLER
# -------------------------------------------------
site_url = os.getenv("SITE_URL", "http://localhost:5000")

auth = GraphAuthenticator(redirect_uri=f"{site_url}/callback")
ppt_handler = GraphPowerPointHandler(auth)

# -------------------------------------------------
# UTILITY – Catalog Creator
# -------------------------------------------------
def create_catalog_from_products(catalog_name, products):
    """Create or update catalog entries stored in Test/catalogs.json."""
    try:
        catalogs_file = os.path.join(current_app.root_path, "Test", "catalogs.json")
        os.makedirs(os.path.dirname(catalogs_file), exist_ok=True)

        catalogs = {}
        if os.path.exists(catalogs_file):
            with open(catalogs_file, "r", encoding="utf-8") as f:
                catalogs = json.load(f)

        new_id = f"catalog_{len(catalogs) + 1}"

        catalogs[new_id] = {
            "id": new_id,
            "name": catalog_name,
            "description": f"Created via PMT API on {datetime.now().strftime('%Y-%m-%d')}",
            "products": products,
            "created_at": datetime.now().isoformat(),
        }

        with open(catalogs_file, "w", encoding="utf-8") as f:
            json.dump(catalogs, f, indent=4)

        return True

    except Exception as e:
        current_app.logger.error(f"Error saving catalog: {e}")
        return False

# -------------------------------------------------
# API – FETCH TEMPLATES
# -------------------------------------------------
@pmt_api.route("/api/templates", methods=["GET"])
def api_templates():
    """Returns template list + layouts for PMT dropdown."""
    try:
        template_dir = os.path.join(current_app.root_path, "templates_data")
        if not os.path.exists(template_dir):
            return jsonify({"templates": {}, "status": "error"}), 404

        templates = {}

        for file in os.listdir(template_dir):
            if file.endswith(".json"):
                name = file.replace(".json", "")
                with open(os.path.join(template_dir, file), "r", encoding="utf-8") as f:
                    config = json.load(f)
                layout_names = [layout.get("name") for layout in config.get("layouts", [])]
                templates[name] = {"layouts": layout_names}

        return jsonify({
            "count": len(templates),
            "templates": templates,
            "status": "success"
        })

    except Exception as e:
        current_app.logger.error(f"Error loading templates: {e}")
        return jsonify({
            "status": "error",
            "message": str(e)
        }), 500

# -------------------------------------------------
# API – POWERPOINT GENERATION
# -------------------------------------------------
@pmt_api.route("/api/generate", methods=["POST"])
def api_generate_ppt():
    """Generate PPT using PMT tool via JSON payload."""
    try:
        data = request.get_json(force=True)

        shared_link = data.get("shared_link")
        template_name = data.get("template_name")
        layout_name = data.get("layout_name")
        presentation_title = data.get("presentation_title", "Untitled Presentation")
        product_ids = data.get("product_ids", [])

        # ---------------------------------------
        # Validate required fields
        # ---------------------------------------
        if not all([shared_link, template_name, layout_name, product_ids]):
            return jsonify({
                "status": "error",
                "message": "Missing required fields: shared_link, template_name, layout_name, product_ids"
            }), 400

        # ---------------------------------------
        # Load template config
        # ---------------------------------------
        config_path = os.path.join(current_app.root_path, "templates_data", f"{template_name}.json")
        if not os.path.exists(config_path):
            return jsonify({"status": "error", "message": "Template not found"}), 404

        with open(config_path, "r", encoding="utf-8") as f:
            template_config_dict = json.load(f)

        # ---------------------------------------
        # Fetch product data
        # ---------------------------------------
        fetched_products: List[ProductModel] = []

        for pid in product_ids:
            try:
                api_data = fetch_product_data(pid)
                if not api_data:
                    current_app.logger.warning(f"No product data for {pid}")
                    continue

                product = ProductModel.from_api_data(api_data)
                fetched_products.append(product)

            except Exception as e:
                current_app.logger.warning(f"Error processing product {pid}: {e}")

        if not fetched_products:
            return jsonify({
                "status": "error",
                "message": "No valid product data fetched."
            }), 400

      
        # ---------------------------------------
        # PROCESS PPT (DOWNLOAD → MODIFY → UPLOAD)
        # ---------------------------------------
        success, status_msg, local_save_path, catalog_products = ppt_handler.append_product_data_to_ppt(
            sharing_url=shared_link,
            template_config=template_config_dict,
            product_data=fetched_products,
            presentation_title=presentation_title,
            selected_layout_name=layout_name,
            use_app=True
        )

        if not success:
            return jsonify({
                "status": "error",
                "message": status_msg or "PPT generation failed",
                "local_file": local_save_path  # Useful for debugging "locked file"
            }), 500

        
        # OPTIONAL: Save Catalog Locally
        # ---------------------------------------
        if catalog_products:
            create_catalog_from_products(presentation_title, catalog_products)

        return jsonify({
            "status": "success",
            "message": "Presentation updated successfully",
            "catalog_created": bool(catalog_products)
        })

    except Exception as e:
        current_app.logger.error(f"Error in generate API: {e}", exc_info=True)
        return jsonify({
            "status": "error",
            "message": str(e)
        }), 500
