import json
import os
import logging # Import logging
from typing import Dict, List, Any, Optional
from template_models import TemplateConfig, LayoutConfig, PlaceholderMapping
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
from pptx.slide import Slide # Import Slide for type hinting
# Import BaseShape for type hinting placeholders instead of Placeholder
from pptx.shapes.base import BaseShape
import re # Import re for expression parsing
import requests # For image download
from io import BytesIO # For image download
from pptx.enum.shapes import PP_PLACEHOLDER_TYPE
from product_model import ProductModel
# Import fetch_product_data from Base
from Base import fetch_product_data
from ppt_utils import fix_image_url, create_catalog_product_data, get_best_quality_url # Keep fix_image_url, import create_catalog_product_data
# Table function will be moved into this class
from template_analyzer import analyze_template_layouts # Use the analyzer

# --- Basic Logging Setup ---
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)
# Set higher level for noisy libraries if needed, e.g.:
# logging.getLogger("pptx").setLevel(logging.WARNING)

class TemplateProcessor:
    """
    Handles loading, validating, and processing PowerPoint templates based on
    a JSON configuration file or a pre-loaded dictionary.
    """
    def __init__(self, config_path: Optional[str] = None, template_config_dict: Optional[Dict[str, Any]] = None):
        """
        Initializes the TemplateProcessor by loading the template configuration
        from either a file path or a dictionary.

        Args:
            config_path: Path to the JSON configuration file for the template.
            template_config_dict: A dictionary containing the template configuration.

        Raises:
            ValueError: If neither or both config_path and template_config_dict are provided,
                        or if loading/validation fails.
        """
        if not config_path and not template_config_dict:
            raise ValueError("Either config_path or template_config_dict must be provided.")
        if config_path and template_config_dict:
            raise ValueError("Provide either config_path or template_config_dict, not both.")

        self.config_path = config_path # Store path if provided
        self.config: Optional[Dict[str, Any]] = None
        self.template_name: Optional[str] = None
        self.layouts: Dict[str, Dict[str, Any]] = {}
        self.pptx_path: Optional[str] = None # Path to the actual .pptx file

        config_data = None
        source_description = "" # For error messages

        if config_path:
            source_description = f"from path '{config_path}'"
            if not os.path.exists(config_path):
                raise ValueError(f"Configuration file not found at {config_path}")
            try:
                with open(config_path, 'r') as f:
                    config_data = json.load(f)
            except json.JSONDecodeError as e:
                raise ValueError(f"Error decoding JSON {source_description}: {e}")
            except Exception as e:
                 raise ValueError(f"Error reading file {source_description}: {e}")
        else: # Must be template_config_dict
            source_description = "from provided dictionary"
            config_data = template_config_dict

        if not self._load_config(config_data, source_description):
            raise ValueError(f"Failed to load or validate template configuration {source_description}")

        # --- Derive pptx path ---
        # Try getting path from config first (if it exists)
        config_pptx_path = self.config.get('file_path') if self.config else None

        if config_pptx_path and os.path.exists(config_pptx_path):
             self.pptx_path = config_pptx_path
             logger.info(f"Using PPTX path from config: {self.pptx_path}")
        elif self.config_path:
             # Fallback: Derive from config_path if provided and config doesn't specify path
             base_dir = os.path.dirname(self.config_path)
             base_name = os.path.splitext(os.path.basename(self.config_path))[0]
             potential_pptx_path = os.path.join(base_dir, f"{base_name}.pptx")
             if os.path.exists(potential_pptx_path):
                 self.pptx_path = potential_pptx_path
                 logger.info(f"Derived PPTX path from config path: {self.pptx_path}")
             else:
                  logger.warning(f"Corresponding PPTX file not found at {potential_pptx_path} (derived from config path). Generation might fail if needed.")
        else:
             # Cannot derive path if only dict was given and it lacks 'file_path'
             logger.warning(f"PPTX file path not specified in config dictionary and no config_path provided. Standalone generation will fail.")


    def _load_config(self, config_data: Dict[str, Any], source_desc: str) -> bool:
        """
        Validates the configuration data using Pydantic models.
        Sets default mappings and product_count for product layouts if not specified.

        Args:
            config_data: The dictionary containing the configuration data.
            source_desc: Description of the config source (for error messages).

        Returns:
            bool: True if validation is successful. Raises ValueError on failure.
        """
        try:
            # Validate using Pydantic model
            template_config = TemplateConfig(**config_data)
            self.config = template_config.model_dump()
            self.template_name = template_config.template_name

            # Default mappings for product placeholders
            DEFAULT_MAPPINGS = [
                PlaceholderMapping(
                    placeholder_name_pattern="Title",
                    data_source="presentation_title"
                ),
                PlaceholderMapping(
                    placeholder_name_pattern="name",
                    data_source="product.name",
                    applies_to_product_index=True
                ),
                PlaceholderMapping(
                    placeholder_name_pattern="Picture(\\d+)\\.(\\d+)", # Updated pattern
                    data_source="product.images", # Changed data source
                    applies_to_product_index=True
                ),
                PlaceholderMapping(
                    placeholder_name_pattern="attributes",
                    data_source="product.attributes",
                    applies_to_product_index=True
                ),
                PlaceholderMapping(
                    placeholder_name_pattern="Table",
                    data_source="product.get_pricing_table_data()",
                    applies_to_product_index=True
                ),
                PlaceholderMapping(
                    placeholder_name_pattern="link",
                    data_source="product.URL",
                    applies_to_product_index=True
                )
            ]

            # Process layouts
            for layout in template_config.layouts:
                layout_name = layout.name
                layout_config = layout.model_dump()
                
                # Set default product_count based on layout name if not specified
                if layout.product_count == 0 and "Product" in layout_name:
                    try:
                        # Extract number from layout name (e.g. "4Product" -> 4)
                        count = int(''.join(filter(str.isdigit, layout_name)))
                        layout_config["product_count"] = count
                        logger.info(f"Set default product_count={count} for layout '{layout_name}'")
                    except ValueError: # Be specific about the exception
                        layout_config["product_count"] = 0
                        logger.warning(f"Could not determine product_count for layout '{layout_name}'. Defaulting to 0.")

                # Set default mappings for product layouts if not specified
                if not layout.mappings and "Product" in layout_name:
                    layout_config["mappings"] = [m.model_dump() for m in DEFAULT_MAPPINGS]
                    logger.info(f"Set default mappings for product layout '{layout_name}'")

                self.layouts[layout_name] = layout_config

            logger.info(f"Successfully loaded configuration for template '{self.template_name}' with {len(self.layouts)} layouts.")
            return True

        except json.JSONDecodeError as e:
            logger.error(f"Error decoding JSON {source_desc}: {e}")
            raise ValueError(f"Error decoding JSON {source_desc}: {e}") from e
        except ValueError as e: # Catch Pydantic validation errors
            logger.error(f"Invalid configuration {source_desc}: {e}")
            raise ValueError(f"Invalid configuration {source_desc}: {e}") from e
        except Exception as e:
            logger.error(f"An unexpected error occurred loading config {source_desc}: {e}")
            raise ValueError(f"An unexpected error occurred loading config {source_desc}: {e}") from e

    # --- Method for Direct Population ---
    def populate_presentation_direct(self,
                                     target_prs: Presentation,
                                     product_data: List[ProductModel],
                                     presentation_title: Optional[str] = None,
                                     selected_layout_name: Optional[str] = None): # <-- Add selected layout name
        """
        Adds slides directly to an existing Presentation object based on the
        loaded template configuration, provided product data, and a specific layout name.

        Args:
            target_prs: The pptx.Presentation object to add slides to.
            product_data: List of ProductModel objects to populate slides with.
            presentation_title: Optional title for the presentation/slides.

        Raises:
            ValueError: If the selected layout is invalid, not found, or slides cannot be added.
            Exception: Propagates exceptions during processing.

        Returns:
            List[Dict[str, Any]]: A list of dictionaries, each representing a product
                                  suitable for catalog creation. Returns an empty list
                                  if no products are processed or on error before processing.
        """
        logger.info(f"Starting direct population for template '{self.template_name}' onto existing presentation using layout '{selected_layout_name}'.")
        catalog_products: List[Dict[str, Any]] = [] # Initialize list to store catalog data

        if not selected_layout_name:
            raise ValueError("A specific layout name must be selected for population.")

        # --- Get Configuration for the Selected Layout ---
        layout_config = self.get_layout_config(selected_layout_name)
        if not layout_config:
            raise ValueError(f"Configuration for selected layout '{selected_layout_name}' not found in template '{self.template_name}'.")

        products_per_slide = layout_config.get('product_count', 0)
        if products_per_slide <= 0:
             raise ValueError(f"Selected layout '{selected_layout_name}' is not configured for products (product_count is {products_per_slide}).")
        logger.info(f"Using selected layout '{selected_layout_name}' from config ({products_per_slide} products per slide).")

        # --- Add Slides and Populate ---
        num_products = len(product_data)
        product_idx = 0
        while product_idx < num_products:
            # --- Find and Add Slide using the Selected Layout from Target Presentation ---
            slide_layout = None
            logger.debug(f"  Attempting to find layout '{selected_layout_name}' in target presentation...")
            try:
                # Use the *exact* selected layout name
                slide_layout = target_prs.slide_layouts.get_by_name(selected_layout_name)
                logger.debug(f"  Found layout by name: '{selected_layout_name}'")
            except KeyError:
                # If the exact layout isn't found in the target, raise an error. No fallback.
                logger.error(f"Selected layout '{selected_layout_name}' not found in the target SharePoint presentation.")
                raise ValueError(f"Selected layout '{selected_layout_name}' not found in the target SharePoint presentation.")

            # Add the slide using the found layout
            try:
                slide = target_prs.slides.add_slide(slide_layout)
                logger.info(f"  Added slide {len(target_prs.slides)} using layout '{selected_layout_name}'.")
            except Exception as e:
                 logger.error(f"Failed to add slide using layout '{selected_layout_name}': {e}")
                 raise ValueError(f"Failed to add slide using layout '{selected_layout_name}': {e}") from e

            # --- Populate Placeholders on the Newly Added Slide ---
            processed_indices_for_slide = set() # Track processed indices for this slide

            # Handle title placeholder (if applicable for the used layout)
            try:
                title_placeholder = slide.shapes.title # Common attribute for title placeholder
                if title_placeholder and presentation_title:
                    title_placeholder.text = presentation_title
                    logger.debug(f"  Populated title placeholder with: '{presentation_title}'")
            except AttributeError:
                     logger.debug(f"  Layout '{selected_layout_name}' might not have a standard title placeholder.")
            except Exception as title_e:
                 logger.warning(f"  Error setting title placeholder: {title_e}")


            # Determine products for this slide
            products_on_this_slide = product_data[product_idx : product_idx + products_per_slide]

            # Get mappings and placeholder info from the selected layout's config
            layout_mappings = layout_config.get("mappings", [])
            layout_placeholders_config = layout_config.get("placeholders", [])

            # Map slide placeholders by their placeholder index (ph_idx) - crucial for finding correct shape
            slide_placeholders_map_by_idx = {ph.placeholder_format.idx: ph for ph in slide.placeholders if hasattr(ph, 'placeholder_format')}
            logger.debug(f"  Mapped {len(slide_placeholders_map_by_idx)} placeholders on added slide by ph_idx.")

            # --- Populate Product Placeholders ---
            for ph_config in layout_placeholders_config:
                ph_name = ph_config.get("name")
                ph_idx = ph_config.get("ph_idx") # Use index from config
                ph_type_str_config = ph_config.get("type") # Type from config

                if not ph_name or ph_idx is None or ph_type_str_config == "TITLE": # Skip title and invalid
                    continue

                # --- Parse placeholder name for product and image index ---
                product_index_on_slide = -1
                image_index_in_name = -1 # 1-based index from name like Picture1.2
                base_name = ph_name # Default base name

                # Try matching PictureX.Y format first
                picture_match = re.match(r"Picture(\d+)\.(\d+)$", ph_name)
                if picture_match:
                    prod_num_str, img_num_str = picture_match.groups()
                    item_num = int(prod_num_str) # Product number (1-based)
                    image_index_in_name = int(img_num_str) # Image number (1-based)
                    product_index_on_slide = item_num - 1 # 0-based product index
                    base_name = "Picture" # Set base name for mapping lookup
                else:
                    # Try matching old PictureX format
                    picture_match = re.match(r"Picture(\d+)$", ph_name)
                    if picture_match:
                        prod_num_str = picture_match.group(1)
                        item_num = int(prod_num_str) # Product number (1-based)
                        image_index_in_name = 1 # Default to first image
                        product_index_on_slide = item_num - 1 # 0-based product index
                        base_name = "Picture" # Set base name for mapping lookup
                    else:
                        # Fallback to original NameX format for other placeholders
                        name_match = re.match(r"([a-zA-Z_]+)(\d+)$", ph_name)
                    if name_match:
                        base_name, item_num_str = name_match.groups()
                        item_num = int(item_num_str) # 1-based index
                        product_index_on_slide = item_num - 1 # 0-based index
                    else:
                        continue # Skip if name doesn't match either pattern

                # Check if product index is valid for products on this slide
                if not (0 <= product_index_on_slide < len(products_on_this_slide)):
                    # logger.debug(f"  Skipping '{ph_name}': Product index {product_index_on_slide+1} out of range for this slide.")
                    continue
                # --- End Parsing ---

                # Find the corresponding shape on the *added slide* using ph_idx from config
                shape = slide_placeholders_map_by_idx.get(ph_idx)
                if not shape:
                    logger.warning(f"  Placeholder '{ph_name}' (ph_idx={ph_idx}) defined in layout config not found on added slide using layout '{selected_layout_name}'. Skipping.")
                    continue

                # --- Check if this index was already processed for this slide ---
                if ph_idx in processed_indices_for_slide:
                    # logger.debug(f"  Skipping already processed ph_idx={ph_idx} ('{ph_name}') for this slide.")
                    continue
                # --- End Check ---


                # Get mapping expression
                data_source_expr = None
                # Prioritize exact match
                for mapping in layout_mappings:
                    if re.fullmatch(mapping.get("placeholder_name_pattern", ""), ph_name):
                        data_source_expr = mapping["data_source"]
                        break
                # Fallback to base name match if applies_to_product_index
                # Use the derived base_name ("Picture" or "name", etc.)
                if not data_source_expr:
                    for mapping in layout_mappings:
                        pattern = mapping.get("placeholder_name_pattern", "")
                        # Check if the base name matches the pattern OR if the full ph_name matches (for PictureX.Y)
                        if (mapping.get("applies_to_product_index", False) and
                            (re.fullmatch(pattern, base_name) or re.fullmatch(pattern, ph_name))):
                            data_source_expr = mapping["data_source"]
                            break
                if not data_source_expr:
                    # logger.debug(f"  No mapping found for placeholder '{ph_name}' or base name '{base_name}'.")
                    continue # No mapping found

                # Get product
                product = products_on_this_slide[product_index_on_slide]

                # --- Add product to catalog data list (if not already added) ---
                # Only add once per product ID encountered during the entire population process
                if not any(p.get('id') == str(product.id) for p in catalog_products):
                    product_dict_for_catalog = product.api_raw_data
                    catalog_entry = create_catalog_product_data(product_dict_for_catalog)
                    if catalog_entry:
                        catalog_products.append(catalog_entry)
                        logger.debug(f"  Added product {product.id} to catalog data list.")
                    else:
                        logger.warning(f"  create_catalog_product_data returned None for product {product.id}.")
                # --- End Add to Catalog Data ---

                # --- Evaluate Expression ---
                # Pass the potential image index from the name (e.g., 2 from Picture1.2)
                value = self._evaluate_mapping_expression(product, data_source_expr, ph_name, image_index_in_name)

                # --- Populate Shape Based on Actual Type on Slide ---
                try:
                    ph_type_actual = shape.placeholder_format.type
                except AttributeError:
                     logger.warning(f"  Shape for '{ph_name}' (ph_idx={ph_idx}) is not a placeholder on layout '{selected_layout_name}'. Skipping.")
                     continue

                try:
                    # Populate based on actual type
                    if ph_type_actual in (PP_PLACEHOLDER_TYPE.TITLE, PP_PLACEHOLDER_TYPE.BODY, PP_PLACEHOLDER_TYPE.SUBTITLE, PP_PLACEHOLDER_TYPE.CENTER_TITLE, PP_PLACEHOLDER_TYPE.VERTICAL_BODY, PP_PLACEHOLDER_TYPE.OBJECT): # Treat OBJECT as text too
                        if isinstance(value, dict): # Attributes
                             attr_lines = []
                             for k, v_list in value.items():
                                 if isinstance(v_list, list) and v_list: attr_lines.append(f"{k.capitalize()}: {', '.join(map(str, v_list))}")
                                 elif v_list: attr_lines.append(f"{k.capitalize()}: {v_list}")
                             shape.text_frame.text = "\n".join(attr_lines) if attr_lines else "N/A"
                             logger.debug(f"  Populated attributes for '{ph_name}' (ph_idx={ph_idx})")
                        else: # Handle text/links
                            if base_name == 'link' and isinstance(value, str) and value.startswith('http'):
                                p = shape.text_frame.paragraphs[0]; p.clear(); run = p.add_run(); run.text = value; hlink = run.hyperlink; hlink.address = value
                                logger.debug(f"  Populated hyperlink for '{ph_name}' (ph_idx={ph_idx})")
                            elif base_name == 'woo_link' and isinstance(value, str) and value.startswith('http'):
                                p = shape.text_frame.paragraphs[0]; p.clear(); run = p.add_run(); run.text = "Link"; hlink = run.hyperlink; hlink.address = value
                                logger.debug(f"  Populated WooCommerce link for '{ph_name}' (ph_idx={ph_idx})")
                            else:
                                shape.text_frame.text = str(value) if value is not None else ""
                                logger.debug(f"  Populated text for '{ph_name}' (ph_idx={ph_idx})")
                            
                    elif ph_type_actual == PP_PLACEHOLDER_TYPE.PICTURE and value:
                        if isinstance(value, str) and value.startswith("http"):
                            try:
                                fixed_url = get_best_quality_url(value)
                                response = requests.get(fixed_url)
                                response.raise_for_status()
                                image_stream = BytesIO(response.content)

                                # Store dimensions of the original placeholder
                                left = shape.left
                                top = shape.top
                                width = shape.width
                                height = shape.height

                                # Remove the original placeholder shape
                                sp = shape._element
                                sp.getparent().remove(sp)

                                # Insert image with same dimensions
                                slide.shapes.add_picture(image_stream, left, top, width=width, height=height)
                                logger.debug(f"  Inserted image from {fixed_url} for '{ph_name}' without cropping")

                            except requests.exceptions.RequestException as img_req_e:
                                logger.warning(f"  Network error downloading image for '{ph_name}': {img_req_e}")
                            except Exception as img_ins_e:
                                logger.warning(f"  Failed to insert image for '{ph_name}': {img_ins_e}")
                        elif value:
                            logger.warning(f"  Invalid image source '{value}' (type: {type(value)}) for '{ph_name}'")
                        else:
                            logger.debug(f"  No valid value for PICTURE placeholder '{ph_name}'. Value: {value}")


                    elif ph_type_actual == PP_PLACEHOLDER_TYPE.TABLE and value:
                        logger.debug(f"  Processing TABLE placeholder '{ph_name}' (ph_idx={ph_idx}). Value type: {type(value)}")
                        if isinstance(value, dict) and all(isinstance(v, list) for v in value.values()) and value.get("Quantity"):
                            table_data = []; keys = list(value.keys()); num_rows = len(value["Quantity"])
                            for r in range(num_rows): row_dict = {k: value[k][r] for k in keys if r < len(value.get(k, []))}; table_data.append(row_dict)
                            if table_data:
                                 try: self._insert_dynamic_table(slide, shape, table_data)
                                 except Exception as table_e: logger.warning(f"  Error inserting table for '{ph_name}': {table_e}")
                            else: logger.warning(f"  No data rows generated for table '{ph_name}'")
                        elif value: logger.warning(f"  Invalid data format for table '{ph_name}'. Expected dict of lists, got {type(value)}.")
                        else: logger.debug(f"  No valid value or format for TABLE placeholder '{ph_name}'. Value: {value}")
                    else:
                         logger.debug(f"  Skipping population for placeholder '{ph_name}' with actual type {ph_type_actual}. Value: {value}")

                except Exception as populate_e:
                            logger.warning(f"  Failed to populate placeholder '{ph_name}' (ph_idx={ph_idx}): {populate_e}")
                finally:
                     # --- Mark index as processed for this slide, regardless of success/failure ---
                     processed_indices_for_slide.add(ph_idx)
                     # --- End Mark ---


            product_idx += products_per_slide # Move to next batch

        logger.info(f"Finished direct population for template '{self.template_name}'.")
        # Return the collected catalog data
        return catalog_products


    def get_layout_config(self, layout_name: str) -> Optional[Dict[str, Any]]:
        """
        Retrieves the configuration dictionary for a specific layout by its name.

        Args:
            layout_name (str): The name of the layout as defined in the configuration.

        Returns:
            Optional[Dict[str, Any]]: A dictionary containing the layout configuration
            (including name, product_count, mappings, placeholders), or None if the
            layout name is not found in the loaded configuration.
        """
        return self.layouts.get(layout_name)

    def validate_layout_mapping(self, layout_name: str) -> List[str]:
        """
        Validates the mappings defined for a specific layout against its placeholders.

        Checks if mapped placeholder patterns correspond to actual placeholders
        in the layout configuration and checks if required placeholders have mappings.
        Note: This is a basic check based on the config, not the actual PPTX.

        Args:
            layout_name (str): The name of the layout to validate.

        Returns:
            List[str]: A list of error messages found during validation. An empty
                       list indicates that the basic validation passed.
        """
        layout_config = self.get_layout_config(layout_name)
        if not layout_config:
            return [f"Layout '{layout_name}' not found in configuration."]

        errors = []
        layout_placeholders = {ph['name']: ph for ph in layout_config.get("placeholders", [])}
        layout_mappings = layout_config.get("mappings", [])

        # 1. Check if all mapped placeholder patterns match actual placeholders
        for mapping in layout_mappings:
            pattern = mapping.get("placeholder_name_pattern")
            if not pattern:
                continue

            # Check if pattern matches any placeholder
            matched = False
            for ph_name in layout_placeholders:
                if re.fullmatch(pattern, ph_name):
                    matched = True
                    break

            if not matched and mapping.get("is_required", False):
                errors.append(f"Mapping pattern '{pattern}' does not match any placeholder in layout '{layout_name}'")

        # 2. Check if required placeholders (based on product_count) have mappings
        required_base_names = {"name", "Picture", "attributes", "Table", "link"}
        product_count = layout_config.get("product_count", 0)

        if product_count > 0:
            for i in range(1, product_count + 1):
                for base_name in required_base_names:
                    ph_name = f"{base_name}{i}"
                    if ph_name in layout_placeholders:
                        # Check if any mapping pattern matches this placeholder
                        has_mapping = any(
                            re.fullmatch(m.get("placeholder_name_pattern", ""), ph_name)
                            for m in layout_mappings
                        )
                        if not has_mapping:
                            errors.append(f"Missing mapping for required placeholder '{ph_name}' in layout '{layout_name}'")

        return errors

    def generate_presentation(self, product_ids: List[str], 
                              output_path: Optional[str] = None, 
                              presentation_title: Optional[str] = None,
                              output_buffer: Optional[BytesIO] = None,
                              return_presentation_object: bool = False):
        """
        Generates a new PowerPoint presentation using the configured template
        and populates it with data for the given product IDs. Saves to either
        a file path, an in-memory buffer, or returns the Presentation object.

        Args:
            product_ids: A list of product IDs to include.
            output_path: Optional path where the generated presentation will be saved.
            presentation_title: Optional title for the presentation/slides.
            output_buffer: Optional BytesIO buffer to save the presentation to.
            return_presentation_object: If True, returns the Presentation object instead of saving.

        Returns:
            Union[bool, Presentation]: True if saving was successful, False on failure, 
                                       or the Presentation object if return_presentation_object is True.
            
        Raises:
            ValueError: If none of output_path, output_buffer, or return_presentation_object is specified.
        """
        if not output_path and not output_buffer and not return_presentation_object:
            raise ValueError("One of output_path, output_buffer, or return_presentation_object=True must be specified.")

        if not self.pptx_path:
            logger.error("Cannot generate presentation, PPTX template path not set or file not found.")
            raise FileNotFoundError("PPTX template path not set or file not found.")

        try:
            prs = Presentation(self.pptx_path)
            logger.info(f"Generating presentation using template: {self.template_name} ({self.pptx_path})")

            # --- Determine Layout Strategy ---
            # Find layouts suitable for products (e.g., names containing 'Product')
            product_layout_configs = {name: config for name, config in self.layouts.items() if config.get("product_count", 0) > 0}
            if not product_layout_configs:
                logger.error("No layouts suitable for products found in the template configuration.")
                raise ValueError("No layouts suitable for products found in the template configuration.")

            # Simple strategy: Use the layout with the highest product_count first, then others.
            # More complex strategies could involve matching product count exactly.
            sorted_layouts = sorted(product_layout_configs.items(), key=lambda item: item[1]['product_count'], reverse=True)
            primary_layout_name, primary_layout_config = sorted_layouts[0]
            products_per_slide = primary_layout_config['product_count']
            logger.info(f"Using primary layout '{primary_layout_name}' ({products_per_slide} products per slide).")


            # --- Fetch Product Data ---
            fetched_products: List[ProductModel] = []
            logger.info(f"Fetching data for {len(product_ids)} product IDs...")
            for pid in product_ids:
                product_api_data = fetch_product_data(pid) # Use the imported function
                if product_api_data:
                    try:
                        # Use the classmethod from ProductModel
                        product = ProductModel.from_api_data(product_api_data)
                        fetched_products.append(product)
                        logger.debug(f"Successfully fetched and parsed product {pid}")
                    except Exception as e:
                        logger.warning(f"Failed to parse product model for {pid}: {e}")
                else:
                     logger.warning(f"Failed to fetch data for product {pid}. Skipping.")
            logger.info(f"Successfully fetched data for {len(fetched_products)} products.")


            # --- Add Slides and Populate ---
            num_products = len(fetched_products)
            product_idx = 0
            while product_idx < num_products:
                # Add a new slide using the chosen layout
                try:
                    slide_layout = prs.slide_layouts.get_by_name(primary_layout_name)
                except KeyError:
                     # Layout name from config not found in actual PPTX
                     logger.error(f"Layout '{primary_layout_name}' not found in the PPTX file '{self.pptx_path}'.")
                     raise ValueError(f"Layout '{primary_layout_name}' not found in the PPTX file '{self.pptx_path}'.")

                try:
                    slide = prs.slides.add_slide(slide_layout)
                    logger.debug(f"Added slide {len(prs.slides)} using layout '{primary_layout_name}'.")
                    # Handle title placeholder
                    for placeholder in slide.placeholders:
                        if placeholder.placeholder_format.type == PP_PLACEHOLDER_TYPE.TITLE and presentation_title:
                            placeholder.text = presentation_title
                            logger.debug(f"Set title on slide {len(prs.slides)}.")
                            break
                except Exception as e:
                     logger.error(f"Error adding slide with layout '{primary_layout_name}': {e}")
                     raise ValueError(f"Error adding slide with layout '{primary_layout_name}': {e}") from e

                # Determine products for this slide
                products_on_this_slide = fetched_products[product_idx : product_idx + products_per_slide]

                # --- Populate Placeholders on the Slide ---
                layout_mappings = primary_layout_config.get("mappings", [])
                layout_placeholders_config = primary_layout_config.get("placeholders", [])

                # --- Map slide placeholders by their placeholder index (ph_idx) ---
                slide_placeholders_map_by_idx = {ph.placeholder_format.idx: ph for ph in slide.placeholders if hasattr(ph, 'placeholder_format')} # Added check
                logger.debug(f"Mapped {len(slide_placeholders_map_by_idx)} placeholders on slide {len(prs.slides)} by ph_idx.")
                # --- End Debug ---

                # --- Handle product-specific placeholders by iterating through layout config ---
                for ph_config in layout_placeholders_config:
                    ph_name = ph_config.get("name")
                    ph_idx = ph_config.get("ph_idx")
                    ph_type_str = ph_config.get("type") # Type string from config (e.g., "BODY", "PICTURE")

                    if not ph_name or ph_idx is None or ph_type_str == "TITLE": # Skip title and invalid entries
                        continue

                    # --- Parse placeholder name for product and image index ---
                    product_index_on_slide = -1
                    image_index_in_name = -1 # 1-based index from name like Picture1.2
                    base_name = ph_name # Default base name

                    # Try matching PictureX.Y format first
                    picture_match = re.match(r"Picture(\d+)\.(\d+)$", ph_name)
                    if picture_match:
                        prod_num_str, img_num_str = picture_match.groups()
                        item_num = int(prod_num_str) # Product number (1-based)
                        image_index_in_name = int(img_num_str) # Image number (1-based)
                        product_index_on_slide = item_num - 1 # 0-based product index
                        base_name = "Picture" # Set base name for mapping lookup
                    else:
                        # Fallback to original NameX format for other placeholders
                        name_match = re.match(r"([a-zA-Z_]+)(\d+)$", ph_name)
                        if name_match:
                            base_name, item_num_str = name_match.groups()
                            item_num = int(item_num_str) # 1-based index
                            product_index_on_slide = item_num - 1 # 0-based index
                        else:
                            # logger.debug(f"Skipping placeholder '{ph_name}' - does not match product pattern.")
                            continue # Skip if name doesn't match either pattern

                    # Check if product index is valid for products on this slide
                    if not (0 <= product_index_on_slide < len(products_on_this_slide)):
                        # logger.debug(f"Skipping '{ph_name}': Product index {product_index_on_slide+1} out of range for this slide.")
                        continue
                    # --- End Parsing ---

                    # Find the corresponding shape on the slide using ph_idx
                    shape = slide_placeholders_map_by_idx.get(ph_idx)
                    if not shape:
                        logger.warning(f"Placeholder '{ph_name}' (ph_idx={ph_idx}) defined in layout not found on slide {len(prs.slides)}.")
                        continue

                    # Get the mapping expression for this placeholder
                    data_source_expr = None
                    for mapping in layout_mappings:
                        if re.fullmatch(mapping.get("placeholder_name_pattern", ""), ph_name):
                            data_source_expr = mapping["data_source"]
                            break
                    
                    # Use the derived base_name ("Picture" or "name", etc.)
                    if not data_source_expr:
                        for mapping in layout_mappings:
                            pattern = mapping.get("placeholder_name_pattern", "")
                            # Check if the base name matches the pattern OR if the full ph_name matches (for PictureX.Y)
                            if (mapping.get("applies_to_product_index", False) and
                                (re.fullmatch(pattern, base_name) or re.fullmatch(pattern, ph_name))):
                                data_source_expr = mapping["data_source"]
                                break

                    if not data_source_expr:
                        # logger.debug(f"No mapping found for placeholder '{ph_name}' or base name '{base_name}'")
                        continue # No mapping defined for this placeholder

                    # Get the correct product for this placeholder
                    product = products_on_this_slide[product_index_on_slide]

                    # --- Get Value from Product Data using safer evaluation ---
                    # Pass the potential image index from the name (e.g., 2 from Picture1.2)
                    value = self._evaluate_mapping_expression(product, data_source_expr, ph_name, image_index_in_name)

                    # --- Populate Shape Based on Type ---
                    # Get the actual placeholder type from the shape on the slide
                    try:
                        ph_type_actual = shape.placeholder_format.type
                    except AttributeError:
                         logger.warning(f"Shape for '{ph_name}' (ph_idx={ph_idx}) is not a placeholder. Skipping.")
                         continue

                    # --- Populate Shape Based on Type ---
                    try:
                        # Use ph_type_actual (the type read from the shape) for checks
                        if ph_type_actual in (PP_PLACEHOLDER_TYPE.TITLE, PP_PLACEHOLDER_TYPE.BODY, PP_PLACEHOLDER_TYPE.SUBTITLE, PP_PLACEHOLDER_TYPE.CENTER_TITLE, PP_PLACEHOLDER_TYPE.VERTICAL_BODY):
                            if isinstance(value, dict): # e.g., attributes
                                 # Improved dict to string conversion for attributes
                                 attr_lines = []
                                 for k, v_list in value.items():
                                     if isinstance(v_list, list) and v_list:
                                         attr_lines.append(f"{k.capitalize()}: {', '.join(map(str, v_list))}")
                                     elif v_list: # Handle non-list values if necessary
                                          attr_lines.append(f"{k.capitalize()}: {v_list}")
                                 shape.text_frame.text = "\n".join(attr_lines) if attr_lines else "N/A"
                                 logger.debug(f"Populated attributes for '{ph_name}' (ph_idx={ph_idx})")
                            else:
                                # Handle hyperlink case for 'link' base_name
                                if base_name == 'link' and isinstance(value, str) and value.startswith('http'):
                                    # Clear existing text and add a hyperlink run
                                    p = shape.text_frame.paragraphs[0]
                                    p.clear() # Remove any default text
                                    run = p.add_run()
                                    run.text = value # Display the URL as text
                                    hlink = run.hyperlink
                                    hlink.address = value
                                    # Optionally set font size for link
                                    # run.font.size = Pt(8)
                                    logger.debug(f"Populated hyperlink for '{ph_name}' (ph_idx={ph_idx})")
                                else:
                                    # Default text setting for other placeholders
                                    shape.text_frame.text = str(value) if value is not None else ""
                                    logger.debug(f"Populated text for '{ph_name}' (ph_idx={ph_idx})")
                            # Apply default formatting? Consider moving this to template config
                            # shape.text_frame.paragraphs[0].font.size = Pt(10)


                        elif ph_type_actual == PP_PLACEHOLDER_TYPE.PICTURE and value:
                            if isinstance(value, str) and value.startswith("http"): # Check if it looks like a URL
                                # Use fix_image_url from ppt_utils
                                fixed_url = fix_image_url(value) # Assuming fix_image_url is available
                                if fixed_url:
                                    try:
                                        # Download image
                                        response = requests.get(fixed_url, timeout=15)
                                        response.raise_for_status()
                                        image_stream = BytesIO(response.content)
                                        # Insert picture
                                        shape.insert_picture(image_stream)
                                        logger.debug(f"Inserted image for '{ph_name}' (ph_idx={ph_idx}) from {fixed_url}")
                                    except requests.exceptions.RequestException as img_req_e:
                                        logger.warning(f"Network error downloading image '{fixed_url}' for '{ph_name}': {img_req_e}")
                                    except Exception as img_ins_e:
                                        logger.warning(f"Failed to insert image from '{fixed_url}' for '{ph_name}': {img_ins_e}")
                                else:
                                     logger.warning(f"Could not fix image URL '{value}' for '{ph_name}'")
                            elif value: # If value exists but isn't a valid URL string
                                 logger.warning(f"Invalid image source '{value}' (type: {type(value)}) for '{ph_name}'")
                            else:
                                logger.debug(f"No valid value for PICTURE placeholder '{ph_name}'. Value: {value}")

                        elif ph_type_actual == PP_PLACEHOLDER_TYPE.TABLE and value:
                             # Expecting value format: {'Quantity': [...], 'Price': [...], 'Cost': [...]}
                            logger.debug(f"Processing TABLE placeholder '{ph_name}' (ph_idx={ph_idx}). Value type: {type(value)}")
                            if isinstance(value, dict) and all(isinstance(v, list) for v in value.values()) and value.get("Quantity"):
                                # Convert dict of lists to list of dicts for the table function
                                table_data = []
                                keys = list(value.keys())
                                num_rows = len(value["Quantity"]) # Use Quantity length as reference
                                for r in range(num_rows):
                                    row_dict = {k: value[k][r] for k in keys if r < len(value.get(k, []))}
                                    table_data.append(row_dict)

                                if table_data:
                                     try:
                                         # Use the local helper method
                                         self._insert_dynamic_table(slide, shape, table_data)
                                         # logger.debug(f"Inserted table for '{ph_name}' with {len(table_data)} rows.") # Already logged inside helper
                                     except Exception as table_e:
                                         logger.warning(f"Error inserting table for '{ph_name}': {table_e}")
                                else:
                                     logger.warning(f"No data rows generated for table '{ph_name}'")
                            elif value: # If value exists but isn't the expected format
                                logger.warning(f"Invalid data format for table '{ph_name}'. Expected dict of lists, got {type(value)}.")
                            else:
                                 logger.debug(f"No valid value or format for TABLE placeholder '{ph_name}'. Value: {value}")

                        # Add handling for other types (CHART, etc.) if needed
                        else:
                             logger.debug(f"Skipping population for placeholder '{ph_name}' with actual type {ph_type_actual}. Value: {value}")

                    except Exception as populate_e:
                                logger.warning(f"Failed to populate placeholder '{ph_name}' (ph_idx={ph_idx}): {populate_e}")


                product_idx += products_per_slide # Move to the next batch of products

            # --- Save or Return Presentation ---
            if return_presentation_object:
                logger.info(f"Presentation generated successfully in memory.")
                return prs # Return the object directly
            elif output_buffer:
                prs.save(output_buffer)
                output_buffer.seek(0) # Reset buffer position for reading
                logger.info(f"Presentation successfully generated to in-memory buffer.")
                return True # Indicate success
            elif output_path:
                prs.save(output_path)
                logger.info(f"Presentation successfully generated and saved to {output_path}")
                return True # Indicate success

            # This part should not be reachable due to the check at the start
            logger.error("Reached unexpected end of generate_presentation logic.")
            return False # Should not happen

        except FileNotFoundError as fnf_e: # Catch specific file errors
            logger.error(f"Error during presentation generation: {fnf_e}")
            raise # Re-raise file not found errors
        except ValueError as val_e: # Catch specific value errors
            logger.error(f"Error during presentation generation: {val_e}")
            raise # Re-raise value errors
        except Exception as e:
            logger.exception(f"Unexpected error during presentation generation: {e}") # Log full traceback
            raise RuntimeError(f"Unexpected error during presentation generation: {e}") from e # Raise a generic runtime error

    def _evaluate_mapping_expression(self, product: ProductModel, expression: str, placeholder_name: str, image_index_from_name: int = -1) -> Any:
        """
        Safely evaluates a mapping expression against a ProductModel instance.
        Includes special handling for image URLs, potentially using an index from the placeholder name.

        Args:
            product: The ProductModel instance.
            expression: The mapping expression string.
            placeholder_name: The name of the placeholder being populated.

        Returns:
            The evaluated value, or None if evaluation fails.
        """
        value = None
        try:
            if expression.startswith("product."):
                parts = expression.split("product.")[1]

                # --- Handle image URLs with potential index from name ---
                # Check if the expression is 'product.images' 
                if parts == "images":
                    if hasattr(product, "images") and isinstance(product.images, list):
                        # Default to first image if no specific index provided
                        target_image_index = 0
                        if image_index_from_name > 0:
                            # Convert 1-based index from name to 0-based list index
                            target_image_index = image_index_from_name - 1
                        
                        if 0 <= target_image_index < len(product.images):
                            img_url = product.images[target_image_index]
                            # Basic validation: check if it's a string and looks like a URL
                            if img_url and isinstance(img_url, str) and img_url.startswith(("http://", "https://")):
                                logger.debug(f"Using image index {target_image_index} for {placeholder_name} -> {img_url}")
                                return img_url # Return the specific image URL
                            else:
                                logger.warning(f"Image at index {target_image_index} for {placeholder_name} is not a valid URL string: {img_url}")
                                return None # Invalid image URL at the specified index
                        else:
                            logger.warning(f"Image index {target_image_index} (from {placeholder_name}) is out of bounds for product {product.id} (has {len(product.images)} images).")
                            return None # Index out of bounds
                    else:
                         logger.warning(f"Product {product.id} does not have a valid 'images' list attribute.")
                         return None # Product doesn't have images list
                # --- End Special Image Handling ---

                # --- Default handling for other expressions ---
                elif parts.endswith("()"): # Method call like product.get_pricing_table_data()
                    method_name = parts[:-2]
                    if hasattr(product, method_name) and callable(getattr(product, method_name)):
                        value = getattr(product, method_name)()
                elif "[" in parts and parts.endswith("]"):
                    match = re.match(r"(\w+)\[(\d+)\]$", parts)
                    if match:
                        attr_name, index_str = match.groups()
                        index = int(index_str)
                        if hasattr(product, attr_name):
                            attr_list = getattr(product, attr_name)
                            if isinstance(attr_list, list) and 0 <= index < len(attr_list):
                                value = attr_list[index]
                else:
                    if hasattr(product, parts):
                        value = getattr(product, parts)

            elif expression == "presentation_title":
                value = expression # Special case for presentation_title

            # Removed the warning here, as None is a valid return value if evaluation fails or attribute is missing
            # if value is None:
            #     logger.debug(f"Could not evaluate expression '{expression}' for {placeholder_name} or value was None.")

        except Exception as e:
            logger.warning(f"Error evaluating expression '{expression}' for {placeholder_name}: {e}")
            value = None # Ensure None is returned on error

        return value

    def _insert_dynamic_table(self, slide: Slide, placeholder_shape: BaseShape, data: List[Dict[str, str]]):
        """
        Insert a dynamic table in place of a table placeholder, preserving position and theme.
        Applies 7pt font size to all cells.
        """
        if not data:
            logger.warning(f" No pricing data provided to populate table for placeholder '{placeholder_shape.name}'.")
            return

        # Use placeholder dimensions
        left = placeholder_shape.left
        top = placeholder_shape.top
        width = placeholder_shape.width
        height = placeholder_shape.height

        rows = len(data) + 1  # +1 for headers
        # Determine columns based on keys in the first data row, default to 3 if needed
        cols = len(data[0].keys()) if data else 3
        headers = list(data[0].keys()) if data else ["Quantity", "Price", "Cost"] # Use actual keys as headers

        # Optional: remove the placeholder shape before replacing
        try:
            sp = placeholder_shape._element
            placeholder_shape.element.getparent().remove(sp) # More robust removal
            logger.debug(f"Removed placeholder shape '{placeholder_shape.name}' before inserting table.")
        except Exception as remove_e:
             logger.warning(f"Could not remove placeholder shape '{placeholder_shape.name}': {remove_e}")


        # Insert new table
        try:
            table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
            table = table_shape.table
            logger.debug(f"Added new table shape at position of '{placeholder_shape.name}'.")
        except Exception as add_table_e:
             logger.error(f"Failed to add table shape for '{placeholder_shape.name}': {add_table_e}")
             # Raise an error here as table insertion is critical for this function
             raise RuntimeError(f"Failed to add table shape for '{placeholder_shape.name}'") from add_table_e

        # Header row
        for col_idx, header in enumerate(headers):
            try:
                cell = table.cell(0, col_idx)
                cell.text = header
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.font.bold = True
                paragraph.font.size = Pt(7)  # Set font size
                paragraph.alignment = PP_ALIGN.CENTER
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            except Exception as header_e:
                 logger.warning(f"Error setting header '{header}' for table '{placeholder_shape.name}': {header_e}")


        # Data rows
        for row_idx, price_data in enumerate(data, start=1):
            # Use the headers order to get values, providing 'N/A' for missing keys
            row_values = [price_data.get(header, "N/A") for header in headers]

            for col_idx, val in enumerate(row_values):
                 try:
                     cell = table.cell(row_idx, col_idx)
                     cell.text = str(val) # Ensure value is string
                     paragraph = cell.text_frame.paragraphs[0]
                     paragraph.font.size = Pt(7)  # Set font size
                     paragraph.alignment = PP_ALIGN.CENTER
                     cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                 except Exception as cell_e:
                      logger.warning(f"Error setting cell ({row_idx},{col_idx}) with value '{val}' for table '{placeholder_shape.name}': {cell_e}")

# Example Usage (Updated) - Moved to top level (removed indentation)
if __name__ == "__main__":
    # Configure logging specifically for the example run if needed
    logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')
    logger.info("--- Running TemplateProcessor Example ---")

    config_file = os.path.join("templates_data", "Producttemplate.json")
    output_file = "generated_presentation_from_template.pptx"

    # Example product IDs
    p_ids = ["551291015"] # Add more as needed

    if os.path.exists(config_file):
        try:
            processor = TemplateProcessor(config_file)

            # Check if the output file exists; if not, create a new Presentation object
            if os.path.exists(output_file):
                prs = Presentation(output_file)
            else:
                prs = Presentation()  # Create a new presentation if the file does not exist

            # Validate mappings for a specific layout (optional)
            validation_errors = processor.validate_layout_mapping("Custom Layout")
            if validation_errors:
                logger.warning("\nMapping Validation Errors for '4Product':")
                for error in validation_errors:
                    logger.warning(f"- {error}")
            else:
                logger.info("\nMapping for '4Product' seems valid (basic check).")

            logger.info(f"\nGenerating presentation for {len(p_ids)} products...")
            # generate_presentation now returns True/False or raises an exception
            try:
                success = processor.populate_presentation_direct(
                    target_prs=prs,
                    product_data=p_ids,
                    presentation_title="My Product Showcase",
                    selected_layout_name="Custom Layout"
                )
                if success:
                    prs.save(output_file)  # Save the presentation to the output file
                    logger.info(f"\nCheck the generated file: {output_file}")
                else:
                    # This case might be less likely now with exceptions being raised
                    logger.error("\nPresentation generation indicated failure (returned False).")
            except (FileNotFoundError, ValueError, RuntimeError, Exception) as e:
                logger.exception(f"\nPresentation generation failed with an exception: {e}")

        except ValueError as e:  # Catch initialization errors
            logger.error(f"Initialization Error: {e}")
        except Exception as e:  # Catch other unexpected errors during setup
            logger.exception(f"An unexpected error occurred during setup: {e}")
    else:
        logger.error(f"Config file not found: {config_file}")
