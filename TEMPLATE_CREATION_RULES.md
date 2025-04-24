# Rules for Creating PowerPoint Templates Compatible with TemplateProcessor

This document outlines the rules and conventions required when creating PowerPoint (`.pptx`) templates and their corresponding JSON configuration files (`.json`) to ensure compatibility with the `template_processor.py` system and the overall application workflow.

## 1. Understanding the Workflows

The application uses templates in two primary ways:

1.  **Generate New Presentation:** Creates a brand new `.pptx` file from scratch using the template's `.pptx` file as a base and its `.json` configuration. This workflow can utilize multiple layouts defined within the template. (See `/templates/generate_presentation` endpoint in `App_main.py`).
2.  **Append to Existing Presentation (SharePoint):** Downloads an existing presentation from a SharePoint link, adds new slides based on a *single selected layout* defined in the template's `.json` configuration, and uploads the modified file back to SharePoint. (See `/generate` endpoint in `App_main.py` and `GraphPowerPointHandler.append_product_data_to_ppt`).
    *   **Critical Requirement:** For the "Append" workflow, the target presentation on SharePoint **must already contain the specific Slide Layout** (matching the name selected in the UI and defined in the template's JSON) within its own Slide Master. Layouts are *not* copied from the template `.pptx` file in this workflow.

Understanding which workflow a template will be used for is important, especially regarding layout requirements for the "Append" workflow.

## 2. File Structure

*   Each template requires two files placed in the same directory (e.g., `templates_data/`):
    1.  The PowerPoint template file (`.pptx`).
    2.  A JSON configuration file (`.json`) with the **exact same base name** as the `.pptx` file.
        *   Example: `MyTemplate.pptx` and `MyTemplate.json`.

## 3. PowerPoint Template (`.pptx`) Design

### 3.1. Slide Layouts

*   **Master Layouts:** Define all distinct slide structures as **Slide Layouts** within the Slide Master view.
*   **Layout Naming:**
    *   Assign **unique and descriptive names** to each Slide Layout in the Slide Master (Rename Layout option). These names are case-sensitive and must exactly match the `name` specified in the JSON configuration.
    *   **Product Layouts:** Layouts designed to display product information should ideally include "Product" in their name (e.g., "1Product", "2Product Vertical", "4Product Grid"). This helps the system apply default settings if the JSON configuration is minimal. The number in the name (if present) is used to infer the default `product_count` if not specified in the JSON.
*   **Placeholders:** Use standard PowerPoint placeholders (Insert Placeholder option in Slide Master) for all areas where dynamic content will be inserted. Avoid using simple text boxes or shapes for dynamic content areas, as the system primarily identifies and populates standard placeholders.
*   **Layouts in Target Presentation (Append Workflow):** Remember that for the "Append to Existing" workflow, the specific layout name selected during generation must exist within the target SharePoint presentation's Slide Master.

### 3.2. Placeholders

*   **Use Standard Placeholders:** Use the appropriate placeholder types (Title, Content, Text, Picture, Table, etc.) for the intended content.
*   **Placeholder Naming (Crucial for Product Data):**
    *   Placeholders intended to display data for a specific product on a multi-product slide **must** follow the naming convention: `base_name` + `number`.
    *   `base_name`: Corresponds to the type of product data (must match a `placeholder_name_pattern` in the JSON mappings). Common base names used by default mappings:
        *   `name` (for product name)
        *   `Picture` (for product image)
        *   `attributes` (for product attributes/details)
        *   `Table` (for pricing table)
        *   `link` (for product URL)
    *   `number`: A 1-based index indicating which product on the slide this placeholder belongs to (e.g., `1` for the first product, `2` for the second).
    *   **Examples:** `name1`, `Picture1`, `Table1`, `name2`, `Picture2`, `attributes2`, `link3`, `Table4`.
*   **Non-Product Placeholders:** Placeholders for general content (like a presentation title on a title slide) can have simpler names (e.g., `Title`, `Subtitle`).
*   **Placeholder Uniqueness:** While PowerPoint allows duplicate placeholder names on a layout, the system relies on the internal `ph_idx` (placeholder index, extracted by `template_analyzer.py`) for precise identification during processing. Ensure the JSON config accurately reflects the `name` and `ph_idx` for each placeholder you intend to use.

## 4. JSON Configuration (`.json`) File

This file defines how the `TemplateProcessor` interprets and uses the `.pptx` template. It **must** adhere strictly to the schema defined in `template_models.py`.

*   **Root Structure:** The JSON must be a valid object matching the `TemplateConfig` model. Key fields:
    *   `template_name`: A user-friendly name for the template (must match the base filename).
    *   `file_path`: (Optional but Recommended) Explicit path to the source `.pptx` file (relative or absolute). If omitted, the system assumes it's in the same directory with the same base name as the JSON.
    *   `description`: (Optional) A brief description of the template's purpose.
    *   `layouts`: A list of `LayoutConfig` objects, one for each layout intended for use.
    *   `global_mappings`: (Optional) A list of `PlaceholderMapping` objects that apply to all layouts unless overridden by a layout-specific mapping. Useful for common elements like footers.
    *   `version`: (Optional) Version string for the config schema (defaults to "1.0.0").

*   **Layout Object Structure:** Each object in the `layouts` list must match the `LayoutConfig` model. Key fields:
    *   `name`: **Exact, case-sensitive name** of the Slide Layout in the `.pptx` Slide Master. Layout names must be unique within the JSON.
    *   `product_count`: (Integer) The maximum number of products this layout is designed to display per slide.
        *   This value is typically inferred by the `/templates/upload` endpoint based on the highest index found in placeholder names (e.g., `name4` -> `product_count: 4`). Review and adjust if necessary.
        *   Must be `> 0` for a layout to be considered a "product layout" and used for populating product data.
    *   `placeholders`: A list of `PlaceholderInfo` objects describing each placeholder found on the layout.
        *   **Crucially, this list should be generated using `template_analyzer.py` (or the `/templates/upload` endpoint which uses it).** Do not create this manually.
        *   It contains the placeholder's `name`, internal index (`ph_idx`), `type` (e.g., "TITLE", "PICTURE"), `shape_type`, and position/size info. The `ph_idx` is essential for the processor to find the correct shape.
    *   `mappings`: A list of `PlaceholderMapping` rules defining how data maps to placeholders *for this specific layout*. Overrides `global_mappings`.
    *   `required_placeholders`: (Optional) A list of `RequiredPlaceholder` rules defining mandatory placeholders for basic validation (e.g., ensure a title placeholder exists). Can match by `name_pattern` (regex) or `type_pattern` (regex).
    *   `preview_url`: (Optional) Path/URL to a preview image for this layout (conventionally generated by the upload endpoint in `/static/temp_layouts/`).

*   **Mapping Object Structure:** Each object in the `mappings` (and `global_mappings`) list must match the `PlaceholderMapping` model. Key fields:
    *   `placeholder_name_pattern`: A string pattern used to match placeholder names.
        *   Can be an exact name (e.g., `"Title 1"`).
        *   Can be a base name (e.g., `"name"`) intended to match indexed placeholders when `applies_to_product_index` is true.
        *   Can be a **regular expression** (e.g., `"Attribute \\d+"`, `"Footer.*"`). The system uses `re.fullmatch`.
    *   `data_source`: An expression indicating where to get the data.
        *   For `mapping_type: 'expression'` (default): A Python expression evaluated against the `ProductModel` instance (e.g., `"product.name"`, `"product.images[0]"`, `"product.attributes"`, `"product.get_pricing_table_data()"`, `"product.URL"`) or the special value `"presentation_title"`. See Section 5 for available `ProductModel` fields.
        *   For `mapping_type: 'literal'`: A fixed string value to be inserted directly (e.g., `"Company Confidential"`).
    *   `mapping_type`: (Optional, default `'expression'`) Set to `'literal'` to insert the `data_source` string directly.
    *   `applies_to_product_index`: (Boolean, default `false`) Set to `true` if the `placeholder_name_pattern` is a base name (like `"name"`) that should apply iteratively to indexed placeholders (like `name1`, `name2`). The processor constructs the specific name (`name1`, `name2`, etc.) and matches it against the `placeholder_name_pattern` in the mapping rule.
    *   `is_required`: (Boolean, default `false`) Used for basic validation checks.

*   **Default Mappings (Auto-Configuration):** When uploading a template via the UI (`/templates/upload`), the system attempts to generate default mappings for common base names (`Title`, `name`, `Picture`, `attributes`, `Table`, `link`) if it detects corresponding placeholders. **It is highly recommended to review and refine these auto-generated mappings** in the JSON file for accuracy and completeness. Explicitly defining mappings provides the most control.

## 5. Data Expectations (`ProductModel`)

*   **Product Data:** The system expects product data to be provided as instances of the `ProductModel` class (`product_model.py`). The `data_source` expressions in mappings refer to attributes and methods of this class.
*   **Available `ProductModel` Sources for Mapping:**
    *   `product.id` (string)
    *   `product.name` (string)
    *   `product.description` (string)
    *   `product.price` (string, e.g., "$10.50 and up", "QUR")
    *   `product.cost` (float)
    *   `product.images` (list of strings - URLs): Use indexing like `product.images[0]`. URLs must be valid and publicly accessible. The system uses `ppt_utils.fix_image_url` during data loading.
    *   `product.attributes` (dict): Formatted into a multi-line string by the processor (e.g., "Colors: Red, Blue\nSizes: L, XL"). Keys are typically 'colors', 'sizes', 'materials'.
    *   `product.categories` (list of strings)
    *   `product.last_updated` (datetime object)
    *   `product.URL` (property returning ESP link string)
    *   `product.get_pricing_table_data()` (method): Returns a dictionary formatted for table placeholders: `{'Quantity': [...], 'Price': [...], 'Cost': [...]}`. The `Quantity` key determines the number of rows.
    *   `product.api_raw_data` (dict, contains original API response) - Use with caution.
*   **Special Sources:**
    *   `presentation_title`: Refers to the title provided during generation.

## 6. Tooling & Workflow

*   **Template Upload (`/templates/upload`):** This endpoint provides the easiest way to start. Upload your `.pptx` file. It will:
    *   Save the `.pptx` to `templates_data/`.
    *   Analyze the layouts and placeholders using logic similar to `template_analyzer.py`.
    *   Attempt to infer `product_count` and generate default `mappings`.
    *   Generate preview images in `static/temp_layouts/`.
    *   Create the initial `.json` configuration file in `templates_data/`.
*   **Manual JSON Review:** **Always review and refine the auto-generated `.json` file.**
    *   Verify layout names, `product_count`.
    *   Ensure the `placeholders` list (especially `ph_idx`) is correct.
    *   Adjust `mappings`: Add missing ones, correct `data_source` expressions, use regex patterns if needed, set `applies_to_product_index` correctly, define `global_mappings`, use `literal` mapping type where appropriate.
    *   Add `required_placeholders` rules if needed for validation.
*   **`template_analyzer.py`:** Can be run manually (`python template_analyzer.py`) to analyze a `.pptx` file and print the layout/placeholder structure (JSON format) to the console, which can be copied into the `layouts[].placeholders` section of your JSON configuration.

By following these rules, you can create robust PowerPoint templates and configurations that integrate seamlessly with the different generation workflows provided by the application.
