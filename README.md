# PowerPoint Product Catalog Generator

This application automatically generates PowerPoint presentations from product data, with support for SharePoint integration.

## Features
- Fetches product data from API
- Creates formatted product cards with images and pricing
- Supports SharePoint integration for file storage
- Enhanced template editor UI for better mapping and layout preview
- Integration with ASI API for fetching product data
- Handles authentication with Microsoft Graph API
- Converts pricing tables to images for better compatibility

## Prerequisites
- Python 3.8 or higher installed and added to PATH
- pip (Python package manager)

## Setup
1. Install Python:
   - Download Python from [python.org](https://www.python.org/downloads/)
   - During installation, make sure to check "Add Python to PATH"
   - Verify installation by running `python --version` in terminal/command prompt

2. Install required packages:
   ```bash
   pip install -r requirements.txt
   ```

3. Configure environment variables:
   - Create a `.env` file in the root directory
   - Add the following variables:
     ```
     CLIENT_ID=your_azure_client_id
     CLIENT_SECRET=your_azure_client_secret
     TENANT_ID=your_azure_tenant_id
     ```

4. Verify Python PATH:
   If Python commands aren't working, manually add these paths to your system's PATH:
   - `C:\Users\<YourUsername>\AppData\Local\Programs\Python\Python3x\`
   - `C:\Users\<YourUsername>\AppData\Local\Programs\Python\Python3x\Scripts\`

## Usage
1. Run the main application:
   ```bash
   python Main_app.py
   ```

2. Follow the prompts to:
   - Authenticate with Microsoft Graph
   - Select product data source
   - Generate PowerPoint presentation

## File Structure
- `Main_app.py`: Entry point of the application
- `graph_ppt_handler.py`: PowerPoint generation and SharePoint integration (uses TemplateProcessor)
- `oauth_login.py`: Microsoft Graph authentication
- `Base.py`: Core functionality and utilities
- `template_models.py`: Pydantic models for template configuration schema.
- `template_analyzer.py`: Analyzes PPTX layouts and placeholders.
- `template_processor.py`: Loads templates and generates presentations based on configuration.

## Template System
The application now features a flexible template system:
- **Upload Templates:** Upload custom `.pptx` files via the `/templates` UI or `/templates/upload` API endpoint. The backend uses `TemplateAnalyzer` to extract layouts and placeholders, and `TemplateProcessor` to generate an initial mapping schema supporting dynamic product counts and complex expressions.
- **Analyze Layouts:** The system automatically analyzes layouts and placeholders, categorizing them by type (text, image, table) and supporting advanced mapping logic.
- **Configure Mappings:** Use the Template Editor UI or `/templates/edit/<template_name>` API endpoint to define how product data (e.g., `product.name`, `product.images[0]`) maps to placeholder patterns (e.g., `name\\d+`, `Picture.*`) within each layout. Supports literal text and Python expressions. All mappings are validated using Pydantic models.
- **List & Load Templates:** Use `/templates` (GET) to list all available templates with metadata, and `/templates/load/<template_name>` (GET) to load a specific template's configuration. Both endpoints return the enhanced JSON schema.
- **Generate Presentations:** Generate new presentations using a selected template and product IDs via the UI or API. The `TemplateProcessor` handles populating the placeholders based on the configured mappings.
- **SharePoint Integration:** Presentations generated using templates can be uploaded to replace existing files in SharePoint via the `/generate` endpoint (using the `GraphPowerPointHandler`).
- **Important:** For a template to be loadable, both a `.json` configuration file and a `.pptx` file with the same base name must exist in `templates_data/`.

### Backend Template API
The backend exposes the following template management endpoints:
- `POST /templates/upload`: Upload a `.pptx` template. Extracts layouts, identifies placeholders, generates a mapping schema, and saves a validated JSON config.
- `POST /templates/edit/<template_name>`: Edit a template's mapping schema and description. Validates and saves the updated config.
- `GET /templates`: List all available templates with metadata.  
  - **Response fields:**  
    - `name` (str): Template name  
    - `preview_urls` (list[str]): List of preview image URLs for each layout (used by the UI for template previews)  
    - `description` (str): Template description  
    - `layout_count` (int): Number of layouts in the template  
    - `created_at` (str): ISO timestamp of template creation  
- `GET /templates/load/<template_name>`: Load a template's configuration by name (returns the enhanced JSON schema).

All endpoints use Pydantic validation and return clear error messages for invalid input or processing errors. The backend logic is fully modular, using `TemplateAnalyzer` and `TemplateProcessor` for all template operations.
## Additional Notes
- Ensure that the required permissions are granted for the application to access SharePoint and Microsoft Graph.
- The application uses Microsoft Graph API for authentication and data retrieval/upload.
- The template-based PowerPoint generation process uses the mappings defined in the template's JSON configuration file (`templates_data/*.json`).

## Troubleshooting
- If you encounter issues with the application, please check the logs for error messages.
- If the environment variables are not set correctly, the application may not function as expected.

## Contact
For any questions or further assistance, please contact the developer.

## Development

### File Structure Details
```
Powerpoint_automate/
├── .clinerules            # Project-specific rules
├── .gitignore             # Git ignore rules
├── App_main.py            # Main application entry point
├── Base.py                # Core functionality
├── graph_ppt_handler.py   # PowerPoint generation logic
├── oauth_login.py         # Microsoft Graph authentication
├── ppt_utils.py           # PowerPoint utilities
├── product_model.py       # Product data models
├── requirements.txt       # Python dependencies
├── runtime.txt            # Runtime configuration
├── static/                # Static assets
│   ├── css/               # CSS files
│   ├── images/            # Image assets
│   ├── js/                # JavaScript files
│   └── temp_layouts/      # Temporary layout files
├── templates/             # HTML templates (including templates.html for UI)
├── templates_data/        # Stores uploaded .pptx templates and their .json configurations
├── template_analyzer.py   # Analyzes PPTX layouts
├── template_models.py     # Pydantic models for template JSON schema
├── template_processor.py  # Processes templates to generate presentations
└── Test/                  # Test files and data
    ├── test_template_analyzer.py
    ├── test_template_models.py
    └── test_template_processor.py
```

### Testing
To run all tests:
```bash
python -m pytest
```

#### Template Management Endpoint Tests
Unit tests for the main template management API endpoints in `App_main.py` are provided in:
- `tests/test_app_main.py`

These tests cover:
- `/templates` (GET): List templates
- `/templates/upload` (POST): Upload PPTX template (expected, edge, and failure cases)
- `/templates/save` (POST): Save template config (expected, edge, and failure cases)
- `/templates/load` (GET): Load template config (expected, edge, and failure cases)
- `/templates/delete/<template_name>` (DELETE): Delete template (expected, edge, and failure cases)

All tests use Flask's test client and Pytest, and are designed to run in isolation using a temporary directory.

Other tests should cover:
- Template analysis (`template_analyzer.py`)
- Template configuration models (`template_models.py`)
- Template-based presentation generation (`template_processor.py`)
- SharePoint integration (`graph_ppt_handler.py`)
- Authentication flow (`oauth_login.py`)
- Data model validation (`product_model.py`)

### Contribution Guidelines
1. Create a new branch for your changes
2. Follow PEP8 style guidelines
3. Add unit tests for new functionality
4. Update documentation (README.md, TASK.md)
5. Submit a pull request for review

### Supabase Product Data Handling
- The `ProductCreate` Pydantic model includes a `last_updated` timestamp.
- This field is **optional** during product creation.
- If `last_updated` is missing or `None` when creating a product, the system automatically sets it to the current UTC time.
- This ensures all product records have a consistent timestamp, even if the source data lacks this field.

### Roadmap
- [ ] Improve template management system
- [ ] Add batch processing capability
- [ ] Implement caching for product data
- [ ] Add support for custom themes

## Deployment
- [EC2 Deployment Plan](EC2_DEPLOYMENT.md)
