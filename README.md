<<<<<<< HEAD
# PowerPoint Product Catalog Generator

This application automatically generates PowerPoint presentations from product data, with support for SharePoint integration.

## Features
- Fetches product data from API
- Creates formatted product cards with images and pricing
- Supports SharePoint integration for file storage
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
   pip install python-pptx
   pip install msal
   pip install python-dotenv
   pip install requests
   pip install Pillow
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
- `graph_ppt_handler.py`: PowerPoint generation and SharePoint integration
- `oauth_login.py`: Microsoft Graph authentication
- `Base.py`: Core functionality and utilities

## Additional Notes
- Ensure that the required permissions are granted for the application to access SharePoint and Microsoft Graph.
- The application uses Microsoft Graph API for authentication and data retrieval.
- The PowerPoint generation process involves creating product cards and converting pricing tables to images.
- The application supports SharePoint integration for storing generated presentations.

## Troubleshooting
- If you encounter issues with the application, please check the logs for error messages.
- If the environment variables are not set correctly, the application may not function as expected.

## Contact
For any questions or further assistance, please contact the developer.

