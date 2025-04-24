import os
import requests
import tempfile
import base64
import uuid # Added for unique filenames
from pptx import Presentation
from pptx.util import Inches, Pt # Import Pt
# Keep necessary pptx imports if needed by TemplateProcessor indirectly
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.picture import Picture
from pptx.shapes.graphfrm import GraphicFrame
from pptx.table import Table
from pptx.shapes.autoshape import Shape

# Remove create_product_card import if no longer used elsewhere
# from Main_app import create_product_card
from Main_app import extract_product_ids # Keep if used in main or elsewhere
from oauth_login import GraphAuthenticator
from io import BytesIO
from dotenv import load_dotenv
import time
from requests.exceptions import HTTPError
from typing import Tuple, Optional, List, Dict, Any # Added List, Dict, Any
import json
from flask import current_app # Added to get app context for path

# Import TemplateProcessor and related models/functions
from template_processor import TemplateProcessor
from product_model import ProductModel
from Base import fetch_product_data # Assuming fetch_product_data returns API dict

def extract_error_message(response_text):
    try:
        error_data = json.loads(response_text)  # Convert string to dictionary
        return error_data.get("error", {}).get("message", "Unknown error occurred")
    except json.JSONDecodeError:
        # If response is not JSON, return the raw text or a generic message
        return response_text if isinstance(response_text, str) else "Unknown error occurred"

class GraphPowerPointHandler:
    def __init__(self, auth: GraphAuthenticator = None):
        """Initialize with GraphAuthenticator instance."""
        load_dotenv()
        self.auth = auth or GraphAuthenticator()

    def ensure_authenticated(self) -> bool:
        """Ensure we have valid authentication."""
        print("Checking authentication status...")
        if not self.auth.headers:
            print("No auth headers found, attempting authentication...")
            return self.auth.authenticate()
        elif self.auth.is_token_expired():
            print("Token is expired, attempting refresh...")
            return self.auth.ensure_valid_token()
        print("Authentication is valid")
        return True

    def encode_sharing_url(self, sharing_url: str) -> str:
        """Encode a sharing URL to a base64 string for the /shares/ API."""
        url_bytes = sharing_url.encode('ascii')
        base64_bytes = base64.b64encode(url_bytes)
        base64_string = base64_bytes.decode('ascii')
        return f"u!{base64_string.rstrip('=').replace('/', '_').replace('+', '-')}"

    def download_shared_file(self, sharing_url: str) -> Optional[str]:
        """Download a file using a sharing URL."""
        # Keep the download logic exactly as provided by the user
        if not self.ensure_authenticated():
            return None

        try:
            encoded_url = self.encode_sharing_url(sharing_url)
            print(f"Encoded sharing URL: {encoded_url}")

            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()

            content_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem/content"
            response = requests.get(content_url, headers=self.auth.headers)
            response.raise_for_status()

            # Check if content looks like PPTX before saving
            if not response.content.startswith(b'PK\x03\x04'):
                 error_preview = response.content[:500].decode('utf-8', errors='ignore')
                 print(f"Error: Downloaded content does not appear to be a valid PPTX file. Preview: '{error_preview}'")
                 return None

            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
            temp_file.write(response.content)
            temp_file.close()
            print(f"PowerPoint file downloaded successfully to {temp_file.name}")
            return temp_file.name

        except requests.exceptions.RequestException as e:
            print(f"Error downloading file: {str(e)}")
            if hasattr(e, 'response') and e.response is not None:
                 print(f"Response details: {e.response.text}")
            return None
        except Exception as e:
             print(f"Unexpected error during download: {str(e)}")
             return None

    # --- Modified function signature and logic ---
    def append_product_data_to_ppt(self,
                                   sharing_url: str,
                                   template_config: dict, # Accept template config dict
                                   product_data: List[ProductModel], # Accept list of ProductModel
                                   presentation_title: Optional[str] = None, # Keep optional title
                                   selected_layout_name: Optional[str] = None # <-- Add selected layout name
                                   ) -> Tuple[bool, Optional[str], Optional[str], Optional[List[Dict[str, Any]]]]:
        """
        Downloads a presentation, populates it using TemplateProcessor with a specific layout, and uploads.
        If upload fails due to lock (423), saves locally and returns the path.
        Keeps the original download/upload logic provided by the user.
        Returns success status, error message/status ('locked'), local file path (if locked), and catalog product data.
        """
        max_retries = 3 # Use retries from user-provided code
        retry_delay = 2 # Use delay from user-provided code
        temp_save_dir = "temp_generated_files" # Directory to save locked files

        def refresh_auth():
            # Keep refresh_auth logic exactly as provided by the user
            try:
                return self.auth.authenticate()
            except Exception:
                return False

        catalog_products_result: Optional[List[Dict[str, Any]]] = None # Initialize catalog data return value

        if not self.ensure_authenticated():
            return False, "Initial authentication failed", None

        try:
            encoded_url = self.encode_sharing_url(sharing_url)

            def get_drive_item():
                # Keep get_drive_item logic exactly as provided by the user
                for attempt in range(max_retries):
                    try:
                        share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
                        response = requests.get(share_api_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.json()
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            if not refresh_auth():
                                return None
                            continue
                        raise
                return None

            drive_item = get_drive_item()
            if not drive_item:
                return False, "Failed to get drive item after retries", None

            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')

            if not drive_id or not item_id:
                return False, "Could not determine drive ID or item ID", None

            def get_fresh_etag():
                 # Keep get_fresh_etag logic exactly as provided by the user
                for attempt in range(max_retries):
                    try:
                        content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}"
                        response = requests.get(content_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.json().get('eTag', '')
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            if not refresh_auth():
                                return None
                            continue
                        raise
                return None

            def upload_with_retry(pptx_bytes, attempt=1):
                 # Keep upload_with_retry logic exactly as provided by the user
                try:
                    etag = get_fresh_etag()
                    if not etag:
                        # Changed error message slightly for clarity
                        return False, "Failed to get fresh ETag before upload"

                    headers = self.auth.headers.copy()
                    headers.update({
                        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        "If-Match": etag
                    })

                    upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
                    print(f"Upload attempt {attempt} with ETag: {etag}") # Added log
                    response = requests.put(upload_url, headers=headers, data=pptx_bytes)
                    response.raise_for_status()
                    print(f"Upload successful (Status: {response.status_code}).") # Added log
                    return True, None, None # Success: no error, no local path

                except requests.exceptions.HTTPError as e:
                    status_code = e.response.status_code if hasattr(e.response, 'status_code') else 0
                    response_text = e.response.text if hasattr(e.response, 'text') else str(e)

                    if "InvalidAuthenticationToken" in response_text:
                        if refresh_auth():
                            if attempt < 2: # Retry only once on auth failure
                                print("Retrying upload after auth refresh...")
                                return upload_with_retry(pptx_bytes, attempt + 1)
                            else:
                                return False, "Authentication token expired and refresh failed during upload retry", None
                        return False, "Authentication token expired and refresh failed", None

                    # Check for retryable errors (including 423 lock) within retry limit
                    if attempt < max_retries:
                        if "ETag" in response_text or "locked" in response_text.lower() or status_code in [409, 423]:
                            print(f"Upload attempt {attempt} failed ({status_code}). Retrying in {retry_delay}s...")
                            time.sleep(retry_delay)
                            return upload_with_retry(pptx_bytes, attempt + 1)

                    # --- Final failure after retries ---
                    error_msg = extract_error_message(response_text)
                    print(f"Upload failed after {max_retries} attempts. Status: {status_code}, Error: {error_msg}")

                    # *** Check specifically for 423 Lock Error on final attempt ***
                    if status_code == 423:
                        try:
                            # Create directory if it doesn't exist relative to app root
                            save_dir_path = os.path.join(current_app.root_path, temp_save_dir)
                            os.makedirs(save_dir_path, exist_ok=True)

                            # Generate unique filename
                            unique_id = uuid.uuid4()
                            local_filename = f"generated_{unique_id}.pptx"
                            local_file_path = os.path.join(save_dir_path, local_filename)

                            # Save the bytes to the local file
                            with open(local_file_path, 'wb') as f:
                                f.write(pptx_bytes)

                            print(f"File locked (423). Saved generated presentation locally to: {local_file_path}")
                            # Return specific status and the relative path for download route
                            return False, "locked", os.path.join(temp_save_dir, local_filename), None # Indicate lock and provide path

                        except Exception as save_local_e:
                            print(f"Error saving locked file locally: {save_local_e}")
                            # Fallback to generic upload error if local save fails
                            return False, f"Upload failed (locked) and local save failed: {save_local_e}", None
                    else:
                        # Return generic upload failure for other errors
                        return False, f"Upload failed: {error_msg}", None

                except Exception as upload_e: # Catch other potential upload errors
                     print(f"Unexpected error during upload: {upload_e}")
                     return False, f"Unexpected error during upload: {str(upload_e)}", None


            def get_file_content():
                 # Keep get_file_content logic exactly as provided by the user
                for attempt in range(max_retries):
                    try:
                        content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
                        response = requests.get(content_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.content
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            if not refresh_auth():
                                return None
                            continue
                        raise # Re-raise other HTTP errors
                return None

            # --- Get File Content ---
            print("Downloading presentation content...")
            file_content = get_file_content()
            if not file_content:
                return False, "Failed to retrieve file content", None

            # --- Load Target Presentation ---
            print("Loading presentation from downloaded content...")
            try:
                # Check if content looks like PPTX before loading
                if not file_content.startswith(b'PK\x03\x04'):
                    error_preview = file_content[:500].decode('utf-8', errors='ignore')
                    return False, f"Downloaded content does not appear to be a valid PPTX file. Preview: '{error_preview}'", None
                prs = Presentation(BytesIO(file_content))
            except Exception as load_e:
                 print(f"Error loading presentation from bytes: {load_e}")
                 return False, f"Failed to load presentation content: {str(load_e)}", None


            # --- Populate Slides using TemplateProcessor and capture catalog data ---
            # --- Populate Slides using TemplateProcessor and capture catalog data ---
            try:
                print(f"Processing template '{template_config.get('template_name', 'Unknown')}' onto presentation using layout '{selected_layout_name}'...")
                processor = TemplateProcessor(template_config_dict=template_config)
                # Capture the returned catalog data, passing the selected layout name
                catalog_products_result = processor.populate_presentation_direct(
                    target_prs=prs,
                    product_data=product_data,
                    presentation_title=presentation_title,
                    selected_layout_name=selected_layout_name # <-- Pass it here
                )
                print(f"Successfully processed template onto presentation. Generated {len(catalog_products_result)} catalog entries.")
            except Exception as processing_e:
                 import traceback
                 print(f"ERROR during template processing: {processing_e}")
                 print(traceback.format_exc())
                 return False, f"Failed during template processing: {processing_e}", None

            # --- Save Modified Presentation to Bytes ---
            print("Saving modified presentation to memory buffer...")
            try:
                pptx_bytes_io = BytesIO()
                prs.save(pptx_bytes_io)
                pptx_bytes = pptx_bytes_io.getvalue() # Get bytes from buffer
            except Exception as save_e:
                 print(f"Error saving presentation to buffer: {save_e}")
                 return False, f"Failed to save modified presentation: {str(save_e)}", catalog_products_result # Return catalog data even on save error? Maybe None is better. Let's return None on save error.
                 # return False, f"Failed to save modified presentation: {str(save_e)}", None

            # --- Upload Modified Bytes ---
            print("Attempting to upload modified presentation...")
            # Increase delay significantly to allow SharePoint lock release
            #print("Introducing a 5-second delay before upload...")
            #time.sleep(5)
            # Pass catalog data through upload_with_retry's return
            # upload_with_retry now returns (bool, Optional[str], Optional[str], Optional[Any]) - the last None is unused here but needed for unpacking
            upload_success, upload_status_msg, local_save_path, _ = upload_with_retry(pptx_bytes) # Unpack 4 values
            # Return all values: success, status/error, local_path (if any), catalog data
            return upload_success, upload_status_msg, local_save_path, catalog_products_result

        except Exception as e:
            import traceback
            print(f"Unhandled error in append_product_data_to_ppt: {str(e)}")
            traceback.print_exc()
            return False, f"Unhandled error: {str(e)}", None, None # Ensure 4 values are returned


    # --- Keep other methods as provided by user ---
    def upload_file_to_shared_location(self, local_file_path: str, sharing_url: str) -> bool:
        """Upload a file back to the shared location."""
        # (Keep original implementation from user code)
        if not self.ensure_authenticated():
            return False

        try:
            encoded_url = self.encode_sharing_url(sharing_url)
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID")
                return False
            upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
            with open(local_file_path, 'rb') as file_content:
                response = requests.put(upload_url, headers=self.auth.headers, data=file_content)
                response.raise_for_status()
            return True
        except requests.exceptions.RequestException as e:
            print(f"Error uploading file: {str(e)}")
            if hasattr(e.response, 'text'): print(f"Response details: {e.response.text}")
            return False

    def upload_file_to_onedrive(self, local_file_path: str, folder_link: str) -> bool:
        """Upload a file to OneDrive using the Graph API."""
        # (Keep original implementation from user code)
        if not self.ensure_authenticated(): return False
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID")
                return False
            upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}:/{os.path.basename(local_file_path)}:/content"
            with open(local_file_path, 'rb') as file_content:
                response = requests.put(upload_url, headers=self.auth.headers, data=file_content)
                response.raise_for_status()
            return True
        except requests.exceptions.RequestException as e:
            print(f"Error uploading file: {str(e)}")
            if hasattr(e.response, 'text'): print(f"Response details: {e.response.text}")
            return False

    def List_files_in_onedrive(self, folder_link: str) -> list:
        """ List filenames from a OneDrive shared folder sorted by modification date (oldest to newest). """
        # (Keep original implementation from user code)
        if not self.ensure_authenticated():
            print("Authentication failed.")
            return []
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID.")
                return []
            files_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/children?$orderby=lastModifiedDateTime asc"
            response = requests.get(files_url, headers=self.auth.headers)
            response.raise_for_status()
            files_data = response.json()
            files_list = [{"name": file["name"], "modified_time": file["lastModifiedDateTime"]} for file in files_data.get("value", [])]
            if not files_list:
                print("No files found in the folder.")
                return []
            files_list.sort(key=lambda x: x["modified_time"])
            return [file["name"] for file in files_list]
        except requests.exceptions.RequestException as e:
            print(f"Error fetching folder contents: {str(e)}")
            return []

    def get_file_content_from_onedrive(self, folder_link: str, file_name: str) -> Optional[dict]:
        """
        Retrieve JSON data from a file stored in a OneDrive shared folder.
        """
        # (Keep original implementation from user code)
        if not self.ensure_authenticated():
            print("Authentication failed.")
            return None
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            folder_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            if not drive_id or not folder_id:
                print("Could not determine drive ID or folder ID.")
                return None
            files_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}/children"
            response = requests.get(files_url, headers=self.auth.headers)
            response.raise_for_status()
            files_data = response.json()
            file_id = None
            for file in files_data.get("value", []):
                if file["name"] == file_name:
                    file_id = file["id"]
                    break
            if not file_id:
                print(f"File '{file_name}' not found in the folder.")
                return None
            content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{file_id}/content"
            response = requests.get(content_url, headers=self.auth.headers)
            response.raise_for_status()
            # Ensure content is treated as JSON
            try:
                return response.json()
            except json.JSONDecodeError:
                 print(f"Error: Content of '{file_name}' is not valid JSON.")
                 return None
        except requests.exceptions.RequestException as e:
            print(f"Error fetching file content: {str(e)}")
            return None
        except Exception as e:
             print(f"Unexpected error getting file content: {str(e)}")
             return None


# --- Updated main function for TemplateProcessor workflow ---
def main():
    # Initialize handler
    handler = GraphPowerPointHandler()
    print(f"Initial Access Token (might be None): {handler.auth.access_token}")

    # Ensure authentication
    if not handler.ensure_authenticated():
        print("Authentication failed")
        return

    try:
        # Get sharing URL
        print("\nEnter the sharing URL for the PowerPoint file:")
        sharing_url = input("Sharing URL: ")

        # Get product URLs
        print("\n Enter product URLs (one per line, press Enter twice when done):")
        urls = []
        while True:
            line = input()
            if not line: break
            urls.append(line)

        urls_text = "\n".join(urls)
        product_ids = extract_product_ids(urls_text)
        print(f"Extracted {len(product_ids)} product IDs: {product_ids}")

        # --- Fetch Product Data as ProductModel objects ---
        print("Fetching product data...")
        product_models: List[ProductModel] = []
        for pid in product_ids:
            api_data = fetch_product_data(pid) # Fetch raw API data
            if api_data:
                try:
                    # Convert API data to ProductModel
                    product = ProductModel.from_api_data(api_data)
                    product_models.append(product)
                    print(f"Successfully fetched and parsed product {pid}")
                except Exception as e:
                    print(f"Warning: Failed to parse product model for {pid}: {e}")
            else:
                 print(f"Warning: Failed to fetch data for product {pid}. Skipping.")
        print(f"Successfully prepared data for {len(product_models)} products.")
        # --- End Fetch Product Data ---

        # Ask for slide title (presentation title for TemplateProcessor)
        presentation_title = input("\nEnter a title for the presentation/slides (leave empty for default): ") or None

        # --- Load Template Configuration ---
        # Assuming the config file is named based on the template
        template_name = "PPT TEMPLATE - PROJECT REQUESTS1" # Example template name
        config_file_path = os.path.join("templates_data", f"{template_name}.json")
        template_config = None
        if os.path.exists(config_file_path):
             try:
                 with open(config_file_path, "r") as f:
                     template_config = json.load(f)
                 print(f"Loaded template configuration from {config_file_path}")
             except Exception as e:
                  print(f"Error loading template configuration '{config_file_path}': {e}")
                  return # Cannot proceed without config
        else:
             print(f"Error: Template configuration file not found at {config_file_path}")
             return # Cannot proceed without config
        # --- End Load Template Configuration ---


        # --- Call the modified append function ---
        success, msg,catalog_data = handler.append_product_data_to_ppt(
            sharing_url=sharing_url,
            template_config=template_config, # Pass the loaded config dict
            product_data=product_models,     # Pass the list of ProductModel objects
            presentation_title=presentation_title, # Pass the catalog data
            selected_layout_name="4Product"
        )
        # --- End Call ---

        if success:
            print(f"\nSuccessfully updated the shared presentation using template '{template_name}'")
        elif success and catalog_data:
            print(f"\nCatalog data generated: {catalog_data}")
        else:
            print(f"\nFailed to update the presentation. Error: {msg}")

    except Exception as e:
        print(f"An error occurred in main: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
