import os
import requests
import tempfile
import base64
from pptx import Presentation
from pptx.util import Inches
from Main_app import create_product_card, extract_product_ids, fetch_product_data
from oauth_login import GraphAuthenticator
from io import BytesIO
from dotenv import load_dotenv
import time
from requests.exceptions import HTTPError
from typing import Tuple, Optional
import json
from datetime import datetime
# Import necessary functions/classes
from ppt_utils import create_catalog_product_data
# Remove import from test_ppt_generator
# from test_ppt_generator import create_product_presentation
from template_processor import TemplateProcessor # Import the new processor

def extract_error_message(response_text):
    try:
        error_data = json.loads(response_text)  # Convert string to dictionary
        return error_data.get("error", {}).get("message", "Unknown error occurred")
    except json.JSONDecodeError:
        return "Unknown error occurred"

#Catalog Creation Function 
        
class GraphPowerPointHandler:
    def __init__(self, auth: GraphAuthenticator = None):
        """Initialize with GraphAuthenticator instance."""
        load_dotenv()
        self.auth = auth or GraphAuthenticator()
    
    def ensure_authenticated(self) -> bool:
        """Ensure we have valid authentication."""
        print("Checking authentication status...")  # Debug print
        if not self.auth.headers:
            print("No auth headers found, attempting authentication...")  # Debug print
            return self.auth.authenticate()
        elif self.auth.is_token_expired():
            print("Token is expired, attempting refresh...")  # Debug print
            return self.auth.ensure_valid_token()
        print("Authentication is valid")  # Debug print
        return True
    
    def encode_sharing_url(self, sharing_url: str) -> str:
        """Encode a sharing URL to a base64 string for the /shares/ API."""
        url_bytes = sharing_url.encode('ascii')
        base64_bytes = base64.b64encode(url_bytes)
        base64_string = base64_bytes.decode('ascii')
        return f"u!{base64_string.rstrip('=').replace('/', '_').replace('+', '-')}"
    
    def download_shared_file(self, sharing_url: str) -> str:
        """Download a file using a sharing URL."""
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
            
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
            temp_file.write(response.content)
            temp_file.close()
            print(f"PowerPoint file downloaded successfully to {temp_file.name}")
            return temp_file.name
            
        except requests.exceptions.RequestException as e:
            print(f"Error downloading file: {str(e)}")
            return None

    # Modified function signature to accept template_name
    def append_product_data_to_ppt(self, sharing_url: str, product_ids: list, template_name: str, slide_title: str = None, create_catalog: bool = False) -> Tuple[bool, Optional[str], list]:
        """
        Generates a presentation using a template and product data, then uploads it
        to replace the file at the sharing URL.
        """
        max_retries = 3
        retry_delay = 2  # seconds

        def refresh_auth():
            try:
                return self.auth.authenticate()
            except Exception:
                return False

        if not self.ensure_authenticated():
            return False, "Initial authentication failed",[]

        try:
            encoded_url = self.encode_sharing_url(sharing_url)

            def get_drive_item():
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
                return False, "Failed to get drive item after retries",[]

            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')

            if not drive_id or not item_id:
                return False, "Could not determine drive ID or item ID",[]

            def get_fresh_etag():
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
                try:
                    etag = get_fresh_etag()
                    if not etag:
                        return False, "Failed to get fresh ETag",[]

                    headers = self.auth.headers.copy()
                    headers.update({
                        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        "If-Match": etag
                    })

                    upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
                    response = requests.put(upload_url, headers=headers, data=pptx_bytes)
                    response.raise_for_status()
                    return True, None,catalog_products

                except requests.exceptions.HTTPError as e:
                    if "InvalidAuthenticationToken" in str(e.response.text):
                        if refresh_auth():
                            return upload_with_retry(pptx_bytes, attempt)
                        return False, "Authentication token expired and refresh failed",[]

                    if attempt < max_retries:
                        if "ETag" in str(e.response.text):
                            time.sleep(retry_delay)
                            return upload_with_retry(pptx_bytes, attempt + 1)
                        elif "locked" in str(e.response.text).lower():
                            time.sleep(retry_delay)
                            return upload_with_retry(pptx_bytes, attempt + 1)
            

                    return False,  f"Upload failed: {extract_error_message(e.response.text)}",[]

            def get_file_content():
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
                        raise
                return None

            file_content = get_file_content()
            if not file_content:
                # No need to download if using TemplateProcessor, it loads from local path
                print("Warning: Could not download original file, but proceeding with template generation.")
                # return False, "Failed to retrieve file content",[] # Old logic

            # --- Use TemplateProcessor ---
            catalog_products = [] # Initialize catalog products list
            try:
                # Construct path to the template config JSON
                # Assuming the script runs from the project root where templates_data is located
                config_path = os.path.join("templates_data", f"{template_name}.json")
                if not os.path.exists(config_path):
                     return False, f"Template configuration '{template_name}.json' not found.", []

                # Initialize the processor
                processor = TemplateProcessor(config_path=config_path)

                # Generate the presentation in memory
                # Create a temporary file path for the output
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pptx") as temp_output:
                    output_path = temp_output.name

                print(f"Generating presentation using template '{template_name}' to temp file: {output_path}")
                success = processor.generate_presentation(
                    product_ids=product_ids,
                    output_path=output_path,
                    presentation_title=slide_title
                )

                if not success:
                    # Clean up temp file on failure
                    if os.path.exists(output_path):
                        os.remove(output_path)
                    return False, f"TemplateProcessor failed to generate presentation for template '{template_name}'.", []

                # Read the generated bytes from the temporary file
                with open(output_path, 'rb') as f:
                    pptx_bytes = f.read()

                # Clean up the temporary file
                os.remove(output_path)
                print(f"Successfully generated presentation bytes using template '{template_name}'.")

                # TODO: Implement catalog creation logic if needed based on TemplateProcessor results
                # For now, catalog_products remains empty as TemplateProcessor doesn't return it directly.
                if create_catalog:
                     print("Warning: Catalog creation from TemplateProcessor not yet implemented.")


            except Exception as e:
                 # Clean up temp file if it exists after an error
                 if 'output_path' in locals() and os.path.exists(output_path):
                     try:
                         os.remove(output_path)
                     except Exception as cleanup_e:
                          print(f"Warning: Failed to clean up temp file {output_path}: {cleanup_e}")
                 import traceback
                 traceback.print_exc() # Print full traceback for debugging
                 return False, f"Error during template processing: {str(e)}", []
            # --- End TemplateProcessor ---

            # Upload the generated bytes
            return upload_with_retry(pptx_bytes) # Pass generated bytes

        except requests.exceptions.HTTPError as e:
            error_msg = f"HTTP error: {extract_error_message(e.response.text)}" if hasattr(e, 'response') else str(e)
            return False, error_msg, []
        except Exception as e:
            return False, f"Unhandled error: {str(e)}", []
    

    
    def upload_file_to_shared_location(self, local_file_path: str, sharing_url: str) -> bool:
        """Upload a file back to the shared location."""
        if not self.ensure_authenticated():
            return False
            
        try:
            encoded_url = self.encode_sharing_url(sharing_url)
            
            # Get the drive item info
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            
            # Get item ID and drive ID
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID")
                return False
            
            # Upload content to replace the file
            upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
            
            with open(local_file_path, 'rb') as file_content:
                response = requests.put(
                    upload_url,
                    headers=self.auth.headers,
                    data=file_content
                )
                response.raise_for_status()
            
            return True
            
        except requests.exceptions.RequestException as e:
            print(f"Error uploading file: {str(e)}")
            if hasattr(e.response, 'text'):
                print(f"Response details: {e.response.text}")
            return False
    
    def upload_file_to_onedrive(self, local_file_path: str, folder_link: str) -> bool:
        """Upload a file to OneDrive using the Graph API."""
        if not self.ensure_authenticated():
            return False
            
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            # Get the drive item info for the folder
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()
            
            # Get item ID and drive ID
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID")
                return False
            
            # Upload content to the specified folder
            upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}:/{os.path.basename(local_file_path)}:/content"
            
            with open(local_file_path, 'rb') as file_content:
                response = requests.put(
                    upload_url,
                    headers=self.auth.headers,
                    data=file_content
                )
                response.raise_for_status()
            return True
            
        except requests.exceptions.RequestException as e:
            print(f"Error uploading file: {str(e)}")
            if hasattr(e.response, 'text'):
                print(f"Response details: {e.response.text}")
            return False
    def List_files_in_onedrive(self, folder_link: str) -> list:
        """ List filenames from a OneDrive shared folder sorted by modification date (oldest to newest). """
        
        if not self.ensure_authenticated():
            print("Authentication failed.")
            return []

        try:
            encoded_url = self.encode_sharing_url(folder_link)

            # Get the folder's drive item info
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()

            # Extract drive ID and folder ID
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')

            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID.")
                return []

            # API request to get all files inside the folder, sorted by last modified date
            files_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/children?$orderby=lastModifiedDateTime asc"
            response = requests.get(files_url, headers=self.auth.headers)
            response.raise_for_status()
            files_data = response.json()

            # Extract and return filenames in sorted order
            files_list = [
                {
                    "name": file["name"], 
                    "modified_time": file["lastModifiedDateTime"]
                } 
                for file in files_data.get("value", [])
            ]

            if not files_list:
                print("No files found in the folder.")
                return []

            # Sort files by modified time (oldest to newest)
            files_list.sort(key=lambda x: x["modified_time"])

            # Return only filenames in order
            return [file["name"] for file in files_list]

        except requests.exceptions.RequestException as e:
            print(f"Error fetching folder contents: {str(e)}")
            return []
    def get_file_content_from_onedrive(self, folder_link: str, file_name: str) -> dict:
        """
        Retrieve JSON data from a file stored in a OneDrive shared folder.
        Args:
            folder_link (str): The shared OneDrive folder link.
            file_name (str): The name of the file to fetch.
        Returns:
            dict: JSON data parsed from the file content or None if an error occurs.
        """

        if not self.ensure_authenticated():
            print("Authentication failed.")
            return None

        try:
            # Encode the folder link for Microsoft Graph API
            encoded_url = self.encode_sharing_url(folder_link)

            # Step 1: Get folder metadata (drive ID & folder ID)
            share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
            response = requests.get(share_api_url, headers=self.auth.headers)
            response.raise_for_status()
            drive_item = response.json()

            # Extract drive ID and folder ID
            folder_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')

            if not drive_id or not folder_id:
                print("Could not determine drive ID or folder ID.")
                return None

            # Step 2: Find the file inside the folder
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

            # Step 3: Fetch file content
            content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{file_id}/content"
            response = requests.get(content_url, headers=self.auth.headers)
            response.raise_for_status()

            # Step 4: Parse and return JSON
            return response.json()

        except requests.exceptions.RequestException as e:
            print(f"Error fetching file content: {str(e)}")
            return None

    

def main():

    # Initialize handler
    handler = GraphPowerPointHandler()
    print(handler.auth.access_token)
    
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
            if not line:
                break
            urls.append(line)
        
        urls_text = "\n".join(urls)
        product_ids = extract_product_ids(urls_text)
        print(f"Extracted {len(product_ids)} product IDs")
        
        # Ask for slide title
        slide_title = input("\nEnter a title for the new slides (leave empty for no title): ")
        
        # Ask for template name
        template_name = input("\nEnter the template name to use (e.g., PPT TEMPLATE - PROJECT REQUESTS1): ")

        # Append slides directly to the shared presentation using the specified template
        success, msg, catalog = handler.append_product_data_to_ppt(
            sharing_url=sharing_url,
            product_ids=product_ids,
            template_name=template_name, # Pass template name
            slide_title=slide_title
            # create_catalog=False # Catalog creation needs rework with TemplateProcessor
        )
        if success:
            print(f"Successfully generated and uploaded presentation using template '{template_name}'")
            print(f"Catalog data: {len(catalog)} products")
        else:
            print("Failed to update the presentation",msg)
            
    except Exception as e:
        print(f"An error occurred: {str(e)}")

if __name__ == "__main__":
    main()
