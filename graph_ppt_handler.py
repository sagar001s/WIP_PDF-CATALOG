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
import traceback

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
    
    def append_product_data_to_ppt(self, sharing_url: str, product_ids: list, slide_title: str = None) -> bool:
        """Append product data directly to a shared PowerPoint file."""
        max_retries = 3
        retry_delay = 2  # seconds
        
        def refresh_auth():
            """Refresh authentication and return True if successful"""
            try:
                return self.auth.authenticate()
            except Exception as e:
                print(f"Authentication failed: {str(e)}")
                return False
        
        # Initial authentication check
        if not self.ensure_authenticated():
            print("Initial authentication failed")
            return False
        
        try:
            encoded_url = self.encode_sharing_url(sharing_url)
            
            # Get the drive item info with retry and auth refresh
            def get_drive_item():
                for attempt in range(max_retries):
                    try:
                        share_api_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_url}/driveItem"
                        response = requests.get(share_api_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.json()
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            print(f"Token expired on attempt {attempt + 1}, refreshing...")
                            if not refresh_auth():
                                return None
                            continue
                        raise
                return None
            
            drive_item = get_drive_item()
            if not drive_item:
                print("Failed to get drive item after retries")
                return False
            
            # Get item ID and drive ID
            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')
            
            if not drive_id or not item_id:
                print("Could not determine drive ID or item ID")
                return False
            
            def get_fresh_etag():
                """Get a fresh ETag for the file with auth refresh"""
                for attempt in range(max_retries):
                    try:
                        content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}"
                        response = requests.get(content_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.json().get('eTag', '')
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            print(f"Token expired while getting ETag, refreshing...")
                            if not refresh_auth():
                                return None
                            continue
                        raise
                return None
            
            def upload_with_retry(pptx_bytes, attempt=1):
                """Try to upload the file with retry logic and auth refresh"""
                try:
                    # Get a fresh ETag before each upload attempt
                    etag = get_fresh_etag()
                    if not etag:
                        print("Failed to get fresh ETag")
                        return False
                    
                    headers = self.auth.headers.copy()
                    headers.update({
                        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        "If-Match": etag
                    })
                    
                    upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
                    response = requests.put(upload_url, headers=headers, data=pptx_bytes)
                    response.raise_for_status()
                    return True
                    
                except requests.exceptions.HTTPError as e:
                    if "InvalidAuthenticationToken" in str(e.response.text):
                        if refresh_auth():
                            return upload_with_retry(pptx_bytes, attempt)
                        return False
                        
                    if attempt < max_retries:
                        if "ETag" in str(e.response.text):
                            print(f"ETag mismatch on attempt {attempt}, retrying in {retry_delay} seconds...")
                            time.sleep(retry_delay)
                            return upload_with_retry(pptx_bytes, attempt + 1)
                        elif "locked" in str(e.response.text).lower():
                            print(f"File is locked on attempt {attempt}, retrying in {retry_delay} seconds...")
                            time.sleep(retry_delay)
                            return upload_with_retry(pptx_bytes, attempt + 1)
                    raise
            
            # Get the file content with auth refresh
            def get_file_content():
                for attempt in range(max_retries):
                    try:
                        content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
                        response = requests.get(content_url, headers=self.auth.headers)
                        response.raise_for_status()
                        return response.content
                    except requests.exceptions.HTTPError as e:
                        if "InvalidAuthenticationToken" in str(e.response.text):
                            print(f"Token expired while getting file content, refreshing...")
                            if not refresh_auth():
                                return None
                            continue
                        raise
                return None
            
            file_content = get_file_content()
            if not file_content:
                print("Failed to get file content")
                return False
            
            # Process the presentation
            try:
                prs = Presentation(BytesIO(file_content))
                
                # Store default font sizes from the template/theme
                default_font_sizes = {}
                if prs.slides:
                    for shape in prs.slides[0].shapes:
                        if hasattr(shape, 'text_frame'):
                            for paragraph in shape.text_frame.paragraphs:
                                for run in paragraph.runs:
                                    if run.font.size:
                                        default_font_sizes[shape.name] = run.font.size
                
                # Add products to slides
                max_products_per_slide = 4
                positions = [(Inches(0.5) + Inches(i * 3.3), Inches(1.5)) for i in range(max_products_per_slide)]
                
                for idx, product_id in enumerate(product_ids):
                    if idx % max_products_per_slide == 0:
                        # Find the Title Only layout
                        title_only_layout = None
                        for layout in prs.slide_layouts:
                            if layout.name == 'Title Only':
                                title_only_layout = layout
                                break
                        
                        if not title_only_layout:
                            title_only_layout = prs.slide_layouts[5]
                            print("Title Only layout not found, using fallback layout")
                        
                        slide = prs.slides.add_slide(title_only_layout)
                        if slide_title and hasattr(slide, 'shapes') and hasattr(slide.shapes, 'title'):
                            slide.shapes.title.text = slide_title
                    
                    product_data = fetch_product_data(product_id)
                    if product_data:
                        create_product_card(slide, product_data, *positions[idx % max_products_per_slide])
                
                # Save and upload with retry logic
                pptx_bytes = BytesIO()
                prs.save(pptx_bytes)
                pptx_bytes.seek(0)
                
                if upload_with_retry(pptx_bytes):
                    print("Successfully updated the presentation!")
                    return True
                
            except Exception as e:
                print(f"Error processing presentation: {str(e)}")
                traceback.print_exc()
                return False
            
        except Exception as e:
            print(f"Error: {str(e)}")
            return False
    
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
        
        # Append slides directly to the shared presentation
 
        if handler.append_product_data_to_ppt(sharing_url, product_ids, slide_title):
            print("Successfully updated the shared presentation")
        else:
            print("Failed to update the presentation")
            
    except Exception as e:
        print(f"An error occurred: {str(e)}")

if __name__ == "__main__":
    main() 
    