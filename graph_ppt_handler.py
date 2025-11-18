import os
import requests
import tempfile
import base64
import uuid
import time
import json
import math
import logging # Added logging
from io import BytesIO
from typing import Tuple, Optional, List, Dict, Any, Union

from pptx import Presentation
from dotenv import load_dotenv
from requests.exceptions import RequestException, HTTPError
from flask import current_app # For accessing app context (e.g., root path)

# Local Imports (Ensure these modules exist and are correct)
from oauth_login import GraphAuthenticator
from template_processor import TemplateProcessor
from product_model import ProductModel
# from Main_app import extract_product_ids # Keep if used elsewhere
# from Base import fetch_product_data # Keep if used elsewhere

# --- Configure Logging ---
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# --- Constants ---
# Recommended chunk size for Graph API upload sessions (multiple of 320 KiB)
UPLOAD_CHUNK_SIZE = 320 * 1024 * 10 # 3.2 MB - Adjust as needed
DEFAULT_MAX_RETRIES = 3
DEFAULT_RETRY_DELAY = 5 # Increased delay for potential lock release
TEMP_SAVE_DIR = "temp_generated_files" # Directory for saving locked files

# --- Helper Functions ---

def extract_graph_error(response: requests.Response) -> str:
    """
    Extracts a detailed error message from a Microsoft Graph API error response.

    Args:
        response (requests.Response): The failed HTTP response object.

    Returns:
        str: A formatted error message.
    """
    try:
        error_data = response.json()
        error_details = error_data.get("error", {})
        code = error_details.get("code", "UnknownCode")
        message = error_details.get("message", "No message provided.")
        inner_error = error_details.get("innerError", {})
        request_id = inner_error.get("request-id", "N/A")
        date = inner_error.get("date", "N/A")
        return f"Graph API Error: Code='{code}', Message='{message}', RequestId='{request_id}', Date='{date}' (HTTP Status: {response.status_code})"
    except json.JSONDecodeError:
        # If response is not JSON, return raw text snippet
        return f"Graph API Error: (HTTP Status: {response.status_code}) Response: {response.text[:500]}"
    except Exception as e:
        return f"Graph API Error: (HTTP Status: {response.status_code}) Failed to parse error response: {e}. Raw: {response.text[:500]}"

# --- Main Handler Class ---

class GraphPowerPointHandler:
    """
    Handles interactions with PowerPoint files stored in SharePoint/OneDrive
    via the Microsoft Graph API, including downloading, processing with
    TemplateProcessor, and uploading using resumable upload sessions.
    """

    def __init__(self, auth: Optional[GraphAuthenticator] = None):
        """
        Initializes the handler with an optional GraphAuthenticator.

        Args:
            auth (Optional[GraphAuthenticator]): An instance of GraphAuthenticator.
                                                 If None, a new one is created.
        """
        load_dotenv()

        self.auth = auth or GraphAuthenticator()
        self.logger = logging.getLogger(__name__)
        self.base_url = "https://graph.microsoft.com/v1.0"
        logger.info("GraphPowerPointHandler initialized.")

    def _make_request(self, method: str, url: str, use_app: bool = False, **kwargs) -> requests.Response:
        """
        Internal helper to make authenticated Graph API requests with retry logic
        for authentication failures.

        Args:
            method (str): HTTP method (GET, POST, PUT, DELETE, etc.).
            url (str): The full URL for the API endpoint.
            use_app (bool): True = use client_credentials token (API mode)
                            False = assume user token already set in self.auth.headers
            **kwargs: Additional arguments passed to requests.

        Returns:
            requests.Response: The response object.

        Raises:
            RequestException: If the request fails after retries.
        """

        # ------------------------------
        # 1. ENSURE AUTH (ONLY IN APP MODE)
        # ------------------------------
        if use_app:
            self.logger.info("Using APP MODE (client credentials) for this request...")
            try:
                self.auth.ensure_app_token()
            except Exception as e:
                raise RequestException(f"Failed to acquire app token: {e}")

        # In USER MODE, we assume self.auth.headers/self.auth.access_token
        # were already prepared by the web login flow.

        # --------------------------
        # 2. BUILD AUTH HEADERS
        # --------------------------
        if not self.auth.headers:
            raise RequestException("Authentication headers not available (token missing).")

        headers = self.auth.headers.copy()

        # Merge user-supplied headers
        if "headers" in kwargs:
            headers.update(kwargs.pop("headers"))

        # ------------------------------
        # 3. RETRY LOOP
        # ------------------------------
        for attempt in range(DEFAULT_MAX_RETRIES):
            try:
                logger.debug(f"Making Graph API request: {method} {url}")

                response = requests.request(method, url, headers=headers, **kwargs)

                # Raise if 4xx / 5xx
                response.raise_for_status()

                logger.debug(
                    f"Graph API request successful: {method} {url} "
                    f"(Status: {response.status_code})"
                )
                return response

            except HTTPError as e:
                response = e.response

                if response is None:
                    logger.error("HTTPError occurred but response object is None.")
                    raise e

                error_text = response.text.lower() if response.text else ""
                is_auth_error = (
                    "invalidauthenticationtoken" in error_text
                    or "token is invalid" in error_text
                    or response.status_code == 401
                )
                is_throttled = response.status_code == 429
                is_server_error = response.status_code >= 500

                # ------------------------
                # AUTH ERRORS
                # ------------------------
                if is_auth_error:
                    logger.warning(
                        f"Auth error detected (status {response.status_code}). "
                        f"Mode = {'APP' if use_app else 'USER'}."
                    )

                    # Retry AUTH ONLY in APP MODE
                    if use_app:
                        logger.warning("Retrying app token...")
                        self.auth.ensure_app_token()
                        headers = self.auth.headers.copy()
                        continue  # retry request

                    # USER MODE → tell caller to re-login
                    raise PermissionError("Authentication required. Please log in via web app.")

                # ------------------------
                # THROTTLING / SERVER ERRORS
                # ------------------------
                elif (is_throttled or is_server_error) and attempt < DEFAULT_MAX_RETRIES - 1:
                    retry_after = int(response.headers.get("Retry-After", DEFAULT_RETRY_DELAY))
                    logger.warning(
                        f"Request failed (status {response.status_code}). "
                        f"Retrying after {retry_after} seconds..."
                    )
                    time.sleep(retry_after)
                    continue

                else:
                    # Complete failure
                    err_msg = extract_graph_error(response)
                    logger.error(f"Request failed permanently: {err_msg}")
                    raise e

            except RequestException as e:
                logger.error(f"Network error on attempt {attempt+1}: {e}")

                if attempt < DEFAULT_MAX_RETRIES - 1:
                    time.sleep(DEFAULT_RETRY_DELAY)
                    continue

                raise e

        logger.critical("Request failed after all retries.")
        raise RequestException("Request failed after all retries.")



    def is_token_expired(self) -> bool:
        """Check if the current token is expired or about to expire."""
        return not self.auth.token_expires_at or time.time() + 300 > self.auth.token_expires_at

    def ensure_authenticated(self, session=None, user_id: str = None, use_app: bool = False) -> bool:
        """
        Ensures authentication depending on mode:

        • use_app = True  → App login (client credentials) → Used by /api/generate
        • use_app = False → User login (session-based token) → Used by /generate

        Returns:
            bool: True if token is valid and headers set, False otherwise.
        """

        # --------------------------
        # APP MODE (for /api/generate)
        # --------------------------
        if use_app:
            self.logger.info("Using APP MODE (Client Credentials Token)...")
            self.logger.debug(f"Current token expiry: {self.auth.token_expires_at}, now: {time.time()}",)
            try:
                token = self.auth.ensure_app_token()
                if token:
                    self.logger.info("App token acquired successfully.")
                    # ensure headers are set
                    if self.auth.access_token and not self.auth.headers:
                        self.auth.headers = {"Authorization": f"Bearer {self.auth.access_token}"}
                    return True
                self.logger.error("Failed to acquire app token.")
                return False
            except Exception as e:
                self.logger.error(f"App token authentication failed: {e}")
                return False

        # --------------------------
        # USER MODE (for /generate)
        # --------------------------
        if session:
            # allow old callers: ensure_authenticated(session) without user_id
            if user_id is None:
                user_id = session.get("user_id")

            if not user_id:
                self.logger.error("Session provided but no user_id found in session.")
                return False

            self.logger.info("Using USER MODE (Delegated User Token)...")
            ok = self.auth.ensure_valid_token(session, user_id)

            if ok:
                self.logger.info("User token is valid.")

                #  important: ensure headers exist even if token was reused
                if self.auth.access_token:
                    self.auth.headers = {"Authorization": f"Bearer {self.auth.access_token}"}

                return True
            else:
                self.logger.error("User token missing or expired, refresh failed.")
                return False

        # --------------------------
        # No authentication context provided
        # --------------------------
        self.logger.error("No session or app mode flag provided to ensure_authenticated().")
        return False

    def get_auth_url(self) -> str:
        """
        Generate the Microsoft login URL for user authorization.

        Returns:
            str: Authorization URL.
        """
        return (
            f"https://login.microsoftonline.com/{self.auth.tenant_id}/oauth2/v2.0/authorize?"
            f"client_id={self.auth.client_id}&response_type=code&redirect_uri={self.auth.redirect_uri}"
            f"&scope={' '.join(self.auth.scopes)}&response_mode=query"
        )

    def exchange_code_for_token(self, auth_code: str, session, user_id: str = None) -> bool:
        """
        Exchange an authorization code for an access token.

        Args:
            auth_code (str): Code received from Microsoft login redirect.
            session (flask.session): Flask session object to persist token.
            user_id (str, optional): User identifier for token caching.

        Returns:
            bool: True if token acquired, else False.
        """
        try:
            result = self.auth.app.acquire_token_by_authorization_code(
                auth_code,
                scopes=self.auth.scopes,
                redirect_uri=self.auth.redirect_uri,
                claims={"sub": user_id} if user_id else None
            )
            if 'access_token' in result:
                self.auth.access_token = result['access_token']
                self.auth.headers = {"Authorization": f"Bearer {self.auth.access_token}"}
                self.auth.token_expires_at = time.time() + result.get("expires_in", 3600)
                self.auth.save_token_cache_to_session(session, user_id=user_id)
                return True
            return False
        except Exception as e:
            logger.error(f"Error acquiring token: {str(e)}")
            return False

    def get_user_info(self) -> Dict:
        """
        Fetch the authenticated user's profile from Graph.

        Returns:
            Dict: User profile or fallback.
        """
        if not self.auth.access_token:
            return {"displayName": "Unknown"}

        try:
            response = requests.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {self.auth.access_token}"}
            )
            if response.status_code == 200:
                return response.json()
            return {"displayName": "Unknown"}
        except:
            return {"displayName": "Unknown"}

    def encode_sharing_url(self, sharing_url: str) -> str:
        """
        Encodes a sharing URL into the base64 format required by the Graph API /shares endpoint.

        Args:
            sharing_url (str): The OneDrive/SharePoint sharing URL.

        Returns:
            str: The encoded URL string suitable for the Graph API.
        """
        url_bytes = sharing_url.encode('utf-8') # Use utf-8 for broader compatibility
        base64_bytes = base64.b64encode(url_bytes)
        base64_string = base64_bytes.decode('utf-8')
        # Replace URL-unsafe characters and remove padding
        encoded = base64_string.replace('+', '-').replace('/', '_').rstrip('=')
        return f"u!{encoded}"

    def _get_drive_item_details(self, encoded_url: str, use_app: bool = False) -> Tuple[Optional[str], Optional[str]]:

        """
        Retrieves the driveId and itemId for a file/folder from its encoded sharing URL.

        Args:
            encoded_url (str): The base64-encoded sharing URL (from encode_sharing_url).

        Returns:
            Tuple[Optional[str], Optional[str]]: A tuple containing (driveId, itemId),
                                                 or (None, None) if retrieval fails.
        """
        try:
            share_api_url = f"{self.base_url}/shares/{encoded_url}/driveItem"
            self.logger.info(f"Getting drive item details from: {share_api_url}")
            response = self._make_request("GET", share_api_url, use_app=use_app)
            
            if response is None:
                self.logger.error("Graph API returned None. Likely authentication failure.")
                self.logger.error(f"[DEBUG] Encoded URL: {encoded_url}")
                self.logger.error(f"[DEBUG] API URL: {share_api_url}")
                self.logger.error(f"[DEBUG] use_app: {use_app}")
                return None, None

            self.logger.info(f"[DEBUG] Response status: {response.status_code}")
            if response.status_code != 200:
                self.logger.error(f"[DEBUG] Graph API error response: {response.text}")
                return None, None

            drive_item = response.json()
            self.logger.info(f"[DEBUG] Full response: {drive_item}")

            item_id = drive_item.get('id')
            drive_id = drive_item.get('parentReference', {}).get('driveId')

            if not drive_id or not item_id:
                self.logger.error("Could not determine drive ID or item ID from response.")
                self.logger.debug(f"Response JSON: {drive_item}")
                return None, None

            self.logger.info(f"Found DriveID: {drive_id}, ItemID: {item_id}")
            return drive_id, item_id

        except RequestException as e:
            self.logger.error(f"Error getting drive item details: {e}")
            return None, None
        except Exception as e:
            self.logger.exception(f"Unexpected error getting drive item details: {e}") # Use exception for traceback
            return None, None

    def _get_file_content(self, drive_id: str, item_id: str, use_app: bool = False) -> Optional[bytes]:
        """
        Downloads the content of a file from OneDrive/SharePoint.

        Args:
            drive_id (str): The ID of the drive containing the item.
            item_id (str): The ID of the file item.

        Returns:
            Optional[bytes]: The file content as bytes, or None if download fails.
        """
        try:
            content_url = f"{self.base_url}/drives/{drive_id}/items/{item_id}/content"
            logger.info(f"Downloading file content from: {content_url}")
            response = self._make_request("GET", content_url,use_app=use_app)
            logger.info("File content downloaded successfully.")
            return response.content
        except RequestException as e:
            logger.error(f"Error downloading file content: {e}")
            return None
        except Exception as e:
            logger.exception(f"Unexpected error downloading file content: {e}")
            return None

    def _create_upload_session(self, drive_id: str, item_id: str, use_app: bool = False) -> Optional[str]:
        """
        Creates a Graph API upload session for resumable uploads.

        Args:
            drive_id (str): The ID of the drive containing the item.
            item_id (str): The ID of the item to be overwritten.

        Returns:
            Optional[str]: The upload URL if the session is created successfully, None otherwise.
        """
        try:
            # Use conflictBehavior: "replace" to overwrite the existing file
            session_url = f"{self.base_url}/drives/{drive_id}/items/{item_id}/createUploadSession"
            payload = {
                "item": {
                    "@microsoft.graph.conflictBehavior": "replace"
                }
            }
            logger.info(f"Creating upload session for item {item_id} in drive {drive_id}...")
            response = self._make_request("POST", session_url, json=payload,use_app=use_app)
            upload_info = response.json()
            upload_url = upload_info.get("uploadUrl")

            if not upload_url:
                logger.error("Upload session created but no uploadUrl received.")
                logger.debug(f"Response JSON: {upload_info}")
                return None

            logger.info(f"Upload session created successfully. Upload URL obtained.")
            return upload_url

        except RequestException as e:
            logger.error(f"Error creating upload session: {e}")
            return None
        except Exception as e:
            logger.exception(f"Unexpected error creating upload session: {e}")
            return None

    def _upload_file_via_session(self, upload_url: str,file_bytes: bytes) -> Tuple[bool, Union[dict, str]]:
        """
        Uploads file content using a Graph API resumable upload session.

        Args:
            upload_url (str): The upload URL obtained from _create_upload_session.
            file_bytes (bytes): The file content as bytes.

        Returns:
            Tuple[bool, Union[dict, str]]: A tuple containing:
                - bool: True if upload was successful, False otherwise.
                - Union[dict, str]: The final JSON response from Graph on success,
                                    or an error message string on failure.
        """
        total_size = len(file_bytes)
        start_byte = 0
        max_retries_chunk = DEFAULT_MAX_RETRIES
        logger.info(f"Starting resumable upload of {total_size} bytes...")

        while start_byte < total_size:
            end_byte = min(start_byte + UPLOAD_CHUNK_SIZE - 1, total_size - 1)
            chunk_size = end_byte - start_byte + 1
            content_range = f"bytes {start_byte}-{end_byte}/{total_size}"

            logger.info(f"Uploading chunk: {content_range} ({chunk_size} bytes)")
            chunk_data = file_bytes[start_byte : end_byte + 1]

            for attempt in range(max_retries_chunk):
                try:
                    headers = {
                        "Content-Length": str(chunk_size),
                        "Content-Range": content_range
                    }
                    # Note: No Authorization header needed here, use the upload_url directly
                    logger.debug(f"PUT chunk to {upload_url}")
                    response = requests.put(upload_url, headers=headers, data=chunk_data)

                    if response.status_code in [200, 201]: # Final chunk successful
                        logger.info("Upload completed successfully.")
                        try:
                            return True, response.json()
                        except json.JSONDecodeError:
                             logger.warning("Final upload response was not valid JSON, but status was OK.")
                             return True, response.text # Return raw text if not JSON
                    elif response.status_code == 202: # Intermediate chunk successful
                        logger.debug("Chunk uploaded successfully. Continuing...") # Changed to debug
                        break # Move to the next chunk
                    else:
                        # Handle potential errors indicated by non-2xx status
                        response.raise_for_status() # Raise HTTPError for other errors

                except HTTPError as e:
                    response = e.response
                    err_msg = extract_graph_error(response)
                    logger.error(f"Error uploading chunk (Status {response.status_code}): {err_msg}")

                    # Check if server indicates expected ranges (suggests resuming)
                    upload_status_url = upload_url # Can query the upload URL for status
                    try:
                        logger.debug(f"Querying upload status: GET {upload_status_url}")
                        status_response = requests.get(upload_status_url)
                        if status_response.ok:
                            status_data = status_response.json()
                            ranges = status_data.get("nextExpectedRanges")
                            if ranges:
                                logger.info(f"Server expects ranges: {ranges}. Adjusting next chunk start.")
                                start_byte = int(ranges[0].split('-')[0])
                                # Reset end_byte calculation for the adjusted start_byte in the outer loop
                                break # Break inner retry loop, outer loop will recalculate end_byte
                            else:
                                logger.warning("Upload status query successful but no nextExpectedRanges found.")
                        else:
                            logger.warning(f"Failed to query upload status (Status {status_response.status_code}).")
                    except Exception as status_e:
                        logger.error(f"Error querying upload status: {status_e}")

                    # General retry logic for transient errors
                    if response.status_code in [429, 500, 502, 503, 504] and attempt < max_retries_chunk - 1:
                        retry_after = int(response.headers.get("Retry-After", DEFAULT_RETRY_DELAY))
                        logger.warning(f"Retrying chunk upload after {retry_after} seconds...")
                        time.sleep(retry_after)
                        continue # Retry the chunk upload
                    else:
                        logger.error("Chunk upload failed permanently or retries exhausted.")
                        self._cancel_upload_session(upload_url) # Attempt to cancel
                        return False, err_msg # Return extracted error

                except RequestException as e:
                    logger.error(f"Network error during chunk upload: {e}")
                    if attempt < max_retries_chunk - 1:
                        logger.warning(f"Retrying chunk upload after {DEFAULT_RETRY_DELAY} seconds...")
                        time.sleep(DEFAULT_RETRY_DELAY)
                        continue # Retry the chunk upload
                    else:
                        logger.error("Chunk upload failed permanently due to network errors.")
                        self._cancel_upload_session(upload_url) # Attempt to cancel
                        return False, f"Network error: {e}"

            # If the inner loop finished due to adjusting start_byte, continue outer loop
            # Need to check response exists before accessing status_code
            if 'response' in locals() and response and start_byte < total_size and response.status_code != 202:
                 logger.debug("Continuing outer loop after adjusting start_byte from server.")
                 continue

            # If the inner loop finished normally (status 202), update start_byte
            if 'response' in locals() and response and response.status_code == 202:
                 start_byte = end_byte + 1
            else:
                 # If we exited the inner loop due to failure after retries
                 logger.error("Exiting upload loop due to chunk failure.")
                 # Ensure err_msg exists or provide a default
                 final_err_msg = err_msg if 'err_msg' in locals() else "Chunk upload failed after retries."
                 return False, final_err_msg


        # Should only be reached if loop completes unexpectedly
        logger.warning("Upload loop finished without explicit success.")
        return False, "Upload loop completed unexpectedly."

    def _cancel_upload_session(self, upload_url: str):
        """
        Attempts to cancel an ongoing Graph API upload session.

        Args:
            upload_url (str): The upload URL of the session to cancel.
        """
        try:
            logger.info(f"Attempting to cancel upload session: {upload_url}")
            response = requests.delete(upload_url)
            if response.status_code == 204:
                logger.info("Upload session cancelled successfully.")
            else:
                # Log non-critical error, as the primary operation already failed
                logger.warning(f"Failed to cancel upload session (Status {response.status_code}): {response.text[:200]}")
        except RequestException as e:
            logger.error(f"Error sending cancel request for upload session: {e}")
        except Exception as e:
            logger.exception(f"Unexpected error cancelling upload session: {e}")
# file metadata 
    def get_ppt_filename_from_share_link(self, sharing_url: str, use_app=False) -> Optional[str]:
        """
        Returns the PowerPoint file name for a given SharePoint/OneDrive/Teams sharing URL.
        """
        try:
            # Encode the sharing URL as required by Graph API
            encoded_url = self.encode_sharing_url(sharing_url)
            share_api_url = f"{self.base_url}/shares/{encoded_url}/driveItem"
            response = self._make_request("GET", share_api_url, use_app=use_app)
            drive_item = response.json()
            return drive_item.get('name')  # This is the file's real name (e.g., 'MyDeck.pptx')
        except Exception as e:
            logger.error(f"Error getting file name from share link: {e}")
            return None


    def append_product_data_to_ppt(
            self,
            sharing_url,
            template_config,
            product_data,
            presentation_title,
            selected_layout_name,
            use_app=False,
            session=None
        ):
        """
        Downloads a presentation via sharing URL, populates it using TemplateProcessor
        with a specific layout, and uploads the modified version using a resumable
        upload session. Saves locally if upload fails persistently (e.g., due to locks).

        Args:
            sharing_url (str): The OneDrive/SharePoint sharing URL for the target PPTX.
            template_config (dict): Configuration dictionary for the TemplateProcessor.
            product_data (List[ProductModel]): List of product data models.
            presentation_title (Optional[str]): Title for the presentation (used by TemplateProcessor).
            selected_layout_name (Optional[str]): The specific layout name within the template
                                                  to use for populating product data.

        Returns:
            Tuple[bool, Optional[str], Optional[str], Optional[List[Dict[str, Any]]]]:
                - bool: True if the entire process (download, process, upload) succeeded.
                - Optional[str]: Status message ('locked', error message, or None on success).
                - Optional[str]: Relative path to the locally saved file if upload failed due
                                 to a lock and local save succeeded, otherwise None.
                - Optional[List[Dict[str, Any]]]: Catalog data generated by TemplateProcessor,
                                                  or None if processing failed.
        """
        catalog_products_result: Optional[List[Dict[str, Any]]] = None
        local_save_path_relative: Optional[str] = None
        final_status_msg: Optional[str] = None
        start_time = time.time()
        logger.info(f"Starting append_product_data_to_ppt for URL: {sharing_url}")

        try:
            # 1. Get Drive/Item IDs from Sharing URL
            encoded_url = self.encode_sharing_url(sharing_url)
            drive_id, item_id = self._get_drive_item_details(encoded_url,use_app=use_app)
            if not drive_id or not item_id:
                return False, "Failed to get drive/item details from sharing URL", None, None

            # 2. Download Original File Content
            file_content = self._get_file_content(drive_id, item_id,use_app=use_app)
            if not file_content:
                return False, "Failed to download original presentation content", None, None

            # 3. Load Presentation & Verify
            logger.info("Loading presentation from downloaded content...")
            try:
                if not file_content.startswith(b'PK\x03\x04'): # Basic PPTX check
                    preview = file_content[:200].decode('utf-8', errors='ignore')
                    logger.error(f"Downloaded content is not a valid PPTX file. Preview: '{preview}'")
                    return False, f"Downloaded content is not a valid PPTX file. Preview: '{preview}'", None, None
                prs = Presentation(BytesIO(file_content))
                logger.info("Presentation loaded successfully.")
            except Exception as load_e:
                logger.exception(f"Error loading presentation from bytes: {load_e}")
                return False, f"Failed to load presentation content: {load_e}", None, None

            # 4. Process with TemplateProcessor
            try:
                template_name = template_config.get('template_name', 'Unknown')
                logger.info(f"Processing template '{template_name}' using layout '{selected_layout_name}'...")
                processor = TemplateProcessor(template_config_dict=template_config)
                catalog_products_result = processor.populate_presentation_direct(
                    target_prs=prs,
                    product_data=product_data,
                    presentation_title=presentation_title,
                    selected_layout_name=selected_layout_name
                )
                logger.info(f"Template processing successful. Generated {len(catalog_products_result or [])} catalog entries.")
            except Exception as processing_e:
                 logger.exception(f"ERROR during template processing: {processing_e}")
                 return False, f"Template processing failed: {processing_e}", None, None # No catalog data if processing fails

            # 5. Save Modified Presentation to Bytes
            logger.info("Saving modified presentation to memory buffer...")
            try:
                pptx_bytes_io = BytesIO()
                prs.save(pptx_bytes_io)
                modified_pptx_bytes = pptx_bytes_io.getvalue()
                logger.info(f"Modified presentation saved to buffer ({len(modified_pptx_bytes)} bytes).")
            except Exception as save_e:
                 logger.exception(f"Error saving modified presentation to buffer: {save_e}")
                 # Return catalog data if processing succeeded but save failed? Debatable. Let's return it.
                 return False, f"Failed to save modified presentation: {save_e}", None, catalog_products_result

            # 6. Upload Modified File via Resumable Session
            logger.info("Attempting to upload modified presentation via resumable session...")
            upload_url = self._create_upload_session(drive_id, item_id,use_app=use_app)
            if not upload_url:
                # Attempt to save locally if session creation fails (might indicate lock)
                final_status_msg = "Failed to create upload session"
                logger.error(f"{final_status_msg}. Attempting local save...")
                local_save_path_relative = self._save_locally(modified_pptx_bytes)
                if local_save_path_relative:
                    final_status_msg = "locked" # Indicate lock if local save works
                return False, final_status_msg, local_save_path_relative, catalog_products_result

            # Proceed with upload if session URL obtained
            upload_success, upload_result = self._upload_file_via_session(upload_url, modified_pptx_bytes)

            if upload_success:
                logger.info("Presentation uploaded successfully via session.")
                elapsed_time = time.time() - start_time
                logger.info(f"append_product_data_to_ppt completed successfully in {elapsed_time:.2f} seconds.")
                return True, None, None, catalog_products_result # Success!
            else:
                # Upload failed even with resumable session
                final_status_msg = f"Upload failed: {upload_result}"
                logger.error(f"{final_status_msg}. Attempting local save...")
                local_save_path_relative = self._save_locally(modified_pptx_bytes)
                if local_save_path_relative:
                    # Check if the error suggests a lock, even if not exactly 423
                    if isinstance(upload_result, str) and ("lock" in upload_result.lower() or "conflict" in upload_result.lower()):
                         final_status_msg = "locked"
                         logger.warning("Upload failed likely due to lock, but saved locally.")
                    else:
                         # Keep the original error but note local save happened
                         final_status_msg = f"Upload failed ({upload_result}) but saved locally."
                         logger.error(final_status_msg)

                elapsed_time = time.time() - start_time
                logger.error(f"append_product_data_to_ppt failed in {elapsed_time:.2f} seconds. Status: {final_status_msg}")
                return False, final_status_msg, local_save_path_relative, catalog_products_result

        except Exception as e:
            elapsed_time = time.time() - start_time
            logger.exception(f"Unhandled error in append_product_data_to_ppt after {elapsed_time:.2f} seconds: {e}")
            return False, f"Unhandled error: {e}", None, catalog_products_result # Return catalog data if available before crash

    def _save_locally(self, pptx_bytes: bytes) -> Optional[str]:
        """
        Saves presentation bytes to a local temporary file.

        Args:
            pptx_bytes (bytes): The presentation content.

        Returns:
            Optional[str]: The relative path to the saved file within TEMP_SAVE_DIR,
                           or None if saving fails.
        """
        try:
            # Ensure the save directory exists (relative to app root)
            # Use Flask's app context if available, otherwise assume current dir
            base_path = getattr(current_app, 'root_path', os.getcwd())
            save_dir_abs = os.path.join(base_path, TEMP_SAVE_DIR)
            os.makedirs(save_dir_abs, exist_ok=True)

            unique_id = uuid.uuid4()
            local_filename = f"generated_{unique_id}.pptx"
            local_file_path_abs = os.path.join(save_dir_abs, local_filename)

            with open(local_file_path_abs, 'wb') as f:
                f.write(pptx_bytes)

            logger.info(f"Presentation saved locally to: {local_file_path_abs}")
            # Return the relative path for use in download routes etc.
            return os.path.join(TEMP_SAVE_DIR, local_filename)

        except Exception as save_local_e:
            logger.exception(f"Error saving file locally: {save_local_e}")
            return None


    # --- Other Methods (Potentially refactor later if needed) ---

    def download_shared_file(self, sharing_url: str) -> Optional[str]:
        """
        Downloads a file using a sharing URL and saves it to a temporary local file.
        Note: Prefer using append_product_data_to_ppt for integrated workflow.

        Args:
            sharing_url (str): The OneDrive/SharePoint sharing URL.

        Returns:
            Optional[str]: The absolute path to the temporary downloaded file, or None on failure.
        """
        logger.warning("`download_shared_file` called. Consider using the integrated workflow.")
        try:
            encoded_url = self.encode_sharing_url(sharing_url)
            drive_id, item_id = self._get_drive_item_details(encoded_url)
            if not drive_id or not item_id:
                return None

            file_content = self._get_file_content(drive_id, item_id)
            if not file_content:
                return None

            # Basic PPTX check
            if not file_content.startswith(b'PK\x03\x04'):
                 error_preview = file_content[:200].decode('utf-8', errors='ignore')
                 logger.error(f"Downloaded content does not appear to be a valid PPTX file. Preview: '{error_preview}'")
                 return None

            # Save to temp file
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
            temp_file.write(file_content)
            temp_file.close()
            logger.info(f"PowerPoint file downloaded successfully to {temp_file.name}")
            return temp_file.name

        except Exception as e:
             logger.exception(f"Unexpected error during download_shared_file: {e}")
             return None

    def upload_file_to_onedrive(self, local_file_path: str, folder_sharing_url: str) -> bool:
        """
        Uploads a local file to a specific folder in OneDrive/SharePoint using its sharing URL.
        Uses resumable upload sessions.

        Args:
            local_file_path (str): The path to the local file to upload.
            folder_sharing_url (str): The sharing URL of the destination folder.

        Returns:
            bool: True if upload is successful, False otherwise.
        """
        logger.info(f"Attempting to upload '{local_file_path}' to folder via sharing URL...")
        try:
            if not os.path.exists(local_file_path):
                logger.error(f"Local file not found at '{local_file_path}'")
                return False

            encoded_url = self.encode_sharing_url(folder_sharing_url)
            drive_id, folder_id = self._get_drive_item_details(encoded_url)
            if not drive_id or not folder_id:
                logger.error("Failed to get drive/item details for the target folder.")
                return False

            file_name = os.path.basename(local_file_path)
            # API endpoint for creating upload session within a folder
            session_url = f"{self.base_url}/drives/{drive_id}/items/{folder_id}:/{file_name}:/createUploadSession"
            payload = {
                "item": {
                    "@microsoft.graph.conflictBehavior": "rename" # Or "replace" or "fail"
                }
            }
            logger.info(f"Creating upload session for new file '{file_name}' in folder {folder_id}...")

            # Use _make_request for session creation
            response = self._make_request("POST", session_url, json=payload)
            upload_info = response.json()
            upload_url = upload_info.get("uploadUrl")

            if not upload_url:
                logger.error("Upload session created but no uploadUrl received.")
                return False

            logger.info("Upload session created. Reading local file...")
            with open(local_file_path, 'rb') as f:
                file_bytes = f.read()

            logger.info("Starting upload via session...")
            success, result = self._upload_file_via_session(upload_url, file_bytes)

            if success:
                logger.info(f"File '{file_name}' uploaded successfully.")
                return True
            else:
                logger.error(f"File upload failed: {result}")
                return False

        except RequestException as e:
            logger.error(f"Error during OneDrive upload process: {e}")
            return False
        except Exception as e:
            logger.exception(f"Unexpected error during OneDrive upload: {e}")
            return False


    def List_files_in_onedrive(self, folder_link: str) -> List[str]:
        """
        Lists filenames from a OneDrive shared folder, sorted by modification date (oldest first).

        Args:
            folder_link (str): The sharing URL of the folder.

        Returns:
            List[str]: A list of filenames, or an empty list on failure.
        """
        logger.info(f"Listing files in folder via sharing link: {folder_link}")
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            drive_id, folder_id = self._get_drive_item_details(encoded_url)
            if not drive_id or not folder_id:
                logger.error("Failed to get drive/item details for the folder.")
                return []

            # Get children, ordered by last modified date ascending
            files_url = f"{self.base_url}/drives/{drive_id}/items/{folder_id}/children?$orderby=lastModifiedDateTime asc"
            logger.info(f"Fetching children from: {files_url}")
            response = self._make_request("GET", files_url)
            files_data = response.json()

            files_list = [
                {"name": file["name"], "modified_time": file["lastModifiedDateTime"]}
                for file in files_data.get("value", [])
                if "folder" not in file # Exclude folders explicitly
            ]

            if not files_list:
                logger.info("No files found in the folder.")
                return []

            # Sorting is already done by $orderby, but we extract names
            logger.info(f"Found {len(files_list)} files.")
            return [file["name"] for file in files_list]

        except RequestException as e:
            logger.error(f"Error fetching folder contents: {e}")
            return []
        except Exception as e:
            logger.exception(f"Unexpected error listing files: {e}")
            return []

    def get_file_content_from_onedrive(self, folder_link: str, file_name: str) -> Optional[Union[dict, str, bytes]]:
        """
        Retrieves content from a specific file within a shared OneDrive folder.
        Attempts to parse as JSON, falls back to text, then raw bytes.

        Args:
            folder_link (str): The sharing URL of the folder containing the file.
            file_name (str): The name of the file to retrieve.

        Returns:
            Optional[Union[dict, str, bytes]]: The file content (parsed JSON if possible,
                                               otherwise string, otherwise bytes), or None on failure.
        """
        logger.info(f"Getting content for file '{file_name}' in folder via link: {folder_link}")
        try:
            encoded_url = self.encode_sharing_url(folder_link)
            drive_id, folder_id = self._get_drive_item_details(encoded_url)
            if not drive_id or not folder_id:
                logger.error("Failed to get drive/item details for the folder.")
                return None

            # Find the specific file item ID by name
            # Note: This assumes unique filenames within the folder.
            # Consider adding pagination if many files are expected.
            item_url = f"{self.base_url}/drives/{drive_id}/items/{folder_id}:/{file_name}"
            logger.info(f"Getting item details for file: {item_url}")
            response = self._make_request("GET", item_url) # Get item metadata first
            item_data = response.json()
            file_id = item_data.get("id")

            if not file_id:
                 logger.warning(f"File '{file_name}' not found directly by path.")
                 # Could add a fallback to list children and search if needed
                 return None

            # Get file content using the found file_id
            content_url = f"{self.base_url}/drives/{drive_id}/items/{file_id}/content"
            logger.info(f"Fetching content from: {content_url}")
            content_response = self._make_request("GET", content_url)
            content_bytes = content_response.content
            logger.info(f"Retrieved {len(content_bytes)} bytes for '{file_name}'.")

            # Attempt to decode and parse
            try:
                # Try decoding as UTF-8 first (common for JSON/text)
                content_text = content_bytes.decode('utf-8')
                try:
                    # Try parsing as JSON
                    logger.info(f"Content of '{file_name}' parsed successfully as JSON.")
                    return json.loads(content_text)
                except json.JSONDecodeError:
                    # If not JSON, return as text
                    logger.info(f"Content of '{file_name}' is not JSON, returning as text.")
                    return content_text
            except UnicodeDecodeError:
                # If UTF-8 decoding fails, return raw bytes
                logger.warning(f"Content of '{file_name}' could not be decoded as UTF-8, returning raw bytes.")
                return content_bytes

        except HTTPError as e:
             if e.response.status_code == 404:
                 logger.warning(f"File '{file_name}' not found in the specified folder.")
             else:
                 logger.error(f"HTTP error fetching file content: {e}")
             return None
        except RequestException as e:
            logger.error(f"Request error fetching file content: {e}")
            return None
        except Exception as e:
             logger.exception(f"Unexpected error getting file content: {e}")
             return None


# --- Main function (Example Usage / Testing) ---
# Consider moving this to a separate test script later

def main_example():
    """ Example function demonstrating handler usage. """
    # Setup logging for the example function if run directly
    example_logger = logging.getLogger("main_example")
    example_logger.setLevel(logging.INFO)
    if not example_logger.handlers:
        handler = logging.StreamHandler()
        formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
        handler.setFormatter(formatter)
        example_logger.addHandler(handler)

    example_logger.info("--- Running GraphPowerPointHandler Example ---")

    # Initialize handler (requires environment variables for auth)
    try:
        graph_handler = GraphPowerPointHandler()
    except Exception as init_e:
        example_logger.exception(f"Failed to initialize handler (check auth setup/env vars): {init_e}")
        return

    # Ensure authentication
    if not graph_handler.ensure_authenticated():
        example_logger.error("Authentication failed. Exiting.")
        return
    example_logger.info("Authentication successful.")

    try:
        # --- Example: Append Product Data ---
        example_logger.info("\n--- Testing append_product_data_to_ppt ---")
        sharing_url = input("Enter target PowerPoint sharing URL: ")
        template_config_path = input("Enter path to template config JSON (e.g., templates_data/Producttemplate.json): ")
        product_ids_input = input("Enter comma-separated product IDs (e.g., P123,P456): ")
        presentation_title = input("Enter presentation title (optional): ") or None
        selected_layout = input("Enter layout name to use (e.g., 4Product): ")

        if not all([sharing_url, template_config_path, product_ids_input, selected_layout]):
            example_logger.error("Missing required inputs for append test.")
            return

        # Load template config
        try:
            with open(template_config_path, 'r') as f:
                template_config = json.load(f)
            example_logger.info(f"Loaded template config from '{template_config_path}'")
        except Exception as e:
            example_logger.exception(f"Error loading template config '{template_config_path}': {e}")
            return

        # Fetch product data (Replace with actual fetching logic if needed)
        product_ids = [pid.strip() for pid in product_ids_input.split(',')]
        product_models: List[ProductModel] = []
        example_logger.info(f"Simulating fetch for Product IDs: {product_ids}")
        # Dummy data for example - replace with actual fetch_product_data calls
        for pid in product_ids:
             # Example: Create dummy ProductModel instances
             # Replace with actual data fetching and ProductModel.from_api_data
             dummy_api_data = {"id": pid, "name": f"Product {pid}", "description": "Desc", "images": ["url1"], "pricing": [], "attributes": {}}
             try:
                 product_models.append(ProductModel.from_api_data(dummy_api_data))
             except Exception as parse_e:
                 example_logger.warning(f"Failed to create dummy model for {pid}: {parse_e}")
        example_logger.info(f"Prepared {len(product_models)} product models.")


        success, msg, local_path, catalog_data = graph_handler.append_product_data_to_ppt(
            sharing_url=sharing_url,
            template_config=template_config,
            product_data=product_models,
            presentation_title=presentation_title,
            selected_layout_name=selected_layout
        )

        if success:
            example_logger.info("\nSUCCESS: Presentation updated successfully.")
            if catalog_data:
                example_logger.info(f"Generated Catalog Data: {json.dumps(catalog_data, indent=2)}")
        elif msg == "locked" and local_path:
            example_logger.warning(f"\nINFO: Presentation was locked. Modified file saved locally to: {local_path}")
            if catalog_data:
                example_logger.info(f"Generated Catalog Data: {json.dumps(catalog_data, indent=2)}")
        else:
            example_logger.error(f"\nFAILED: Could not update presentation. Status: {msg}")
            if catalog_data: # Might still have catalog data if processing succeeded but upload failed
                 example_logger.info(f"Generated Catalog Data (despite failure): {json.dumps(catalog_data, indent=2)}")


        # --- Example: List Files ---
        # example_logger.info("\n--- Testing List_files_in_onedrive ---")
        # folder_url = input("Enter folder sharing URL to list files: ")
        # if folder_url:
        #     files = graph_handler.List_files_in_onedrive(folder_url)
        #     if files:
        #         example_logger.info("Files found (oldest first):")
        #         for f_name in files:
        #             example_logger.info(f"- {f_name}")
        #     else:
        #         example_logger.info("No files listed or error occurred.")

        # --- Example: Get File Content ---
        # example_logger.info("\n--- Testing get_file_content_from_onedrive ---")
        # folder_url_get = input("Enter folder sharing URL for getting content: ")
        # file_name_get = input("Enter filename to get content for: ")
        # if folder_url_get and file_name_get:
        #     content = graph_handler.get_file_content_from_onedrive(folder_url_get, file_name_get)
        #     if content is not None:
        #         example_logger.info(f"Content retrieved for '{file_name_get}':")
        #         if isinstance(content, dict):
        #             example_logger.info(json.dumps(content, indent=2))
        #         elif isinstance(content, str):
        #             example_logger.info(content[:500] + "..." if len(content) > 500 else content)
        #         elif isinstance(content, bytes):
        #             example_logger.info(f"(Binary content of length {len(content)})")
        #     else:
        #         example_logger.warning(f"Could not retrieve content for '{file_name_get}'.")


    except Exception as e:
        example_logger.exception(f"\nAn error occurred during the example execution: {e}")

if __name__ == "__main__":
    # Note: Running this directly requires proper environment setup for authentication
    # and user input for URLs/IDs.
    # Consider using pytest for automated testing instead.
    # main_example()
    logger.info("graph_ppt_handler.py loaded. Run main_example() for a demo (requires user input).")
    logger.info("Ensure necessary environment variables for authentication are set.")
