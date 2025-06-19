import msal
import requests
import webbrowser
from typing import Optional, List, Dict
import json
import os
from dotenv import load_dotenv
import time

class GraphAuthenticator:
    def __init__(self, tenant_id: str = None, client_id: str = None, client_secret: str = None, redirect_uri: str = "http://localhost:5000/callback"):
        """Initialize the authenticator with Azure AD credentials."""
        # Load environment variables if not provided
        load_dotenv()
        self.tenant_id = tenant_id or os.getenv("AZURE_TENANT_ID")
        self.client_id = client_id or os.getenv("AZURE_CLIENT_ID")
        self.client_secret = client_secret or os.getenv("AZURE_CLIENT_SECRET")
        self.redirect_uri = redirect_uri
        self.authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        self.scopes = [
            "Files.Read.All",
            "Files.ReadWrite.All",
            "Sites.Read.All",
            "Sites.ReadWrite.All"
        ]
        self.access_token = None
        self.headers = None
        self.token_expires_at = None
        
        # Initialize MSAL client with token cache
        self.app = msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret,
            token_cache=msal.SerializableTokenCache()
        )
        
        # Load cached tokens if available
        self.load_token_cache()

    def is_token_expired(self) -> bool:
        """Check if the current token is expired or about to expire."""
        if not self.token_expires_at:
            return True
        # Return True if token expires in less than 5 minutes
        return time.time() + 300 > self.token_expires_at

    def refresh_token(self) -> bool:
        """Attempt to refresh the access token."""
        try:
            print("Attempting to refresh token...")  # Debug print
            accounts = self.app.get_accounts()
            if accounts:
                result = self.app.acquire_token_silent(self.scopes, account=accounts[0])
                if result and "access_token" in result:
                    self.access_token = result["access_token"]
                    self.headers = {"Authorization": f"Bearer {self.access_token}"}
                    self.token_expires_at = time.time() + result.get("expires_in", 3600)
                    self.save_token_cache()
                    print("Token refreshed successfully")  # Debug print
                    return True
                else:
                    print("Failed to acquire token silently")  # Debug print
            else:
                print("No accounts found for token refresh")  # Debug print
            return False
        except Exception as e:
            print(f"Token refresh failed: {str(e)}")  # Debug print
            return False

    def authenticate(self, use_cache: bool = True, force_refresh: bool = False) -> bool:
        """Perform authentication and get access token."""
        print(f"Starting authentication (use_cache={use_cache}, force_refresh={force_refresh})")  # Debug print
        
        if use_cache and not force_refresh:
            # Check for cached token
            accounts = self.app.get_accounts()
            if accounts:
                print("Found cached accounts, attempting silent token acquisition")  # Debug print
                result = self.app.acquire_token_silent(self.scopes, account=accounts[0])
                if result and "access_token" in result:
                    self.access_token = result["access_token"]
                    self.headers = {"Authorization": f"Bearer {self.access_token}"}
                    self.token_expires_at = time.time() + result.get("expires_in", 3600)
                    print("Successfully acquired token from cache")  # Debug print
                    return True
                else:
                    print("Failed to acquire token silently")  # Debug print
            else:
                print("No accounts found in cache")  # Debug print
            return False

        # If silent auth fails or force_refresh is True, do interactive auth
        try:
            auth_url = self.get_auth_url()
            print(f"Please log in by visiting this URL:\n{auth_url}")
            webbrowser.open(auth_url)

            auth_response = input("Paste the full redirect URL here: ").strip()
            
            from urllib.parse import urlparse, parse_qs
            parsed_url = urlparse(auth_response)
            auth_code = parse_qs(parsed_url.query).get("code", [None])[0]

            if not auth_code:
                print("No authorization code found in the URL")
                return False

            result = self.app.acquire_token_by_authorization_code(
                auth_code,
                scopes=self.scopes,
                redirect_uri=self.redirect_uri
            )

            if "access_token" in result:
                self.access_token = result["access_token"]
                self.headers = {"Authorization": f"Bearer {self.access_token}"}
                self.token_expires_at = time.time() + result.get("expires_in", 3600)
                self.save_token_cache()
                return True
            else:
                print(f"Failed to get access token: {result.get('error_description', 'Unknown error')}")
                return False

        except Exception as e:
            print(f"Authentication failed: {str(e)}")
            return False

    def ensure_valid_token(self) -> bool:
        """Ensure we have a valid token, refresh if necessary."""
        #print(f"Checking token validity. Token exists: {bool(self.access_token)}")  # Debug print
        if not self.access_token or self.is_token_expired():
            print("Token is missing or expired, attempting refresh...")  # Debug print
            if not self.refresh_token():
                print("Token refresh failed, attempting full authentication...")  # Debug print
                return self.authenticate(force_refresh=True)
            else:
                print("Token refresh successful")  # Debug print
        return bool(self.access_token)

    def make_request(self, url: str, method: str = "GET", **kwargs) -> Optional[requests.Response]:
        """Make an authenticated request with automatic token refresh."""
        if not self.ensure_valid_token():
            return None

        kwargs['headers'] = {**kwargs.get('headers', {}), **self.headers}
        
        try:
            response = requests.request(method, url, **kwargs)
            response.raise_for_status()
            return response
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 401:  # Unauthorized
                if self.ensure_valid_token():
                    # Retry the request with new token
                    kwargs['headers'] = {**kwargs.get('headers', {}), **self.headers}
                    response = requests.request(method, url, **kwargs)
                    response.raise_for_status()
                    return response
            raise

    def save_token_cache(self, cache_file: str = "token_cache.json") -> None:
        """Save token cache to file."""
        if hasattr(self.app.token_cache, '_cache'):
            cache_data = {
                'token_cache': self.app.token_cache._cache
            }
            with open(cache_file, 'w') as f:
                json.dump(cache_data, f)

    def load_token_cache(self, cache_file: str = "token_cache.json") -> bool:
        """Load token cache from file."""
        print("Attempting to load token cache...")  # Debug print
        if os.path.exists(cache_file):
            try:
                with open(cache_file, 'r') as f:
                    cache_data = json.load(f)
                    self.app.token_cache._cache = cache_data.get('token_cache', {})
                    
                    # Try to get a valid token from cache
                    accounts = self.app.get_accounts()
                    if accounts:
                        result = self.app.acquire_token_silent(self.scopes, account=accounts[0])
                        if result and "access_token" in result:
                            self.access_token = result["access_token"]
                            self.headers = {"Authorization": f"Bearer {self.access_token}"}
                            self.token_expires_at = time.time() + result.get("expires_in", 3600)
                            print("Successfully loaded token from cache")  # Debug print
                            return True
                        else:
                            print("No valid token found in cache")  # Debug print
                    else:
                        print("No accounts found in cache")  # Debug print
                return True
            except Exception as e:
                print(f"Failed to load token cache: {e}")  # Debug print
        else:
            print(f"Cache file {cache_file} not found")  # Debug print
        return False

    def get_auth_url(self) -> str:
        """Generate the authorization URL."""
        return (
            f"https://login.microsoftonline.com/{self.tenant_id}/oauth2/v2.0/authorize?"
            f"client_id={self.client_id}&response_type=code&redirect_uri={self.redirect_uri}"
            f"&scope={' '.join(self.scopes)}&response_mode=query"
        )

    def list_shared_items(self) -> List[Dict]:
        """List items shared with the user."""
        if not self.headers:
            print("Not authenticated. Please authenticate first.")
            return []

        try:
            response = requests.get(
                "https://graph.microsoft.com/v1.0/me/drive/sharedWithMe",
                headers=self.headers
            )
            response.raise_for_status()
            
            shared_items = response.json()
            if "value" not in shared_items:
                print("No shared items found in response")
                return []

            return shared_items["value"]

        except Exception as e:
            print(f"Failed to fetch shared items: {str(e)}")
            return []

    def display_shared_folders(self, shared_items: List[Dict]) -> List[Dict]:
        """Display and return shared folders from items list."""
        shared_folders = []
        print("\nFolders & Files Shared with You:")
        
        for i, item in enumerate(shared_items):
            if "folder" in item:
                shared_by = (
                    item.get("remoteItem", {})
                    .get("createdBy", {})
                    .get("user", {})
                    .get("displayName", "Unknown")
                )
                print(f"{i+1}. {item['name']} (Shared by: {shared_by})")
                shared_folders.append(item)

        if not shared_folders:
            print("No shared folders found.")

        return shared_folders

    def get_token_from_code(self, auth_code):
        """
        Get token from authorization code
        """
        try:
            result = self.app.acquire_token_by_authorization_code(
                auth_code,
                scopes=self.scopes,
                redirect_uri=self.redirect_uri
            )
            
            if 'access_token' in result:
                # Save token for future use
                self.save_token(result)
                return True
            return False
            
        except Exception as e:
            print(f"Error acquiring token: {str(e)}")
            return False

    def save_token(self, token_response):
        """
        Save token to cache file
        """
        with open('token_cache.json', 'w') as f:
            json.dump(token_response, f)

    def get_user_info(self):
        """
        Fetches the current user's profile info from Microsoft Graph.
        Returns a dict with at least 'displayName' (or 'Unknown' if not available).
        """
        access_token = self.access_token  # Use attribute, not method
        if not access_token:
            return {"displayName": "Unknown"}
        try:
            response = requests.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {access_token}"}
            )
            if response.status_code == 200:
                return response.json()
            else:
                return {"displayName": "Unknown"}
        except Exception:
            return {"displayName": "Unknown"}

def main():
    # Load credentials from environment variables
    load_dotenv()
    
    # Initialize authenticator
    auth = GraphAuthenticator()

    # Authenticate
    if not auth.authenticate(force_refresh=True):
        print("Authentication failed")
        exit(1)

    # List shared items
    shared_items = auth.list_shared_items()
    if not shared_items:
        print("No shared items found")
        exit(1)

    # Display folders and get user selection
    shared_folders = auth.display_shared_folders(shared_items)
    if shared_folders:
        try:
            folder_choice = int(input("\nEnter the number of the folder you want to open: ")) - 1
            if 0 <= folder_choice < len(shared_folders):
                chosen_folder = shared_folders[folder_choice]
                folder_web_url = chosen_folder["webUrl"]
                print(f"\nOpening shared folder: {folder_web_url}")
                webbrowser.open(folder_web_url)
            else:
                print("Invalid folder number")
        except ValueError:
            print("Please enter a valid number")

if __name__ == "__main__":
    main()
