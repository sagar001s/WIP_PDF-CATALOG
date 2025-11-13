import msal
import requests
from typing import Optional, List, Dict
import json,logging
import os
import time
from dotenv import load_dotenv

class GraphAuthenticator:
    def __init__(self, tenant_id: str = None, client_id: str = None, client_secret: str = None, redirect_uri: str = "http://localhost:5050/callback"):
        """
        Initialize the GraphAuthenticator with Azure AD credentials.

        Args:
            tenant_id (str, optional): Azure tenant ID. Loaded from env if not provided.
            client_id (str, optional): Azure client ID. Loaded from env if not provided.
            client_secret (str, optional): Azure client secret. Loaded from env if not provided.
            redirect_uri (str, optional): Redirect URI used for interactive auth.
        """
        load_dotenv()
        self.tenant_id = tenant_id or os.getenv("AZURE_TENANT_ID")
        self.client_id = client_id or os.getenv("AZURE_CLIENT_ID")
        self.client_secret = client_secret or os.getenv("AZURE_CLIENT_SECRET")
        self.redirect_uri = redirect_uri
        self.authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        self.scopes = [
            "User.Read",
            "Files.Read.All",
            "Files.ReadWrite.All",
            "Sites.Read.All",
            "Sites.ReadWrite.All"
        ]
        self.access_token = None
        self.headers = None
        self.token_expires_at = None

        self.app = msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret,
            token_cache=msal.SerializableTokenCache()
        )


    def is_token_expired(self) -> bool:
        """Check if the current token is expired or about to expire."""
        return not self.token_expires_at or time.time() + 300 > self.token_expires_at

    def ensure_valid_token(self, session, user_id: str) -> bool:
        """
        Ensure we have a valid token by attempting silent token acquisition.

        Args:
            session (flask.session): Flask session object (per-user).
            user_id (str): Unique identifier for the user.

        Returns:
            bool: True if valid token is loaded, False otherwise.
        """
        self.load_token_cache_from_session(session, user_id)

        if self.access_token and not self.is_token_expired():
            return True

        accounts = self.app.get_accounts()
        if accounts:
            result = self.app.acquire_token_silent(self.scopes, account=accounts[0])
            if result and "access_token" in result:
                self.access_token = result["access_token"]
                self.headers = {"Authorization": f"Bearer {self.access_token}"}
                self.token_expires_at = time.time() + result.get("expires_in", 3600)
                self.save_token_cache_to_session(session, user_id)
                return True

        return False

    def get_auth_url(self) -> str:
        """
        Generate the Microsoft login URL for user authorization.

        Returns:
            str: Authorization URL.
        """
        return (
            f"https://login.microsoftonline.com/{self.tenant_id}/oauth2/v2.0/authorize?"
            f"client_id={self.client_id}&response_type=code&redirect_uri={self.redirect_uri}"
            f"&scope={' '.join(self.scopes)}&response_mode=query"
        )

    def exchange_code_for_token(self, auth_code: str) -> Optional[Dict]:
        """
        Exchange authorization code for token. Does NOT save to session.

        Returns:
            dict: Token response if successful, else None
        """
        try:
            result = self.app.acquire_token_by_authorization_code(
                auth_code,
                scopes=self.scopes,
                redirect_uri=self.redirect_uri
            )
            if 'access_token' in result:
                self.access_token = result['access_token']
                self.headers = {"Authorization": f"Bearer {self.access_token}"}
                self.token_expires_at = time.time() + result.get("expires_in", 3600)
                print("Token acquisition successful.",result)
                return result
            return None
        except Exception as e:
            return None

    def make_request(self, url: str, method: str = "GET", **kwargs):
        """
        Make an authenticated request to Microsoft Graph API.

        Args:
            url (str): API endpoint URL.
            method (str): HTTP method.
            **kwargs: Additional request args.

        Returns:
            Optional[requests.Response]: Response object if successful, else None.
        """
        if not self.access_token:
            return None

        kwargs['headers'] = {**kwargs.get('headers', {}), **self.headers}
        response = requests.request(method, url, **kwargs)

        if response.status_code == 401:
            return None

        return response
    
    def ensure_app_token(self) -> str:
        """
        APP MODE: Generates or refreshes a Microsoft Graph App-Only token.
        Uses client_credentials flow.
        """
        tenant_id = os.getenv("AZURE_TENANT_ID", self.tenant_id)
        client_id = os.getenv("AZURE_CLIENT_ID", self.client_id)
        client_secret = os.getenv("AZURE_CLIENT_SECRET", self.client_secret)

        token_url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"

        data = {
            "client_id": client_id,
            "client_secret": client_secret,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        }

        # Reuse app token if still valid
        if self.access_token and not self.is_token_expired():
            # Make sure headers are set
            self.headers = {"Authorization": f"Bearer {self.access_token}"}
            return self.access_token

        resp = requests.post(token_url, data=data)

        if resp.status_code != 200:
            raise Exception(f"App token fetch failed: {resp.text}")

        token_data = resp.json()
        access_token = token_data["access_token"]
        expires_in = token_data.get("expires_in", 3600)

        # Save token
        self.access_token = access_token
        self.token_expires_at = time.time() + expires_in
        self.headers = {"Authorization": f"Bearer {access_token}"}

        return access_token


    def get_user_info(self) -> Dict:
        """
        Fetch the authenticated user's profile from Graph.

        Returns:
            Dict: User profile or fallback.
        """
        if not self.access_token:
            return {}

        try:
            response = requests.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {self.access_token}"}
            )
            if response.status_code == 200:
                user_info = response.json()
                return user_info
            return {}
        except Exception as e:
            return {}
        except Exception as e:
            return {}


    def save_token_cache_to_session(self, session, user_id: str):
        """Save token cache to Flask session with user-specific key.
        
        Args:
            session: Flask session object
            user_id (str): Unique identifier for the user
        """
        if hasattr(self.app.token_cache, 'serialize'):
            session[f'token_cache_{user_id}'] = self.app.token_cache.serialize()

    def load_token_cache_from_session(self, session, user_id: str):
        """Load token cache from Flask session using user-specific key.
        
        Args:
            session: Flask session object
            user_id (str): Unique identifier for the user
        """
        cache_key = f'token_cache_{user_id}'
        if cache_key in session and hasattr(self.app.token_cache, 'deserialize'):
            self.app.token_cache.deserialize(session[cache_key])
            
    def validate_bearer_token(self, auth_header: str) -> dict:
        """
        Validates a Microsoft Graph bearer token by calling the /me endpoint.
        Returns user info if valid, or an error if invalid.
        """
        if not auth_header or not auth_header.startswith("Bearer "):
            return {
                "success": False,
                "error": "Missing or invalid Authorization header format",
                "status_code": 400
            }

        token = auth_header.split(" ", 1)[1]

        try:
                # Verify token by calling Microsoft Graph /me endpoint
                response = requests.get(
                    "https://graph.microsoft.com/v1.0/me",
                    headers={"Authorization": f"Bearer {token}"}
                )

                if response.status_code == 200:
                    user_info = response.json()
                    return {
                        "success": True,
                        "user_id": user_info.get("id"),
                        "user_principal": user_info.get("userPrincipalName"),
                        "user_name": user_info.get("displayName"),
                        "claims": user_info,
                        "version": "v1.0"
                    }
                else:
                    return {
                        "success": False,
                        "error": f"Graph API returned {response.status_code}: {response.text}",
                        "status_code": response.status_code
                    }

        except Exception as e:
            return {
                "success": False,
                "error": f"Unexpected error during token validation: {str(e)}",
                "status_code": 500
            } 