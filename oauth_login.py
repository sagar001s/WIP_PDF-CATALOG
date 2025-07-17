import msal
import requests
import webbrowser
from typing import Optional, List, Dict
import json
import os
import time
from dotenv import load_dotenv

class GraphAuthenticator:
    def __init__(self, tenant_id: str = None, client_id: str = None, client_secret: str = None, redirect_uri: str = "http://localhost:5000/callback"):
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

    def exchange_code_for_token(self, auth_code: str, session, user_id: str) -> bool:
        """
        Exchange an authorization code for an access token.

        Args:
            auth_code (str): Code received from Microsoft login redirect.
            session (flask.session): Flask session object to persist token.
            user_id (str): Unique identifier for the user.

        Returns:
            bool: True if token acquired, else False.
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
                self.save_token_cache_to_session(session, user_id)
                return True
            return False
        except Exception as e:
            print(f"Error acquiring token: {str(e)}")
            return False

    def make_request(self, url: str, method: str = "GET", **kwargs) -> Optional[requests.Response]:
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

    def get_user_info(self) -> Dict:
        """
        Fetch the authenticated user's profile from Graph.

        Returns:
            Dict: User profile or fallback.
        """
        if not self.access_token:
            return {"displayName": "Unknown"}

        try:
            response = requests.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {self.access_token}"}
            )
            if response.status_code == 200:
                return response.json()
            return {"displayName": "Unknown"}
        except:
            return {"displayName": "Unknown"}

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
