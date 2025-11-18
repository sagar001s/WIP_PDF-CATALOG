# shared_handlers.py

from oauth_login import GraphAuthenticator
from graph_ppt_handler import GraphPowerPointHandler
import os

site_url = os.getenv("SITE_URL")

auth = GraphAuthenticator(redirect_uri=f"{site_url}/callback")
ppt_handler = GraphPowerPointHandler(auth)
