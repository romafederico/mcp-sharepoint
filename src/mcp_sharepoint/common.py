import os
import logging
from urllib.parse import urlparse

import msal
import requests
from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler('mcp_sharepoint.log'), logging.StreamHandler()]
)
logger = logging.getLogger('mcp_sharepoint')

# Load environment variables
load_dotenv()

# Configuration
SHP_ID_APP = os.getenv('SHP_ID_APP')
SHP_ID_APP_SECRET = os.getenv('SHP_ID_APP_SECRET')
SHP_SITE_URL = os.getenv('SHP_SITE_URL')
SHP_DOC_LIBRARY = os.getenv('SHP_DOC_LIBRARY', 'Shared Documents/mcp_server')
SHP_TENANT_ID = os.getenv('SHP_TENANT_ID')

if not SHP_SITE_URL:
    logger.error("SHP_SITE_URL environment variable not set.")
    raise ValueError("SHP_SITE_URL environment variable not set.")
if not SHP_ID_APP:
    logger.error("SHP_ID_APP environment variable not set.")
    raise ValueError("SHP_ID_APP environment variable not set.")
if not SHP_ID_APP_SECRET:
    logger.error("SHP_ID_APP_SECRET environment variable not set.")
    raise ValueError("SHP_ID_APP_SECRET environment variable not set.")
if not SHP_TENANT_ID:
    logger.error("SHP_TENANT_ID environment variable not set.")
    raise ValueError("SHP_TENANT_ID environment variable not set.")

# Initialize MCP server
mcp = FastMCP(
    name="mcp_sharepoint",
    instructions=f"This server provides tools to interact with SharePoint documents and folders in {SHP_DOC_LIBRARY}"
)


class GraphClient:
    """Microsoft Graph API client with automatic token management."""

    GRAPH_BASE = "https://graph.microsoft.com/v1.0"
    SCOPE = ["https://graph.microsoft.com/.default"]

    def __init__(self, tenant_id, client_id, client_secret, site_url, doc_library):
        self._app = msal.ConfidentialClientApplication(
            client_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=client_secret,
        )
        self._token_cache = None
        self.site_url = site_url
        self.doc_library = doc_library
        self.site_id = None
        self.drive_id = None

        self._resolve_ids()

    # -- Token management --

    def _get_token(self):
        result = self._app.acquire_token_for_client(scopes=self.SCOPE)
        if "access_token" not in result:
            error = result.get("error_description", result.get("error", "Unknown error"))
            raise RuntimeError(f"Failed to acquire token: {error}")
        return result["access_token"]

    def _headers(self):
        return {"Authorization": f"Bearer {self._get_token()}"}

    # -- HTTP helpers --

    def _merge_headers(self, kwargs):
        """Merge caller-provided headers with auth headers."""
        extra = kwargs.pop("headers", None) or {}
        merged = self._headers()
        merged.update(extra)
        return merged

    def get(self, path, **kwargs):
        url = f"{self.GRAPH_BASE}{path}" if path.startswith("/") else path
        resp = requests.get(url, headers=self._merge_headers(kwargs), **kwargs)
        resp.raise_for_status()
        return resp

    def post(self, path, **kwargs):
        url = f"{self.GRAPH_BASE}{path}" if path.startswith("/") else path
        resp = requests.post(url, headers=self._merge_headers(kwargs), **kwargs)
        resp.raise_for_status()
        return resp

    def put(self, path, **kwargs):
        url = f"{self.GRAPH_BASE}{path}" if path.startswith("/") else path
        resp = requests.put(url, headers=self._merge_headers(kwargs), **kwargs)
        resp.raise_for_status()
        return resp

    def patch(self, path, **kwargs):
        url = f"{self.GRAPH_BASE}{path}" if path.startswith("/") else path
        resp = requests.patch(url, headers=self._merge_headers(kwargs), **kwargs)
        resp.raise_for_status()
        return resp

    def delete(self, path, **kwargs):
        url = f"{self.GRAPH_BASE}{path}" if path.startswith("/") else path
        resp = requests.delete(url, headers=self._merge_headers(kwargs), **kwargs)
        resp.raise_for_status()
        return resp

    # -- Initialization --

    def _resolve_ids(self):
        """Resolve site_id and drive_id from the SharePoint site URL."""
        parsed = urlparse(self.site_url)
        hostname = parsed.hostname  # e.g. tenant.sharepoint.com
        site_path = parsed.path.rstrip("/")  # e.g. /sites/MySite

        # Get site ID
        resp = self.get(f"/sites/{hostname}:{site_path}")
        site_data = resp.json()
        self.site_id = site_data["id"]
        logger.info(f"Resolved site_id: {self.site_id}")

        # Get drive ID matching the document library
        # SHP_DOC_LIBRARY may be "Shared Documents" or "Shared Documents/subfolder"
        # The drive name corresponds to the root library name
        library_name = self.doc_library.split("/")[0]

        resp = self.get(f"/sites/{self.site_id}/drives")
        drives = resp.json().get("value", [])
        for drive in drives:
            if drive["name"] == library_name:
                self.drive_id = drive["id"]
                break

        if not self.drive_id:
            # Fall back: try matching on the drive's webUrl containing the library name
            for drive in drives:
                if library_name.replace(" ", "%20") in drive.get("webUrl", ""):
                    self.drive_id = drive["id"]
                    break

        if not self.drive_id:
            available = [d["name"] for d in drives]
            raise RuntimeError(
                f"Could not find drive matching '{library_name}'. "
                f"Available drives: {available}"
            )
        logger.info(f"Resolved drive_id: {self.drive_id}")

    # -- Path helpers --

    def drive_path(self, sub_path=None):
        """Return the Graph API path prefix for items under the doc library.

        If SHP_DOC_LIBRARY is "Shared Documents/subfolder", the drive root is
        "Shared Documents" and we need to include "subfolder" in the item path.
        """
        parts = self.doc_library.split("/", 1)
        base = parts[1] if len(parts) > 1 else ""

        if sub_path:
            full = f"{base}/{sub_path}".strip("/")
        else:
            full = base

        if full:
            return f"/drives/{self.drive_id}/root:/{full}:"
        else:
            return f"/drives/{self.drive_id}/root"

    def drive_item_by_id(self, item_id):
        """Return the Graph API path for a drive item by ID."""
        return f"/drives/{self.drive_id}/items/{item_id}"


# Initialize Graph client
graph = GraphClient(SHP_TENANT_ID, SHP_ID_APP, SHP_ID_APP_SECRET, SHP_SITE_URL, SHP_DOC_LIBRARY)
