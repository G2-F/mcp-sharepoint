import os, logging, json, webbrowser
from datetime import datetime, timezone
from pathlib import Path
from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential
from office365.runtime.auth import authentication_context

# Monkey-patch the Office365 library to fix datetime comparison bug
# The library initializes _token_expires with timezone-naive datetime.max
# but compares it with timezone-aware datetime.now(timezone.utc)
_original_init = authentication_context.AuthenticationContext.__init__

def _patched_init(self, *args, **kwargs):
    _original_init(self, *args, **kwargs)
    # Replace naive datetime.max with timezone-aware version
    self._token_expires = datetime.max.replace(tzinfo=timezone.utc)

authentication_context.AuthenticationContext.__init__ = _patched_init
logger_init = logging.getLogger('mcp_sharepoint')
logger_init.info("Applied monkey-patch for Office365 datetime comparison bug")

# MSAL for OAuth device code flow
try:
    import msal
    MSAL_AVAILABLE = True
except ImportError:
    MSAL_AVAILABLE = False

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

# OAuth settings
SHP_AUTH_MODE = os.getenv('SHP_AUTH_MODE', 'app')  # 'app' or 'user'
TOKEN_CACHE_FILE = Path.home() / '.mcp_sharepoint_token_cache.json'

if not SHP_SITE_URL:
    logger.error("SHP_SITE_URL environment variable not set.")
    raise ValueError("SHP_SITE_URL environment variable not set.")
if not SHP_ID_APP:
    logger.error("SHP_ID_APP environment variable not set.")
    raise ValueError("SHP_ID_APP environment variable not set.")

# Initialize MCP server
mcp = FastMCP(
    name="mcp_sharepoint",
    instructions=f"This server provides tools to interact with SharePoint documents and folders in {SHP_DOC_LIBRARY}"
)

def _load_token_cache():
    """Load MSAL token cache from file"""
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE_FILE.exists():
        cache.deserialize(TOKEN_CACHE_FILE.read_text())
    return cache

def _save_token_cache(cache):
    """Save MSAL token cache to file"""
    if cache.has_state_changed:
        TOKEN_CACHE_FILE.write_text(cache.serialize())

def _get_user_token():
    """Get access token using device code flow (user login)"""
    if not MSAL_AVAILABLE:
        raise ImportError("msal package required for user auth. Install with: pip install msal")

    if not SHP_TENANT_ID:
        raise ValueError("SHP_TENANT_ID environment variable required for user auth")

    # Extract SharePoint host from site URL
    from urllib.parse import urlparse
    parsed = urlparse(SHP_SITE_URL)
    sharepoint_host = parsed.netloc  # e.g., "g2ftechnologies.sharepoint.com"

    # Scopes for SharePoint REST API
    scopes = [f"https://{sharepoint_host}/AllSites.Manage"]

    cache = _load_token_cache()

    app = msal.PublicClientApplication(
        SHP_ID_APP,
        authority=f"https://login.microsoftonline.com/{SHP_TENANT_ID}",
        token_cache=cache
    )

    # Try to get token silently first (from cache)
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(scopes, account=accounts[0])
        if result and "access_token" in result:
            logger.info("Using cached token for user authentication")
            _save_token_cache(cache)
            return result["access_token"]

    # No cached token, use interactive browser login
    logger.info("Opening browser for Microsoft login...")

    try:
        # Interactive flow - opens browser, user logs in, token returned automatically
        result = app.acquire_token_interactive(
            scopes=scopes,
            prompt="select_account"  # Always show account picker
        )
    except Exception as e:
        logger.error(f"Interactive auth failed: {e}")
        raise Exception(f"Browser authentication failed: {e}")

    if "access_token" not in result:
        error = result.get("error_description", result.get("error", "Unknown error"))
        raise Exception(f"Authentication failed: {error}")

    logger.info("User authentication successful!")
    _save_token_cache(cache)
    return result["access_token"]

def _create_context_with_token(token):
    """Create SharePoint context using an access token"""
    from office365.runtime.auth.token_response import TokenResponse

    def token_provider():
        """Return token in the format expected by office365 library"""
        return TokenResponse(token_type="Bearer", access_token=token)

    ctx = ClientContext(SHP_SITE_URL)
    ctx.with_access_token(token_provider)
    return ctx

def _create_app_context():
    """Create SharePoint context using app credentials (original method)"""
    if not SHP_ID_APP_SECRET:
        raise ValueError("SHP_ID_APP_SECRET environment variable required for app auth")
    credentials = ClientCredential(SHP_ID_APP, SHP_ID_APP_SECRET)
    return ClientContext(SHP_SITE_URL).with_credentials(credentials)

# Initialize SharePoint context based on auth mode
if SHP_AUTH_MODE == 'user':
    logger.info("Using user authentication (OAuth device code flow)")
    try:
        _user_token = _get_user_token()
        sp_context = _create_context_with_token(_user_token)
    except Exception as e:
        logger.error(f"User authentication failed: {e}")
        raise
else:
    logger.info("Using app authentication (client credentials)")
    if not SHP_ID_APP_SECRET:
        logger.error("SHP_ID_APP_SECRET environment variable not set.")
        raise ValueError("SHP_ID_APP_SECRET environment variable not set.")
    credentials = ClientCredential(SHP_ID_APP, SHP_ID_APP_SECRET)
    sp_context = ClientContext(SHP_SITE_URL).with_credentials(credentials)
