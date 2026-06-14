# =============================================================
#  CONFIGURATION TEMPLATE — copy this file to config.py
#  and fill in your actual values
# =============================================================

# ── URLs ──────────────────────────────────────────────────────
PRODUCTS_URL   = "https://itools-prod.ef.uk.com/www/clientView/products"
CANDIDATES_URL = "https://itools-prod.ef.uk.com/www/clientView/candidates"

# ── Excel file ────────────────────────────────────────────────
EXCEL_FILE = "data-test.xlsx"

# ── Cookies ───────────────────────────────────────────────────
# How to get cookies:
#   1. Log in to https://itools-prod.ef.uk.com in Chrome
#   2. Press F12 → Application tab → Cookies → itools-prod.ef.uk.com
#   3. Copy each cookie Name + Value and paste below

COOKIES = [
    {
        "name": "GCP_IAP_UID",
        "value": "PASTE_YOUR_VALUE_HERE",
        "domain": "itools-prod.ef.uk.com",
        "path": "/",
        "httpOnly": False,
        "secure": True,
        "sameSite": "None",
    },
    {
        "name": "__Host-GCP_IAP_AUTH_TOKEN_XXXXXXXXXXXXXXXX",
        "value": "PASTE_YOUR_TOKEN_HERE",
        "domain": "itools-prod.ef.uk.com",
        "path": "/",
        "httpOnly": True,
        "secure": True,
        "sameSite": "None",
    },
    {
        "name": "_ga",
        "value": "PASTE_YOUR_VALUE_HERE",
        "domain": ".ef.uk.com",
        "path": "/",
        "httpOnly": False,
        "secure": False,
        "sameSite": "Lax",
    },
    {
        "name": "_ga_XXXXXXXXXX",
        "value": "PASTE_YOUR_VALUE_HERE",
        "domain": ".ef.uk.com",
        "path": "/",
        "httpOnly": False,
        "secure": False,
        "sameSite": "Lax",
    },
]
