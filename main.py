import os
from msal import PublicClientApplication
# MSAL Python の設定
CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["https://graph.microsoft.com/.default"]

app = PublicClientApplication(
    CLIENT_ID,
    authority=AUTHORITY)

result = None

# We now check the cache to see
# whether we already have some accounts that the end user already used to sign in before.
accounts = app.get_accounts()
if accounts:
    # If so, you could then somehow display these accounts and let end user choose
    print("Pick the account you want to use to proceed:")
    for a in accounts:
        print(a["username"])
    # Assuming the end user chose this one
    chosen = accounts[0]
    # Now let's try to find a token in cache for this account
    result = app.acquire_token_silent(["your_scope"], account=chosen)

if not result:
    # So no suitable token exists in cache. Let's get a new one from AAD.
    result = app.acquire_token_interactive(scopes=["openid profile email User.Read"])
    accounts = app.get_accounts()
    print("Available accounts:")
    for a in accounts:
        print(a["username"])

if "access_token" in result:
    print(f"Access Token: {result['access_token']}")  # Yay!
if "id_token" in result:
    print(f"ID Token: {result['id_token']}")  # Yay!
    print(f"ID Token Claim: {result['id_token_claims']}")
else:
    print(result.get("error"))
    print(result.get("error_description"))
    print(result.get("correlation_id"))  # You may need this when reporting a bug
