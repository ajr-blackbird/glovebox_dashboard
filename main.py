import msal
import requests
import pandas as pd

TENANT_ID = "9604be93-3a1c-455b-ad60-3413fb5062c7"
CLIENT_ID = "88423d6a-46fc-4882-ac30-95012d4d0829"
SITE_HOST = "https://blackbirdtitanium-my.sharepoint.com"
SITE_PATH = "/personal/andrew_blackbirdtitanium_com/Lists"
LIST_NAME = "Glovebox_Maintenance_v2"



def main():
    # 1. Sign in with a device code
    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    )
    flow = app.initiate_device_flow(scopes=["Sites.Read.All"])
    print(flow["message"])  # follow the URL and enter the code shown
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise SystemExit(f"Sign-in failed: {result.get('error_description')}")
    headers = {"Authorization": f"Bearer {result['access_token']}"}

    # 2. Find the site ID
    site = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{SITE_HOST}:{SITE_PATH}",
        headers=headers,
    ).json()
    site_id = site["id"]

    # 3. Find the list ID by display name
    lists = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists",
        headers=headers,
        params={"$filter": f"displayName eq '{LIST_NAME}'"},
    ).json()["value"]
    list_id = lists[0]["id"]

    # 4. Read the items (fields only), following pages
    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items"
    params = {"expand": "fields", "$top": 500}
    rows = []
    while url:
        page = requests.get(url, headers=headers, params=params).json()
        rows += [item["fields"] for item in page["value"]]
        url = page.get("@odata.nextLink")
        params = None  # the nextLink already contains the query

    # 5. Load into pandas and check
    df = pd.DataFrame(rows)
    print(df.shape)
    print(df.columns.tolist())
    print(df.head())


if __name__ == "__main__":
    main()
