import os, sys, json
from dotenv import load_dotenv
import msal, requests
load_dotenv()

TENANT_ID = os.environ["TENANT_ID"]
CLIENT_ID = os.environ["CLIENT_ID"]
CLIENT_SECRET = os.environ["CLIENT_VALUE"]

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]
BASE = "https://api.powerbi.com/v1.0/myorg"


def get_token() -> str:
    app = msal.ConfidentialClientApplication(
        CLIENT_ID, authority=AUTHORITY, client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_for_client(scopes=SCOPE)
    if "access_token" not in result:
        sys.exit(f"Token error: {result.get('error')}: {result.get('error_description')}")
    return result["access_token"]


def call(method: str, path: str, token: str, body=None):
    r = requests.request(
        method, f"{BASE}{path}",
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        json=body, timeout=30,
    )
    if not r.ok:
        sys.exit(f"{method} {path} -> {r.status_code}: {r.text}")
    return r.json() if r.text else {}


if __name__ == "__main__":
    token = get_token()
    print("1) Token acquired")

    groups = call("GET", "/groups", token)["value"]
    print("2) Workspaces:", [(g["name"], g["id"]) for g in groups])
    if not groups:
        sys.exit("No workspaces: add the service principal to a workspace (setup step 6).")

    ws_id = groups[0]["id"]
    datasets = call("GET", f"/groups/{ws_id}/datasets", token)["value"]
    print("3) Semantic models:", [(d["name"], d["id"]) for d in datasets])

    if datasets:
        ds_id = datasets[0]["id"]
        dax = {"queries": [{"query": "EVALUATE ROW(\"Now\", NOW())"}],
               "serializerSettings": {"includeNulls": True}}
        res = call("POST", f"/groups/{ws_id}/datasets/{ds_id}/executeQueries", token, dax)
        print("4) DAX result:", json.dumps(res["results"][0]["tables"][0]["rows"], indent=2))