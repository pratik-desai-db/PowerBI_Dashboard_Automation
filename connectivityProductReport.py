#Working Code

class _SimpleToken:
    def __init__(self, access_token: str):
        self.tokenType = "Bearer"
        self.accessToken = access_token


import os
import io
import re
import jwt
import pandas as pd
import automationassets
from urllib.parse import urlparse
from msal import ConfidentialClientApplication
from office365.sharepoint.client_context import ClientContext
from datetime import datetime, timezone, timedelta
# ------------- NEW: cryptography for PFX -> PEM -------------
from cryptography.hazmat.primitives.serialization import pkcs12, Encoding, PrivateFormat, NoEncryption
from cryptography.hazmat.primitives import hashes


def _ctx_with_token(access_token: str) -> ClientContext:
    # return a callable that yields a token object (what the SDK expects)
    ctx = ClientContext(SHAREPOINT_SITE_URL).with_access_token(lambda: _SimpleToken(access_token))

    # Make BOTH sides timezone-aware (UTC) so comparisons don't crash
    ctx._auth_context._token_expires = datetime.now(timezone.utc) + timedelta(minutes=55)
    # Ensure the clock used by the SDK is also UTC-aware
    try:
        ctx._auth_context._clock = lambda: datetime.now(timezone.utc)
    except Exception:
        pass

    return ctx

# ================== LOAD AUTOMATION VARIABLES ==================
# Use your own variable names or replace with literals directly
TENANT_ID = automationassets.get_automation_variable("TENANT_ID")                     # e.g. "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
CLIENT_ID = automationassets.get_automation_variable("CLIENT_ID")                     # Azure AD App (client) ID
CERT_NAME = automationassets.get_automation_variable("CERT_NAME") or "SharePointCert" # Automation Certificate asset name
CERT_PASSWORD = None #or None     # if your Automation cert has a password
# SharePoint site & folders
SHAREPOINT_SITE_URL = automationassets.get_automation_variable("SHAREPOINT_SITE_URL")  # e.g. "https://contoso.sharepoint.com/sites/SPSandBox"
INPUT_LIBRARY = automationassets.get_automation_variable("INPUT_LIBRARY")              # e.g. "/sites/SPSandBox/PythonRunbook/Input"
OUTPUT_LIBRARY = automationassets.get_automation_variable("OUTPUT_LIBRARY")            # e.g. "/sites/SPSandBox/PythonRunbook/Output"
OUTPUT_FILENAME = automationassets.get_automation_variable("OUTPUT_FILENAME") or "Final_processed_data_all_months.xlsx"

# Optional: Use a stored thumbprint; we can also compute it from the cert
THUMBPRINT = automationassets.get_automation_variable("THUMBPRINT") or None # optional

# ================== CERTIFICATE LOADING (PFX -> PEM) ==================
def load_private_key_from_automation_certificate(cert_name: str, password: str = None) -> tuple:
    print(f"🔑 Fetching certificate '{cert_name}' from Automation Assets...")
    pfx_bytes = automationassets.get_automation_certificate(cert_name)
    if not pfx_bytes:
        raise RuntimeError(f"❌ Certificate '{cert_name}' not found or empty!")
 
    pwd_bytes = password.encode("utf-8") if password else None
    private_key, cert, _ = pkcs12.load_key_and_certificates(pfx_bytes, pwd_bytes)
    if private_key is None or cert is None:
        raise RuntimeError("❌ Failed to load private key or certificate from PFX")
 
    private_key_pem = private_key.private_bytes(
        encoding=Encoding.PEM,
        format=PrivateFormat.PKCS8,
        encryption_algorithm=NoEncryption()
    ).decode("utf-8")
 
    thumbprint = cert.fingerprint(hashes.SHA1()).hex().upper()
    print(f"✅ Certificate loaded. Thumbprint: {thumbprint}")
 
    return private_key_pem, thumbprint

# ================== AUTHENTICATION (APP CERT) ==================
def get_sharepoint_access_token() -> str:
    private_key_pem, computed_thumbprint = load_private_key_from_automation_certificate(CERT_NAME, CERT_PASSWORD)
    thumb = (THUMBPRINT or computed_thumbprint)

    sp_base = _sharepoint_resource_base(SHAREPOINT_SITE_URL)  # e.g. https://deutscheboerse.sharepoint.com
    scopes = [f"{sp_base}/.default"]

    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential={"private_key": private_key_pem, "thumbprint": thumb},
    )

    token_result = app.acquire_token_for_client(scopes=scopes)
    if "access_token" not in token_result:
        raise RuntimeError(f"Failed to acquire token: {token_result.get('error_description') or token_result}")
    return token_result["access_token"]






def _sharepoint_resource_base(site_url: str) -> str:
    """
    Given 'https://contoso.sharepoint.com/sites/SPSandBox' -> 'https://contoso.sharepoint.com'
    """
    u = urlparse(site_url)
    return f"{u.scheme}://{u.netloc}"

# ================== SHAREPOINT HELPERS ==================

def download_files_from_sharepoint():
    access_token = get_sharepoint_access_token()
    ctx = _ctx_with_token(access_token)

    folder = ctx.web.get_folder_by_server_relative_url(INPUT_LIBRARY)
    files = folder.files
    ctx.load(files)
    ctx.execute_query()

    for file in files:
        name = file.properties["Name"]
        if name.lower().endswith((".xlsx", ".xls", ".csv")):
            print(f"📥 Downloading: {name}")
            download = file.open_binary_stream()
            ctx.execute_query()
            yield name, io.BytesIO(download.value)


def upload_to_sharepoint(file_name: str, file_content: io.BytesIO):
    access_token = get_sharepoint_access_token()
    ctx = _ctx_with_token(access_token)

    target_folder = ctx.web.get_folder_by_server_relative_url(OUTPUT_LIBRARY)
    file_content.seek(0)
    target_folder.upload_file(file_name, file_content.getvalue())
    ctx.execute_query()
    print(f"✅ Uploaded {file_name} to {OUTPUT_LIBRARY}")


# ================== TRANSFORM HELPERS ==================
def convert_bandwidth(bandwidth):
    """
    Converts 'Kbit/s', 'Mbit/s', 'Gbit/s' -> Kbit/s (float)
    Returns None if not parseable.
    """
    if not isinstance(bandwidth, str):
        return None
    s = bandwidth.strip().replace(",", "")
    # Normalize variants like 'Mbps', 'Gbps', 'Kbps'
    s = (s.replace("Mbps", "Mbit/s")
           .replace("Gbps", "Gbit/s")
           .replace("Kbps", "Kbit/s"))

    try:
        if "Mbit/s" in s:
            return float(s.replace(" Mbit/s", "").replace("Mbit/s", "")) * 1024
        elif "Gbit/s" in s:
            return float(s.replace(" Gbit/s", "").replace("Gbit/s", "")) * 1024 * 1024
        elif "Kbit/s" in s:
            return float(s.replace(" Kbit/s", "").replace("Kbit/s", ""))
        else:
            # maybe it's a bare number, assume Kbit/s
            return float(s)
    except Exception:
        return None

def extract_month_from_filename(name: str) -> str:
    # Matches 'YYYY-MM' at the start; returns 'Unknown' if not present
    m = re.match(r"(\d{4}-\d{2})", name)
    return m.group(1) if m else "Unknown"

# ================== MAIN PROCESSING ==================
def main():
    input_files = list(download_files_from_sharepoint())
    if not input_files:
        raise FileNotFoundError("No input files found in SharePoint input folder.")

    all_data = []
    for file_name, file_stream in input_files:
        month_str = extract_month_from_filename(file_name)

        if file_name.lower().endswith(".csv"):
            df = pd.read_csv(file_stream)  # add encoding if needed
        else:
            df = pd.read_excel(file_stream, engine="openpyxl")

        # Ensure expected columns exist
        expected_cols = {"SCON: Service Name", "SCON: Bandwidth"}
        missing = expected_cols - set(df.columns)
        if missing:
            print(f"⚠️ Skipping {file_name}: missing columns {missing}")
            continue

        # Transformations
        df["SCON: Bandwidth (Kbit/s)"] = df["SCON: Bandwidth"].apply(convert_bandwidth)
        df["SCON: Bandwidth (Mbit/s)"] = df["SCON: Bandwidth (Kbit/s)"] / 1024.0
        df["SCON: Service Name"] = df["SCON: Service Name"].apply(
            lambda x: x.split(" - ")[-1] if isinstance(x, str) else x
        )
        df["Month"] = month_str

        df = df[["SCON: Service Name", "SCON: Bandwidth (Mbit/s)", "Month"]]
        all_data.append(df)

    if not all_data:
        raise RuntimeError("No valid files after processing (missing columns or empty).")

    new_data = pd.concat(all_data, ignore_index=True)

    # Merge with existing output file if it exists
    try:
        token = get_sharepoint_access_token()
        ctx = _ctx_with_token(token)
        output_file_ref = ctx.web.get_file_by_server_relative_url(f"{OUTPUT_LIBRARY}/{OUTPUT_FILENAME}")
        download = output_file_ref.open_binary_stream()
        ctx.execute_query()
        output_file_data = download.value
        existing_data = pd.read_excel(io.BytesIO(output_file_data), engine="openpyxl")
        final_data = pd.concat([existing_data, new_data], ignore_index=True)
    except Exception as ex:
        print(f"ℹ️ No existing output or failed to read it. Creating new file. Details: {ex}")
        final_data = new_data

    # Save to memory & upload
    output_stream = io.BytesIO()
    final_data.to_excel(output_stream, index=False)
    output_stream.seek(0)
    upload_to_sharepoint(OUTPUT_FILENAME, output_stream)

    print(f"🎯 All files processed and saved to {OUTPUT_FILENAME} in SharePoint.")

if __name__ == "__main__":
    main()
 