#Working_Code

class _SimpleToken:
    def __init__(self, access_token: str):
        self.tokenType = "Bearer"
        self.accessToken = access_token

import pandas as pd
from datetime import datetime, timezone, timedelta
import io
import automationassets
from office365.sharepoint.client_context import ClientContext
from msal import ConfidentialClientApplication
from cryptography.hazmat.primitives.serialization import pkcs12, Encoding, PrivateFormat, NoEncryption
from cryptography.hazmat.primitives import hashes

# Define your category lists and categories here...

categories_10G_MD = [
    'co_lo_emdi', 
    'co_lo_emdi_eobi_fut', 
    'co_lo_emdi_eobi_fut_opt',
    'co_lo_eobi_fut', 
    'co_lo_eobi_fut_opt'
]

categories_10G_OE = [
    'co_lo_eti'    
]

categories_session = [
    'eurex_eti_back_office_session', 
    'eurex_fix_lf_trading_session',
    'eurex_fix_lf_session_back_office',
    'eurex_eti_lf_light_sessions_50t_s',
    'eurex_eti_lf_full_sessions_150t_s'
]

categories_ETI_HF_Session = [
    'eurex_eti_hf_light_sessions_50t_s', 
    'eurex_eti_hf_full_sessions_150t_s',
    'eurex_eti_hf_ultra_sessions'
]

categories_MIC_80Mbps = [
    'mic_80_mbit_s_a', 
    'mic_80_mbit_s_b',
    'mic_80_mbit_s_c', 
    'mic_80_mbit_s_other_locations'
]

categories_GUI_Channel = [
    'gui_channel_mic_1_mbit_s_a',
    'gui_channel_mic_1_mbit_s_b',
    'gui_channel_mic_1_mbit_s_c',
    'gui_channel_mic_1_mbit_s_co_loc_fra',
    'gui_channel_mic_3_mbit_s_a',
    'gui_channel_mic_3_mbit_s_b',
    'gui_channel_mic_3_mbit_s_c',
    'gui_channel_mic_3_mbit_s_co_loc_fra',
    'gui_channel_mic_3_mbit_s_others',
    'gui_channel_mic_10_mbit_s_a',
    'gui_channel_mic_10_mbit_s_b',
    'gui_channel_mic_10_mbit_s_c',
    'gui_channel_mic_10_mbit_s_co_loc_fra',
    'gui_channel_mic_40_mbit_s_a',
    'gui_channel_mic_40_mbit_s_co_loc_fra',
    'gui_channel_w_o_mic_5_mbit_s_a',
    'gui_channel_w_o_mic_5_mbit_s_b',
    'gui_channel_w_o_mic_5_mbit_s_c',
    'gui_channel_w_o_mic_10_mbit_s_a',
    'gui_channel_w_o_mic_40_mbit_s_a',
    'gui_channel_w_o_mic_3_mbit_s_others'
]

categories_MIC_7_Mbps = [
    'mic_7_mbit_s_a',
    'mic_7_mbit_s_b',
    'mic_7_mbit_s_c',
    'mic_7_mbit_s_r_on_request'
]

categories_MIC_7_Mbps_Co_Lo = [
    'mic_7_mbit_s_co_location_fra'
]

categories_iAccess = [
    'mic_14_mbit_s_i_access',
    'mic_7_mbit_s_i_access',
]

categories_MIC_80_Mbps_Co_Lo = [
    'mic_80_mbit_s_co_location_fra'
]

categories_MIC_80_Mbps = [
    'mic_80_mbit_s_co_location_fra',
    'mic_80_mbit_s_a',
    'mic_80_mbit_s_b',
    'mic_80_mbit_s_c',
    'mic_80_mbit_s_other_locations'
]

categories_MIC_14_Mbps = [
    'mic_14_mbit_s_a',
    'mic_14_mbit_s_b',
    'mic_14_mbit_s_c'
]

categories_MIC_14_Mbps_Co_Lo = [
    'mic_14_mbit_s_co_location_fra'
]

categories_MIC_260_Mbps_Co_Lo = [
    'mic_260_mbit_s_co_location_fra'
]

categories_MIC_260_Mbps = [
    'mic_260_mbit_s_a'
]

categories_MIC_760_Mbps = [
    'mic_760_mbit_s_a'
]

categories_MIC_760_Mbps_Co_Lo = [
    'mic_760_mbit_s_co_location_fra'
]

categories_gui_oi = [
    'gui_via_internet'
]

# Assign categories
def assign_category(x):
    if x in categories_10G_MD:
        return '10G MD'
    elif x in categories_10G_OE:
        return '10G OE'
    elif x in categories_session:
        return 'Session'
    elif x in categories_ETI_HF_Session:
        return 'ETI HF Session'
    elif x in categories_MIC_80Mbps:
        return 'MIC 80Mbps'
    elif x in categories_MIC_80_Mbps_Co_Lo:
        return 'MIC 80Mbps Co-Lo'
    elif x in categories_GUI_Channel:
        return 'GUI Channel'
    elif x in categories_gui_oi:
        return 'GUI OI'
    elif x in categories_MIC_7_Mbps:
        return 'MIC 7Mbps'
    elif x in categories_MIC_7_Mbps_Co_Lo:
        return 'MIC 7Mbps Co-Lo'
    elif x in categories_iAccess:
        return 'iAccess'
    elif x in categories_MIC_14_Mbps_Co_Lo:
        return 'MIC 14Mbps Co-Lo'
    elif x in categories_MIC_14_Mbps:
        return 'MIC 14Mbps'
    elif x in categories_MIC_260_Mbps_Co_Lo:
        return 'MIC 260Mbps Co-Lo'
    elif x in categories_MIC_260_Mbps:
        return 'MIC 260Mbps'
    elif x in categories_MIC_760_Mbps_Co_Lo:
        return 'MIC 760Mbps Co-Lo'
    elif x in categories_MIC_760_Mbps:
        return 'MIC 760Mbps'
    else:
        return ''

# Assign category groups
def assign_category_group(category):
    if category in ['MIC 14Mbps', 'MIC 14Mbps Co-Lo']:
        return 'MIC 14Mbps Group'
    elif category in ['MIC 260Mbps', 'MIC 260Mbps Co-Lo']:
        return 'MIC 260Mbps Group'
    elif category in ['MIC 760Mbps', 'MIC 760Mbps Co-Lo']:
        return 'MIC 760Mbps Group'
    elif category in ['MIC 7Mbps', 'MIC 7Mbps Co-Lo']:
        return 'MIC 7Mbps Group'
    elif category in ['MIC 80Mbps', 'MIC 80Mbps Co-Lo']:
        return 'MIC 80Mbps Group'
    elif category in ['10G MD', '10G OE']:
        return '10G Group'
    elif category in ['GUI Channel', 'GUI OI']:
        return 'GUI Group'
    elif category in ['iAccess']:
        return 'iAccess Group'
    elif category in ['Session']:
        return 'Session'
    elif category in ['ETI HF Session']:
        return 'ETI HF Session'
    else:
        return ''

TENANT_ID = automationassets.get_automation_variable("TENANT_ID")
CLIENT_ID = automationassets.get_automation_variable("CLIENT_ID")
CERT_NAME = automationassets.get_automation_variable("CERT_NAME") or "SharePointCert"
CERT_PASSWORD = None  # If the certificate is protected by a password
SHAREPOINT_SITE_URL = automationassets.get_automation_variable("SHAREPOINT_SITE_URL")
INPUT_LIBRARY = automationassets.get_automation_variable("INPUT_LIBRARY_PT2")
OUTPUT_LIBRARY = automationassets.get_automation_variable("OUTPUT_LIBRARY_PT2")

def _sharepoint_resource_base(site_url: str) -> str:
    """
    Given 'https://contoso.sharepoint.com/sites/SPSandBox' -> 'https://contoso.sharepoint.com'
    """
    from urllib.parse import urlparse
    u = urlparse(site_url)
    return f"{u.scheme}://{u.netloc}"

def load_certificate_from_assets(cert_name: str) -> tuple:
    pfx_bytes = automationassets.get_automation_certificate(cert_name)
    private_key, cert, _ = pkcs12.load_key_and_certificates(pfx_bytes, None)
    private_key_pem = private_key.private_bytes(
        encoding=Encoding.PEM, format=PrivateFormat.PKCS8, encryption_algorithm=NoEncryption()
    ).decode('utf-8')
    thumbprint = cert.fingerprint(hashes.SHA1()).hex().upper()
    return private_key_pem, thumbprint

def get_sharepoint_access_token() -> str:
    private_key_pem, thumbprint = load_certificate_from_assets(CERT_NAME)
    sp_base = _sharepoint_resource_base(SHAREPOINT_SITE_URL)
    scopes = [f"{sp_base}/.default"]
    app = ConfidentialClientApplication(
        CLIENT_ID, authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential={"private_key": private_key_pem, "thumbprint": thumbprint},
    )
    token_result = app.acquire_token_for_client(scopes=scopes)
    return token_result.get("access_token")

def _ctx_with_token(access_token: str) -> ClientContext:
    ctx = ClientContext(SHAREPOINT_SITE_URL).with_access_token(lambda: _SimpleToken(access_token))
    ctx._auth_context._token_expires = datetime.now(timezone.utc) + timedelta(minutes=55)
    try:
        ctx._auth_context._clock = lambda: datetime.now(timezone.utc)
    except Exception:
        pass
    return ctx

def delete_existing_files_in_output():
    access_token = get_sharepoint_access_token()
    ctx = _ctx_with_token(access_token)
    folder = ctx.web.get_folder_by_server_relative_url(OUTPUT_LIBRARY)
    files = folder.files
    ctx.load(files)
    ctx.execute_query()
    for file in files:
        file_ref = ctx.web.get_file_by_server_relative_url(f"{OUTPUT_LIBRARY}/{file.properties['Name']}")
        file_ref.delete_object()
        ctx.execute_query()
        print(f"🗑️ Deleted old file: {file.properties['Name']}")

def download_files_from_sharepoint() -> list:
    access_token = get_sharepoint_access_token()
    ctx = _ctx_with_token(access_token)
    folder = ctx.web.get_folder_by_server_relative_url(INPUT_LIBRARY)
    files = folder.files
    ctx.load(files)
    ctx.execute_query()
    file_streams = []
    for file in files:
        name = file.properties["Name"]
        if name.endswith(".xlsx"):
            download = file.open_binary_stream()
            ctx.execute_query()
            file_streams.append((name, io.BytesIO(download.value)))
    return file_streams

def upload_to_sharepoint(file_name: str, content: io.BytesIO):
    access_token = get_sharepoint_access_token()
    ctx = _ctx_with_token(access_token)
    target_folder = ctx.web.get_folder_by_server_relative_url(OUTPUT_LIBRARY)
    target_folder.upload_file(file_name, content.getvalue())
    ctx.execute_query()
    print(f"✅ Uploaded file: {file_name}")

def extract_date_from_filename(filename: str) -> str:
    # Extract date from filename formatted as "Report_MM.YYYY.xlsx"
    parts = filename.split('_')
    if len(parts) > 1:
        date_str = parts[1].replace('.xlsx', '')
        try:
            date = pd.to_datetime(date_str, format='%m.%Y')
            return date.strftime('%m.%Y')
        except ValueError:
            return "Unknown"
    return "Unknown"

def main():
    summary_df = pd.DataFrame(columns=['Price List', 'Count', 'Category', 'Date'])
    delete_existing_files_in_output()
    input_files = download_files_from_sharepoint()
    for filename, file_stream in input_files:
        date = extract_date_from_filename(filename)
        df = pd.read_excel(file_stream, engine='openpyxl')
        sums = df.iloc[:, 1:].sum()
        temp_df = pd.DataFrame({
            'Price List': sums.index,
            'Count': sums.values,
            'Date': date
        })
        temp_df['Category'] = temp_df['Price List'].apply(assign_category)
        summary_df = pd.concat([summary_df, temp_df], ignore_index=True)
    summary_df = summary_df[summary_df['Category'] != '']
    category_summary = summary_df.groupby(['Category', 'Date'], as_index=False)['Count'].sum()
    category_summary.rename(columns={'Count': 'SUB-Category Count'}, inplace=True)
    category_summary['Category Group'] = category_summary['Category'].apply(assign_category_group)
    output_stream = io.BytesIO()
    category_summary.to_excel(output_stream, index=False)
    output_stream.seek(0)
    timestamp = datetime.now().strftime('%d-%m-%Y_%H-%M-%S')
    output_file = f'category_summary_{timestamp}.xlsx'
    upload_to_sharepoint(output_file, output_stream)

if __name__ == "__main__":
    main()