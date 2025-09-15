import pandas as pd
from datetime import datetime
import os

# Define your category lists here (same as in your original script)...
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

# Initialize an empty DataFrame
summary_df = pd.DataFrame(columns=['Price List', 'Count', 'Category', 'Date'])

# Folder containing input files
input_folder = os.path.join(os.getcwd(), 'input')

# Process each Excel file
for file in os.listdir(input_folder):
    if file.endswith('.xlsx'):
        file_path = os.path.join(input_folder, file)
        date_str = file.split('_')[1].replace('.xlsx', '')
        date = pd.to_datetime(date_str, format='%m.%Y').strftime('%m.%Y')

        df = pd.read_excel(file_path, engine='openpyxl')
        sums = df.iloc[:, 1:].sum()

        temp_df = pd.DataFrame({
            'Price List': sums.index,
            'Count': sums.values,
            'Date': date
        })

        temp_df['Category'] = temp_df['Price List'].apply(assign_category)
        summary_df = pd.concat([summary_df, temp_df], ignore_index=True)

# Filter out rows with empty categories
summary_df = summary_df[summary_df['Category'] != '']

# Group by Category and Date, then sum the Count
category_summary = summary_df.groupby(['Category', 'Date'], as_index=False)['Count'].sum()
category_summary.rename(columns={'Count': 'SUB-Category Count'}, inplace=True)

# Assign category groups
category_summary['Category Group'] = category_summary['Category'].apply(assign_category_group)

# Save to Excel
timestamp = datetime.now().strftime('%d-%m-%Y_%H-%M-%S')
output_file = f'category_summary_{timestamp}.xlsx'
category_summary.to_excel(output_file, index=False)

print(f"✅ Summary saved to: {output_file}")

