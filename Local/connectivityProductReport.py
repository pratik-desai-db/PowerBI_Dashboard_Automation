import pandas as pd
import os
import re

# === Setup paths ===
input_folder = 'input'
output_folder = 'output'
output_file = os.path.join(output_folder, 'Final_processed_data_all_months.xlsx')

# === Conversion function ===
def convert_bandwidth(bandwidth):
    if isinstance(bandwidth, str):
        bandwidth = bandwidth.replace(',', '.')
        if 'Mbit/s' in bandwidth:
            return float(bandwidth.replace(' Mbit/s', '')) * 1024
        elif 'Gbit/s' in bandwidth:
            return float(bandwidth.replace(' Gbit/s', '')) * 1048576
        elif 'Kbit/s' in bandwidth:
            return float(bandwidth.replace(' Kbit/s', ''))
    return None

# === Delete old output file if it exists ===
os.makedirs(output_folder, exist_ok=True)
if os.path.exists(output_file):
    try:
        os.remove(output_file)
        print(f"🗑️ Deleted old output file: {output_file}")
    except Exception as ex:
        print(f"⚠️ Could not delete old output file: {ex}")

# === Collect data from all input files ===
all_data = []

input_files = [f for f in os.listdir(input_folder) if f.endswith('.csv') or f.endswith('.xlsx')]
if not input_files:
    raise FileNotFoundError("No input files found in the input folder.")

for input_file in input_files:
    input_path = os.path.join(input_folder, input_file)

    # Extract month from filename
    match = re.match(r'(\d{4}-\d{2})', input_file)
    month_str = match.group(1) if match else 'Unknown'

    # Read the file
    if input_file.endswith('.csv'):
        df = pd.read_csv(input_path)
    else:
        df = pd.read_excel(input_path, engine='openpyxl')

    # Ensure expected columns exist
    expected_cols = {"SCON: Service Name", "SCON: Bandwidth"}
    missing = expected_cols - set(df.columns)
    if missing:
        print(f"⚠️ Skipping {input_file}: missing columns {missing}")
        continue

    # Process file
    df['SCON: Bandwidth (Kbit/s)'] = df['SCON: Bandwidth'].apply(convert_bandwidth)
    df['SCON: Bandwidth (Mbit/s)'] = df['SCON: Bandwidth (Kbit/s)'] / 1024
    df['SCON: Service Name'] = df['SCON: Service Name'].apply(
        lambda x: x.split(' - ')[-1] if isinstance(x, str) else x
    )
    df['Month'] = month_str

    # Keep required columns
    df = df[['SCON: Service Name', 'SCON: Bandwidth (Mbit/s)', 'Month']]

    # Collect for final merge
    all_data.append(df)

# === Combine all new monthly data ===
new_data = pd.concat(all_data, ignore_index=True)

# === Save to output ===
new_data.to_excel(output_file, index=False)

print(f"✅ All files processed and saved to {output_file}")