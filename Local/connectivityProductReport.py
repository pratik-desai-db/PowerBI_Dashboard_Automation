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

# === Merge with existing output file if it exists ===
if os.path.exists(output_file):
    existing_data = pd.read_excel(output_file)
    final_data = pd.concat([existing_data, new_data], ignore_index=True)
else:
    final_data = new_data


# === Save to output ===
os.makedirs(output_folder, exist_ok=True)
final_data.to_excel(output_file, index=False)

print(f"✅ All files processed and saved to {output_file}")