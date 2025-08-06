import os
import re
import pandas as pd
from datetime import datetime

# --- Ask user if using multiple app IDs ---
multiple_ids = input("Do you have a file with multiple application IDs? (y/n): ").strip().lower() == 'y'

# --- Parse IDs and Names ---
app_id_name_map = []

if multiple_ids:
    id_file = input("Enter path to the file containing application IDs and names (with headers 'app_id,app_name'): ").strip()
    try:
        df_ids = pd.read_csv(id_file)
        if 'app_id' not in df_ids.columns or 'app_name' not in df_ids.columns:
            print("❌ Input file must contain 'app_id' and 'app_name' headers.")
            exit(1)
        app_id_name_map = list(df_ids[['app_id', 'app_name']].itertuples(index=False, name=None))
    except Exception as e:
        print(f"❌ Failed to read ID file: {e}")
        exit(1)
else:
    try:
        app_id = int(input("Enter the Application ID to search for: ").strip())
        app_name = input("Enter the Application Name: ").strip()
        app_id_name_map = [(app_id, app_name)]
    except ValueError:
        print("❌ Invalid input. Please enter a numeric Application ID.")
        exit(1)

# --- Output folders ---
timestamp = datetime.now().strftime('%Y-%m-%d_%H%M')
output_base_folder = os.path.join('output', timestamp)
app_summary_folder = os.path.join(output_base_folder, 'app_summary')
os.makedirs(output_base_folder, exist_ok=True)
os.makedirs(app_summary_folder, exist_ok=True)

# --- Input file setup ---
source_folder = 'input_workbooks'
main_file = 'main.xlsx'
custom_main_tab_name = 'Workstream #2b Applications'

# File ordering: main.xlsx first
all_files = [f for f in os.listdir(source_folder) if f.endswith('.xlsx') and not f.startswith('~$')]
ordered_files = [main_file] + [f for f in all_files if f.lower() != main_file.lower()]

# ENVIRONMENT values to split on
env_values = [
    'Production', 'Development', 'Test', 'Surplus',
    'Disaster_Recovery', 'Pre-Production'
]

# Consolidated data containers
consolidated_outputs = {}
main_matches = []

# --- Preload main.xlsx for consolidated processing ---
main_filepath = os.path.join(source_folder, main_file)
try:
    main_sheets = pd.read_excel(main_filepath, sheet_name=None, header=0)
    for sheet_name, df in main_sheets.items():
        for app_id, _ in app_id_name_map:
            matches = df[df.apply(lambda row: app_id in row.values, axis=1)]
            if not matches.empty:
                main_matches.append(matches)
except Exception as e:
    print(f"❌ Could not load main.xlsx for consolidated processing: {e}")

# --- Per-app output generation ---
for app_id, app_name in app_id_name_map:
    safe_app_name = re.sub(r'[\\/*?:"<>|]', "_", str(app_name))
    output_file = os.path.join(app_summary_folder, f'app_summary_{safe_app_name}_{app_id}.xlsx')

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for filename in ordered_files:
            filepath = os.path.join(source_folder, filename)

            try:
                sheets = pd.read_excel(filepath, sheet_name=None, header=0)
            except Exception as e:
                print(f"❌ Could not read {filename}: {e}")
                continue

            for sheet_name, df in sheets.items():
                try:
                    matches = df[df.apply(lambda row: app_id in row.values, axis=1)]

                    if not matches.empty:
                        output_sheet = custom_main_tab_name if filename.lower() == main_file.lower() else os.path.splitext(filename)[0][:31]
                        matches.to_excel(writer, sheet_name=output_sheet, index=False)
                        print(f"✅ App {app_id} ({app_name}) found in {filename} → {sheet_name}")

                        if filename.lower() != main_file.lower():
                            consolidated_outputs.setdefault(filename, []).append(matches)

                except Exception as e:
                    print(f"⚠️ Error processing sheet '{sheet_name}' in {filename}: {e}")

    print(f"📄 Finished: app_summary_{safe_app_name}_{app_id}.xlsx")

# --- Write consolidated source_summary files (with ENVIRONMENT split) ---
for filename, df_list in consolidated_outputs.items():
    all_matches = pd.concat(df_list, ignore_index=True)
    summary_file = os.path.join(output_base_folder, f'source_summary_{os.path.splitext(filename)[0]}.xlsx')

    with pd.ExcelWriter(summary_file, engine='openpyxl') as writer:
        # Always write "All" tab first
        all_matches.to_excel(writer, sheet_name='All', index=False)

        # If ENVIRONMENT column exists, split it
        if 'ENVIRONMENT' in all_matches.columns:
            for env in env_values:
                env_df = all_matches[all_matches['ENVIRONMENT'] == env]
                if not env_df.empty:
                    env_sheet = env[:31]  # Excel sheet name limit
                    env_df.to_excel(writer, sheet_name=env_sheet, index=False)

    print(f"📄 Finished: {os.path.basename(summary_file)}")

# --- Write consolidated Workstream #2b Applications file ---
if main_matches:
    all_main = pd.concat(main_matches, ignore_index=True)
    main_output_file = os.path.join(output_base_folder, f'{custom_main_tab_name}.xlsx')

    with pd.ExcelWriter(main_output_file, engine='openpyxl') as writer:
        all_main.to_excel(writer, sheet_name=custom_main_tab_name, index=False)

    print(f"📄 Finished: {os.path.basename(main_output_file)}")

print(f"\n📁 All output saved in: {output_base_folder}")
