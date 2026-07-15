import pandas as pd

# Input and output files
source_file = "source.xlsx"
target_file = "target.xlsx"

# Read source and target
try:
    source_df = pd.read_excel(source_file, header=None)
except FileNotFoundError:
    raise FileNotFoundError(f"{source_file} was not found. Place the source Excel file in the same folder as this script.")

try:
    target_df = pd.read_excel(target_file, header=None)
except FileNotFoundError:
    target_df = pd.DataFrame()

# Copy Column B (index 1) starting from B2
data = source_df.iloc[1:, 1].dropna().reset_index(drop=True)

# Ensure target has at least 3 columns
if target_df.shape[1] == 0:
    target_df = pd.DataFrame(columns=[0, 1, 2])
while target_df.shape[1] < 3:
    target_df[target_df.shape[1]] = None

# Ensure target has enough rows
required_rows = len(data) + 1  # C2 onwards
while len(target_df) < required_rows:
    target_df.loc[len(target_df)] = [None] * target_df.shape[1]

# Paste into Column C (index 2) starting from C2
target_df.iloc[1:1 + len(data), 2] = data.values

# Save back to the target workbook
try:
    target_df.to_excel(target_file, index=False, header=False)
    print(f"Data copied successfully to {target_file}.")
except PermissionError:
    output_file = "output.xlsx"
    target_df.to_excel(output_file, index=False, header=False)
    print(f"Could not overwrite {target_file} because it is open or locked. Saved to {output_file} instead.")
except OSError as e:
    output_file = "output.xlsx"
    target_df.to_excel(output_file, index=False, header=False)
    print(f"Could not write to {target_file}: {e}. Saved to output.xlsx instead.")