import pandas as pd
import glob
import os
from tkinter import Tk
from tkinter.filedialog import askdirectory, asksaveasfilename

# Ask user to choose folder containing Excel files
root = Tk()
root.withdraw()

folder_path = askdirectory(title="Select folder containing Excel files")

if not folder_path:
    print("No folder selected. Exiting.")
    raise SystemExit

excel_files = [
    file for file in glob.glob(os.path.join(folder_path, "*.xlsx"))
    if not os.path.basename(file).lower().startswith("combined_output")
    and not os.path.basename(file).lower().startswith("combined_ouput")
    and not os.path.basename(file).startswith("~$")
]

if not excel_files:
    print("No Excel files found in selected folder. Exiting.")
    raise SystemExit

# Create empty list
all_data = []

# Read each file
for file in excel_files:
    print(f"Reading {file}")

    df = pd.read_excel(file)

    # Optional: add source filename column
    df["Source File"] = os.path.basename(file)

    all_data.append(df)

# Combine all dataframes
combined_df = pd.concat(all_data, ignore_index=True)

# Remove duplicate rows
columns_to_check = [col for col in combined_df.columns if col != "Source File"]
combined_df = combined_df.drop_duplicates(subset=columns_to_check)

# Ask user where to save the combined file
output_file = asksaveasfilename(
    title="Save combined Excel file as",
    initialdir=folder_path,
    initialfile="combined_output.xlsx",
    defaultextension=".xlsx",
    filetypes=[("Excel files", "*.xlsx")]
)

if not output_file:
    print("No output file selected. Exiting.")
    raise SystemExit

# Save combined file
combined_df.to_excel(output_file, index=False)

print(f"Done! Combined file created: {output_file}")
