import openpyxl
from openpyxl.utils import column_index_from_string
import os

def copy_multiple_columns(source_path, target_path, mappings, source_sheet_name=None, target_sheet_name=None, default_start_row=2):
    """
    Copies specified columns from source Excel file to target Excel file,
    supporting different sheets, columns, and starting rows.
    
    :param source_path: Path to the source Excel file.
    :param target_path: Path to the target Excel file.
    :param mappings: List of tuples representing column and row mappings.
                     Can be 2-element: ("SourceCol", "TargetCol")
                     Can be 4-element: ("SourceCol", SourceStartRow, "TargetCol", TargetStartRow)
    :param source_sheet_name: Name of the sheet in source workbook. If None, uses the active sheet.
    :param target_sheet_name: Name of the sheet in target workbook. If None, uses the active sheet.
    :param default_start_row: The default starting row if not specified in mapping.
    """
    print(f"Loading source file: {source_path}")
    if not os.path.exists(source_path):
        print(f"Error: {source_path} does not exist.")
        return
    
    # Load source workbook and sheet
    wb_source = openpyxl.load_workbook(source_path, data_only=True)
    if source_sheet_name:
        if source_sheet_name in wb_source.sheetnames:
            sheet_source = wb_source[source_sheet_name]
        else:
            print(f"Error: Source sheet '{source_sheet_name}' not found. Available sheets: {wb_source.sheetnames}")
            return
    else:
        sheet_source = wb_source.active
        source_sheet_name = sheet_source.title
    
    print(f"Loading target file: {target_path}")
    if not os.path.exists(target_path):
        print(f"Target file {target_path} does not exist. Creating a new one.")
        wb_target = openpyxl.Workbook()
        sheet_target = wb_target.active
        if target_sheet_name:
            sheet_target.title = target_sheet_name
        else:
            target_sheet_name = sheet_target.title
    else:
        wb_target = openpyxl.load_workbook(target_path)
        if target_sheet_name:
            if target_sheet_name in wb_target.sheetnames:
                sheet_target = wb_target[target_sheet_name]
            else:
                print(f"Target sheet '{target_sheet_name}' not found. Creating it.")
                sheet_target = wb_target.create_sheet(title=target_sheet_name)
        else:
            sheet_target = wb_target.active
            target_sheet_name = sheet_target.title
            
    print(f"Copying from source sheet '{source_sheet_name}' to target sheet '{target_sheet_name}'...")
    
    # Find the maximum row in the source sheet
    max_row = sheet_source.max_row
    
    # Iterate through all column mappings
    for mapping in mappings:
        # Parse mapping arguments based on tuple length
        if len(mapping) == 2:
            src_col, tgt_col = mapping
            src_start = default_start_row
            tgt_start = default_start_row
        elif len(mapping) == 4:
            src_col, src_start, tgt_col, tgt_start = mapping
        else:
            print(f"Skipping invalid mapping: {mapping}. Must be 2 or 4 elements.")
            continue
            
        # Convert letters like 'B', 'C' to numerical indices (B=2, C=3)
        src_col_idx = column_index_from_string(src_col)
        tgt_col_idx = column_index_from_string(tgt_col)
        
        print(f"  - Column {src_col} (row {src_start}+) -> Column {tgt_col} (row {tgt_start}+)")
        
        # Loop through rows in source sheet from src_start to the end
        for r in range(src_start, max_row + 1):
            # Calculate corresponding target row index based on the offset
            target_row = tgt_start + (r - src_start)
            
            # Read value from source column
            val = sheet_source.cell(row=r, column=src_col_idx).value
            # Write value to target column
            sheet_target.cell(row=target_row, column=tgt_col_idx).value = val
            
    # Save the updated target file
    try:
        wb_target.save(target_path)
        print(f"Successfully saved to {target_path}!")
    except PermissionError:
        alternative_path = f"target_output_{target_sheet_name}.xlsx"
        print(f"Warning: Permission denied when saving to '{target_path}'. The file might be open in Excel.")
        print(f"Saving to '{alternative_path}' instead.")
        wb_target.save(alternative_path)
        print(f"Successfully saved to {alternative_path}!")

if __name__ == "__main__":
    # --- CONFIGURATION SECTION ---
    SOURCE_FILE = "source.xlsx"
    TARGET_FILE = "target.xlsx"
    
    # SHEET NAMES CONFIGURATION
    # Set to specific sheet names, or set to None to use the active (default) sheets
    SOURCE_SHEET = "Sheet1"  # e.g., "Sheet1" or None
    TARGET_SHEET = "Sheet1"  # e.g., "Sheet1" or None
    
    # Global default starting row (used when 2-element tuples are specified below)
    DEFAULT_STARTING_ROW = 2
    
    # COLUMN MAPPINGS CONFIGURATION
    # Syntax A (Simple): ("SourceCol", "TargetCol")
    # Syntax B (Custom start rows): ("SourceCol", SourceStartRow, "TargetCol", TargetStartRow)
    COLUMN_MAPPINGS = [
        ("B", 2, "C", 5),
        ("D", 8, "A", 1),
    ]
    # -----------------------------
    
    copy_multiple_columns(
        source_path=SOURCE_FILE,
        target_path=TARGET_FILE,
        mappings=COLUMN_MAPPINGS,
        source_sheet_name=SOURCE_SHEET,
        target_sheet_name=TARGET_SHEET,
        default_start_row=DEFAULT_STARTING_ROW
    )
