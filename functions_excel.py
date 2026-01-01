
#####################################################################
def create_count_tables_no_index(df, var_list):
    """
    Creates a dictionary of tables where:
    - Index = The category values of the variable
    - Column = 'Contagem'
    """
    tables = {}
    
    valid_vars = df.columns.intersection(var_list)
    
    for col in valid_vars:
        count_df = df[col].value_counts().to_frame(name='Contagem')
        count_df.index.name = col
        tables[col] = count_df

    sorted_dict = {name: tables[name] for name in var_list if name in tables}
        
    return sorted_dict
#####################################################################


######################################################################3

def create_descriptive_stats_tables(df, var_list):
    """
    Creates a dictionary of descriptive statistics tables for quantitative variables.
    Each table contains:
    - Count
    - Mean
    - Std
    - Min
    - 25%
    - 50%
    - 75%
    - Max
    """
    tables = {}
    
    valid_vars = df.columns.intersection(var_list)
    
    for col in valid_vars:
        desc_df = df[col].describe().to_frame(name='Estatísticas Descritivas')
        tables[col] = desc_df

    sorted_dict = {name: tables[name] for name in var_list if name in tables}
        
    return sorted_dict


#########################################################################


####################################################################

def add_percentages(tables_dict):
    """
    Adds 'Porcentagem' and 'Porcentagem_Acumulada' columns to each table.
    No rounding - full precision.
    """
    for title, df in tables_dict.items():
        if "Contagem" not in df.columns:
            continue
            
        total = df["Contagem"].sum()
        
        # Porcentagem (% of total) 
        df["Porcentagem"] = df["Contagem"] / total
        
        # Porcentagem acumulada 
        df["Porcentagem_Acumulada"] = df["Porcentagem"].cumsum()
    
    return tables_dict

#####################################################################



#####################################################################################

import os
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


def write_tables_to_excel_grid_abort_if_table_exists(
    tables_dict,
    filename="tables.xlsx",
    sheet_name="Tabelas",
    tables_per_row=4,
    start_row=1,
    start_col=1,
    col_gap=2,
    row_gap=3,
):
    """
    Writes tables in a grid: 4 side-by-side, then goes to the next row (below the lowest table).
    ABORTS (prints message and returns) if:
      - sheet already exists, OR
      - any table name to be created already exists in the workbook (or collides after sanitizing)

    Table names must be unique in the workbook, and ws.add_table() checks that. [web:403][web:353]
    """

    # --- load / create workbook ---
    if os.path.exists(filename):
        wb = load_workbook(filename)

        # Abort if sheet exists (no changes)
        if sheet_name in wb.sheetnames:
            print(f"Sheet '{sheet_name}' already exists in '{filename}'. Aborting (no changes made).")
            return
        ws = wb.create_sheet(sheet_name)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name

    # --- helpers ---
    def sanitize_table_name(name: str) -> str:
        safe = "".join(ch if ch.isalnum() or ch == "_" else "_" for ch in str(name))
        safe = safe[:31]
        if not safe or safe[0].isdigit():
            safe = f"Tbl_{safe}"
        return safe

    # Pre-flight: abort if any table name already exists OR duplicates within this run
    planned = []
    seen = set()
    for table_name in tables_dict.keys():
        safe = sanitize_table_name(table_name)

        # collision inside the dict after sanitizing
        if safe in seen:
            print(f"Aborting: two different keys sanitize to the same table name '{safe}'.")
            return
        seen.add(safe)

        # already exists in workbook (defined names / other tables) -> ws.add_table would raise ValueError [web:353]
        if wb._duplicate_name(safe):
            print(f"Aborting: table name '{safe}' already exists in '{filename}'.")
            return

        planned.append((table_name, safe))

    # --- layout state ---
    row_offset = start_row
    col_offset = start_col
    tables_in_row = 0
    max_row_end = row_offset  # lowest row reached in the current grid row

    created = 0

    # --- write tables ---
    for (orig_name, safe_table_name) in planned:
        df = tables_dict[orig_name]
        df_display = df.reset_index()
        cols = list(df_display.columns)
        nrows = len(df_display)
        ncols = len(cols)

        if nrows == 0:
            continue

        # move to next grid row after N tables
        if tables_in_row >= tables_per_row:
            row_offset = max_row_end + row_gap
            col_offset = start_col
            tables_in_row = 0
            max_row_end = row_offset

        # headers
        header_row = row_offset
        for j, col_name in enumerate(cols, start=col_offset):
            ws.cell(row=header_row, column=j, value=str(col_name))

        # data
        data_start_row = header_row + 1
        for r, row in enumerate(df_display.itertuples(index=False), start=data_start_row):
            for c, value in enumerate(row, start=col_offset):
                ws.cell(row=r, column=c, value=value)

        data_end_row = data_start_row + nrows - 1
        max_row_end = max(max_row_end, data_end_row)

        # create table
        start_cell = f"{get_column_letter(col_offset)}{header_row}"
        end_cell = f"{get_column_letter(col_offset + ncols - 1)}{data_end_row}"
        table_range = f"{start_cell}:{end_cell}"

        tab = Table(displayName=safe_table_name, ref=table_range)

        style = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        tab.tableStyleInfo = style

        ws.add_table(tab)

        # advance
        col_offset += ncols + col_gap
        tables_in_row += 1
        created += 1

    wb.save(filename)
    print(f"Saved: {filename} / Sheet: {sheet_name}")
    print(f"Created {created} tables.")

#####################################################################


#####################################################################

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


def rebuild_tables_index(
    filename: str,
    sheet_name: str = "Tables_Index",
    index_table_name: str = "Tables_Index",
):
    
    wb = load_workbook(filename)

    # If the table name already exists anywhere, do nothing (table names are workbook-unique). [web:31]
    for ws in wb.worksheets:
        if index_table_name in ws.tables:
            print(f"Table '{index_table_name}' already exists (found on sheet '{ws.title}'). Nothing done.")
            return False

    # Get/create destination sheet
    ws_index = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    # Delete all tables in destination sheet. 
    for tname in list(ws_index.tables.keys()):
        del ws_index.tables[tname]  

    # Collect all tables in workbook (after deletion)
    rows = []
    for ws in wb.worksheets:
        for tbl in ws.tables.values():  # iterate tables in a worksheet 
            rows.append((ws.title, tbl.name, tbl.ref))

    # Clear existing cells on destination sheet
    if ws_index.max_row:
        ws_index.delete_rows(1, ws_index.max_row)

    # Write header + data (headers must be strings). 
    headers = ["sheet", "table_name", "ref"]
    ws_index.append(headers)
    for r in rows:
        ws_index.append(list(r))

    # Create the Excel table (only if there is at least 1 data row)
    if rows:
        nrows = len(rows) + 1
        ncols = len(headers)
        ref = f"A1:{get_column_letter(ncols)}{nrows}"

        tab = Table(displayName=index_table_name, ref=ref)
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws_index.add_table(tab)  # recommended to avoid duplicate names [web:31]
    else:
        print("No tables found in workbook; wrote only headers, no Excel Table object created.")

    wb.save(filename)
    return True

#####################################################################################



################################################################################

from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
import pandas as pd

def build_tables_in_sheet_from_df(
    filename: str,
    sheet_name: str,
    table_name: str, 
    df: pd.DataFrame,     
):
    wb = load_workbook(filename)

    # check if dataframe is empty
    if df.empty:
        print("DataFrame is empty. No table created.")
        return False

    # check if table exists. If so, abort
    for ws in wb.worksheets:
        if table_name in ws.tables:
            print(f"Table '{table_name}' already exists in sheet '{ws.title}'. Aborting.")
            return False

    #get or create the worksheet
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    # delete all existing content in the sheet (tables and data)
    for tname in list(ws.tables.keys()):
        del ws.tables[tname]  
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)

    # write df data to sheet
    start_row, start_col = 2, 2
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start_row):
        for c_idx, value in enumerate(row, start_col):
            ws.cell(row=r_idx, column=c_idx, value=value)

    # create table
    nrows, ncols = df.shape
    last_row = start_row + nrows
    last_col = start_col + ncols - 1
    ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(last_col)}{last_row}"

    # create and style table
    tab = Table(displayName=table_name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showRowStripes=True,
    )

    ws.add_table(tab)

    wb.save(filename)
    return True

#####################################################################


############### GET ALL INFO ON TABLES IN WORKBOOK AS A DF ############################

import pandas as pd
import openpyxl

def get_tables_info_as_df(filename: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(filename)
    rows = []
    for ws in wb.worksheets:
        for tbl in ws.tables.values():  # iterate tables in a worksheet 
            rows.append((ws.title, tbl.name, tbl.ref))
    df_tables = pd.DataFrame(rows, columns=['sheet', 'table_name', 'ref'])
    return df_tables


################################################################################



############DELETE SHEETS AND TABLES IN CORRESPONDING SHEETS ###############################

import openpyxl

def delete_tables_and_sheets(filename: str, sheets_to_delete: list):
    wb = openpyxl.load_workbook(filename)

    for sheet_name in sheets_to_delete:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            # Delete all tables in the sheet
            for tname in list(ws.tables.keys()):
                del ws.tables[tname]
            # Delete the sheet itself
            wb.remove(ws)
            print(f"Deleted sheet '{sheet_name}' and its tables.")
        else:
            print(f"Sheet '{sheet_name}' does not exist. Skipping.")

    wb.save(filename)
    print(f"Saved changes to '{filename}'.")

##################################################################




#######################################################################################

import xlwings as xw
import pandas as pd
import os

def write_table_grid_xlwings(
        tables_dict,
        sheet_name,
        suffix="",
        tables_per_row = 4,
        start_row = 1,
        start_col = 1,
        col_gap = 2,
        row_gap = 3,
):
    row_offset = start_row
    col_offset = start_col
    tables_in_row = 0
    max_row_end = row_offset  

    wb = xw.books.active
    if sheet_name in [s.name for s in wb.sheets]:
        sheet_grid = wb.sheets[sheet_name]
    else:
        sheet_grid = wb.sheets.add(sheet_name, after=wb.sheets[-1])
    for name, df in tables_dict.items():
        if df.empty:
            continue
        safe_name = "".join(ch if ch.isalnum() or ch == "_" else "_" for ch in str(name))
        final_table_name = f"{safe_name}{suffix}"

        if tables_in_row >= tables_per_row:
            row_offset = max_row_end + row_gap
            col_offset = start_col
            tables_in_row = 0
            
        df.index.name = name

        target_range = sheet_grid.range((row_offset, col_offset))
        target_range.options(pd.DataFrame, index=True).value = df

        tbl_range = target_range.expand()
        sheet_grid.tables.add(tbl_range, final_table_name)

        max_row_end = max(max_row_end, row_offset + len(df))
        col_offset += df.shape[1] + col_gap
        tables_in_row += 1
    wb.save()

#######################################################################################

###########create frequency distribution tables for quanti variables#######################

import pandas as pd
import numpy as np

def create_frequency_distribution_tables(df, quanti_vars, bins="auto"):
    tables = {} 
    valid_vars = df.columns.intersection(quanti_vars)
    
    for col in valid_vars:
        data = df[col].dropna()
        if data.empty:
            continue
            
        # 1. Get the bin edges (keep them as floats for accuracy)
        bin_edges = np.histogram_bin_edges(data, bins=bins)
        
        # 2. Use the original edges to calculate counts
        counts, actual_edges = np.histogram(data, bins=bin_edges)
        
        # 3. Create labels using the actual edges used
        bin_labels = [f"[{actual_edges[i]:.2f}, {actual_edges[i+1]:.2f})" for i in range(len(actual_edges)-1)]
        
        # 4. Build DataFrame
        freq_df = pd.DataFrame({'Contagem': counts}, index=bin_labels)
        freq_df.index.name = 'Intervalo'
        
        tables[col] = freq_df
        
    # Reorder dictionary to match the input list 'quanti_vars'
    sorted_dict = {name: tables[name] for name in quanti_vars if name in tables}
    return sorted_dict

#######################################################################################


#################################################################


def create_frequency_distribution_tables_discrete(df, quanti_vars):
    tables = {}
    valid_vars = df.columns.intersection(quanti_vars)
    for col in valid_vars:
        data = df[col].dropna() # Remove NaNs once for consistency
        counts = data.value_counts().sort_index()
        freq_df = pd.DataFrame({'Contagem': counts})
        freq_df.index.name = col
        tables[col] = freq_df
    sorted_dict = {name: tables[name] for name in quanti_vars if name in tables}
    return sorted_dict
#######################################################################################