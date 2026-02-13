from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import pandas as pd
from datetime import datetime

import tkinter as tk
from tkinter import messagebox,filedialog


def table(ws):
    data_dict = {}

    # Create header
    for col in range(4, 17):
        if ws[f"{get_column_letter(col)}2"].value is None:
            data_dict['time'] = []

        elif ws[f"{get_column_letter(col)}2"].value == 'measurement_date ("DD/MM/AA HH:MM")':
            data_dict['measurement_date'] = []

        else:
            data_dict[ws[f"{get_column_letter(col)}2"].value] = []
    # Adding info into the data_dict dictionary
    for row in ws.iter_rows(min_row=5, max_row=25, min_col=4, max_col=16, values_only=True):
        for i, value in enumerate(row):
            key = list(data_dict.keys())[i]
            if i == 1:
                time = row[i+1]
                dt = datetime.combine(value, time)
                data_dict[key].append(dt)
            else:
                data_dict[key].append(value)

    return data_dict

def new_table(table):
    data_dict = table
    df = pd.DataFrame(data_dict)
    df_unpivoted = pd.melt(
        df,
        id_vars=['#sys_loc_code', 'measurement_method', 'measurement_date', 'remark'],
        value_vars=['Resp coleta (-)', 'Cond clim (-)', 'Temp C', 'Cond elet (uS/cm)', 'OD (mg/l)'],
        var_name='param_code',
        value_name='param_value'
    )

    pd.set_option('display.max_rows', None)
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', None)
    pd.set_option('display.max_colwidth', None)

    order = ['#sys_loc_code', 'param_code', 'param_value', 'measurement_method', 'measurement_date', 'remark']
    df1 = df_unpivoted[order]
    df1['measurement_date_only'] = df1['measurement_date'].dt.date
    df1 = df1.sort_values(
        by=['measurement_date_only', '#sys_loc_code']
    ).drop(columns='measurement_date_only').reset_index(drop=True)

    return df1

def create_xslx_table(table, path):
    sheet = table
    file_name = 'teste.xlsx'
    sheet.to_excel("teste.xlsx", index=False)

    wb = load_workbook(file_name)
    ws = wb.active

    root_wb = load_workbook(path)
    root_ws = root_wb['Cadastro']

    ws.insert_cols(3)
    ws['C1'] = "param_unit"

    for i in range(2, len(sheet['#sys_loc_code'])+2):
        if ws[f'B{i}'].value == 'Resp coleta (-)':
            ws[f'C{i}'] = "-"
        elif ws[f'B{i}'].value == 'Cond clim (-)':
            ws[f'C{i}'] = "-"
        elif ws[f'B{i}'].value == 'Temp C':
            ws[f'C{i}'] = "C"
        elif ws[f'B{i}'].value == 'Cond elet (uS/cm)':
            ws[f'C{i}'] = "uS/cm"
        elif ws[f'B{i}'].value == 'OD (mg/l)':
            ws[f'C{i}'] = "OD (mg/l)"

    ws['H1'] = "task_code"
    for i in range(2, len(sheet['#sys_loc_code']) + 2):
        ws[f'H{i}'] = root_ws['C4'].value

    wb.save(file_name)

    return wb, ws, file_name

def formating_table(tuple):
    wb = tuple[0]
    ws = tuple[1]
    file_name = tuple[2]

    # Adjusting the width of the columns
    dims = {}
    for row in ws.rows:
        for cell in row:
            if cell.value:
                dims[cell.column] = max((dims.get(cell.column, 0), len(str(cell.value))))
    for col, value in dims.items():
        if col == 5:
            ws.column_dimensions[get_column_letter(col)].width = value + 3

        else:
            ws.column_dimensions[get_column_letter(col)].width = value

    wb.save(file_name)

def select_excel_file():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="Select your Excel file",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )

    if file_path:
        return file_path
    else:
        print("No file selected.")
        return None

if __name__ == '__main__':
    path = select_excel_file()
    # path = r'C:\Users\gusta\Downloads\Case_VG5107\Material_Case_Ex3.xlsx'
    wb = load_workbook(path)
    ws = wb['EZMtp']

    tabela = new_table(table(ws))
    create_xslx_table(tabela, path)
    formating_table(create_xslx_table(tabela, path))