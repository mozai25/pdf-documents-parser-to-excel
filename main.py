### PDF to Excel
import pdfplumber
import zipfile
import os
from pathlib import Path
import tempfile
import sys
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from model.EarningsStatement import EarningsStatement, EarningsStatementParser

project_dir = Path(__file__).parent
pdf_folder = project_dir / "pdfs"
zip_folder = project_dir / "Zip.zip"

def extract_data_from_zip(zip_path):
    """"""


def process_pdfs_from_forder(pdf_folder: Path = pdf_folder):
    """"""
    if not pdf_folder.exists():
        print("PDF folder was not found!")

    pdf_files = []

    if pdf_folder.suffix.lower() == '.zip':
        with zipfile.ZipFile(pdf_folder, 'r') as zip_file:
            pdf_files_items = [f for f in zip_file.namelist() if f.lower().endswith('.pdf')]
            for pdf_name in pdf_files_items:
                with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp_file:
                    tmp_file.write(zip_file.read(pdf_name))
                    pdf_files.append(tmp_file.name)

    elif pdf_folder.is_dir():
        pdf_files = list(pdf_folder.glob("*.pdf"))

    if not pdf_files:
        print("no pdfs files")
        return []
    
    print(F"Found {len(pdf_files)} files")

    results = []
    for pdf_path in pdf_files:
        print(f"current file {pdf_path}")

        raw_data = extract_data_from_pdf(pdf_path=str(pdf_path))

        print(f'#######Extracted data#######')
        # print(raw_data)

        # 
        parser = EarningsStatementParser(raw_data)
        parsed_data = parser.parse()

        results.append(parsed_data)

    return results


def add_row_sheet_list(data_list, excel_path: str = "doc1.xlsx"):
    """"""
    try:
        wb = load_workbook(excel_path)
        ws = wb.active

        next_row = 3

        print(f"current doc - {ws.max_row} rows")
        print(f"next row - {next_row}")

        for data in data_list:
            print(f"data has values - {len(data)}")
            
            for idx, value in enumerate(data, 1):
                if idx <= ws.max_column:
                    ws.cell(row=next_row, column=idx, value=data[value])
                    print(f"Column {idx} - {value}")
                else:
                    print("wrong number of columns")

            wb.save(excel_path)
            print(f"new row added - {next_row}")
            next_row = next_row+1


    except Exception as e:
        print(f"Error - {e}")


def add_row_sheet(data, excel_path):
    """"""
    try:
        wb = load_workbook(excel_path)
        ws = wb.active

        next_row = 3

        print(f"current doc - {ws.max_row} rows")
        print(f"next row - {next_row}")
        print(f"data has values - {len(data)}")
        
        for idx, value in enumerate(data, 1):
            if idx <= ws.max_column:
                ws.cell(row=next_row, column=idx, value=data[value])
                print(f"Column {idx} - {value}")
            else:
                print("wrong number of columns")

        wb.save(excel_path)
        print(f"new row added - {next_row}")

    except Exception as e:
        print(f"Error - {e}")


def add_to_spreadsheet(data, excel_path):
    """"""
    try:
        
        sheet_obj = pd.ExcelFile(excel_path)
        sheet_names = sheet_obj.sheet_names
        sheet_name = sheet_names[0]

        print(f"current sheet: {sheet_name}")

        current_df = pd.read_excel(excel_path, sheet_name=sheet_name)
        # testing
        print(f"nunber of columns: {len(current_df.columns)} columns: {current_df.columns.tolist()}")

        # new row
        new_row = {col: None for col in current_df.columns}

        for idx, value in enumerate(data):
            print(f'idx - {idx}')
            print(f'value - {value}')
            if idx < len(current_df.columns):
                new_row[current_df.columns[idx]] = value
                print(f"Column {idx} ('{current_df.columns[idx]}') = {value}")
            else:
                print(f"Wring number of columns")

        current_df.loc[len(current_df)] = new_row

        current_df.to_excel(excel_path, sheet_name=sheet_name, index=False)
        print(f"Sheet saved: {sheet_name}")

    except Exception as e:
        print(f"Error - {e}")


def convert_to_sheetdata(results) -> list:
    """"""
    parsed_datas = []
    for parsed_data in results:
        add_data = {
            'employee_firstname': parsed_data.employee_firstname,
            'employee_lastname': parsed_data.employee_lastname,
            'pay_date': parsed_data.pay_date,
            'pay_period_start': parsed_data.pay_period_start,
            'pay_period_end': parsed_data.pay_period_end,
            'net_pay': parsed_data.net_pay,

            'base_pay_rate': parsed_data.base_pay_rate if parsed_data.base_pay_current_hours == 0 else '',
            'base_pay_current_period': parsed_data.base_pay_current_period if parsed_data.base_pay_current_hours == 0 else '',
            
            'base_pay_current_period1': parsed_data.base_pay_current_period if parsed_data.base_pay_current_hours != 0 else '',
            'base_pay_current_hours': parsed_data.base_pay_current_hours if parsed_data.base_pay_current_hours != 0 else '',
            
            'base_overtime_amount': 0,
            'base_overtime_hours': 0,

            'paid_time_off_amount': 0,
            'paid_time_off_hours': 0,

            '1099_contructor_payment': 0,
            'reimbursements': 0,
            'employer_medical_contribution': 0,
            'employer_dental_contribution': 0,
            'employer_vision_contribution': 0,
            'employee_medical_deduction': 0,
            'employee_dental_deduction': 0,
            'employee_vision_deduction': 0,
            'employer_social_security': 0,
            'employer_medicare': 0,
            'federal_unemployment_tax': 0,
            'unemployment_tax': 0,
            'employer_local_taxes': 0,
            'social_security_tax_current_period': parsed_data.social_security_tax_current_period,
            'medicare_tax_current_period': parsed_data.medicare_tax_current_period,
            'federal_income_tax_current_period': parsed_data.federal_income_tax_current_period,
            'kansas_state_tax_current_period': parsed_data.kansas_state_tax_current_period,
            'SDI_taxes': 0,
            'PFML_taxes': 0,
            'summary_taxes_current': parsed_data.summary_taxes_current
        }
        parsed_datas.append(add_data)
    
    return parsed_datas


def extract_data_from_pdf(pdf_path):
    """"""
    print(f"Pdf used - {pdf_path}")
    
    extracted_data = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            text = page.extract_text()
            if text:
                lines = text.split('\n')
                for line in lines:
                    if line.strip():
                        extracted_data.append({
                            'Page': page_num,
                            'Content': line.strip(),
                            'Source_PDF': pdf_path.split('/')[-1]
                        })

            tables = page.extract_tables()
            for table in tables:
                if table:
                    for row in table:
                        extracted_data.append({
                            'Page': page_num,
                            'Content': ' | '.join(str(cell) for cell in row if cell),
                            'Source_PDF': pdf_path.split('/')[-1]
                        })

    return extracted_data

# run to process all pdfs
# python3.11 main.py Zip.zip/ doc4.xlsx
# python3.11 main.py pdfs/ doc3.xlsx 

if __name__ == "__main__":

    output = None
    path = None
    if len(sys.argv) > 1:
        path = Path(sys.argv[1])
        output=sys.argv[2]
    
    print(f'####### Starting... #######')
    
    results = process_pdfs_from_forder(pdf_folder=path)
    converted_data = convert_to_sheetdata(results)
    add_row_sheet_list(converted_data, output) #output
    
    print(f' ####### Rows added from {str(path)} to excel sheet {output} ####### ')