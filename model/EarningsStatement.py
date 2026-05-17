import re
from datetime import datetime
from dataclasses import dataclass
from typing import Optional, List, Dict

@dataclass
class EarningsStatement:
    """data from pdf"""

    # employer
    employer_name: str = ""
    employer_address: str = ""
    employer_city_state_zip: str = ""
    employer_city: str = ""
    employer_state: str = ""
    employer_zip: str = ""
    employer_phone: str = ""

    # epmloyee
    employee_name: str = ""
    employee_firstname: str = "",
    employee_lastname: str = "",
    employee_address: str = ""
    employee_city_state_zip: str = ""
    employee_city: str = ""
    employee_state: str = ""
    employee_zip: str = ""

    # pay period
    pay_period_start: str = ""
    pay_period_end: str = ""
    pay_date: str = ""

    # financials
    gross_pay: float = 0.0
    net_pay: float = 0.0

    # earning details
    base_pay_rate: float = 0.0
    base_pay_current_hours: float = 0.0
    base_pay_current_period: float = 0.0
    base_pay_ytd_hours: float = 0.0
    base_pay_ytd_amount: float = 0.0

    # taxes
    social_security_tax_current_period: float = 0.0
    social_security_tax_ytd_amout: float = 0.0
    medicare_tax_current_period: float = 0.0
    medicare_tax_ytd_amout: float = 0.0
    federal_income_tax_current_period: float = 0.0
    federal_income_tax_ytd_amout: float = 0.0
    kansas_state_tax_current_period: float = 0.0
    kansas_state_tax_ytd_amout: float = 0.0

    # summary
    summary_gross_pay_current: float = 0.0
    summary_gross_pay_ytd: float = 0.0
    summary_deductions_current: float = 0.0
    summary_deductions_ytd: float = 0.0
    summary_taxes_current: float = 0.0
    summary_taxes_ytd: float = 0.0
    summary_net_pay_current: float = 0.0
    summary_net_pay_ytd: float = 0.0

    # metadata
    paystub_id: str = ""
    source_file: str = ""


    def to_dict(self) -> Dict:
        """Excel export"""
        return {
            # employer
            'Employer_Name': self.employer_name,
            'Employer_Address': self.employer_address,
            'Employer_City_State_Zip': self.employer_city_state_zip,
            'Employer_State': self.employer_state,
            'Employer_City': self.employer_city,
            'Employer_Zip': self.employer_zip,
            'Employer_Phone': self.employer_phone,

            # employee
            'Employee_Name': self.employee_name,
            'Employee_Firstname': self.employee_firstname,
            'Employee_Lastname': self.employee_lastname,
            'Employee_Address': self.employee_address,
            'Employee_City_State_Zip': self.employee_city_state_zip,
            'Employee_State': self.employee_state,
            'Employee_City': self.employee_city,
            'Employee_Zip': self.employee_zip,

            # payments
            'Pay_Period_Start': self.pay_period_start,
            'Pay_Period_End': self.pay_period_end,
            'Pay_Date': self.pay_date,
            'Gross_Pay': self.gross_pay,
            'Net_Pay': self.net_pay,

            # base
            'Base_Pay_Rate': self.base_pay_rate,
            'Base_Pay_Hours': self.base_pay_hours,
            'Base_Pay_Amount': self.base_pay_amount,

            # taxes
            'Social_Security_Tax_Current_Period': self.social_security_tax_current_period,
            'Social_Security_Tax_Ytd_Amout': self.social_security_tax_ytd_amout,
            'Medicare_Tax_Current_Period': self.medicare_tax_current_period,
            'Medicare_Tax_YTD_Amout': self.medicare_tax_ytd_amout,
            'Federal_Income_Tax_Current_Period': self.federal_income_tax_current_period,
            'Federal_Income_Tax_YTD_Amout': self.federal_income_tax_ytd_amout,
            'Kansas_State_Tax_Current_Period': self.kansas_state_tax_current_period,
            'Kansas_State_Tax_YTD_Amout': self.kansas_state_tax_ytd_amout,

            # summary
            'Summary_Gross_Pay_Current': self.summary_gross_pay_current,
            'Summary_Gross_Pay_YTD': self.summary_gross_pay_ytd,
            'Summary_Deductions_Current': self.summary_deductions_current,
            'Summary_Deductions_YTD': self.summary_deductions_ytd,
            'Summary_Taxes_Current': self.summary_taxes_current,
            'Summary_Taxes_YTD': self.summary_taxes_ytd,
            'Summary_Net_Pay_Current': self.summary_net_pay_current,
            'Summary_Net_Pay_YTD': self.summary_net_pay_ytd,

            'Paystub_ID': self.paystub_id,
            'Source_File': self.source_file,
            'Processed_Date': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
    
    def to_list(self) -> List:
        return list(self.to_dict().values())
    

class EarningsStatementParser:
    """parse into object"""

    def __init__(self, raw_data: List[Dict]):
        """""" 
        self.raw_data = raw_data
        self.full_text = self._extract_full_text()

    def _extract_full_text(self) -> str:
        """"""
        texts = [item['Content'] for item in self.raw_data]
        return ' '.join(texts)
    
    def _extract_employer_info(self) -> tuple:
        """employer name, address, pnone"""
        text = self.full_text
        raw_employer_name = self.raw_data[3]
        raw_employer_address = self.raw_data[4]
        raw_employer_city_state_zip = self.raw_data[5]
        raw_employer_phone = self.raw_data[6]

        # employer name
        employer_name = raw_employer_name['Content'][:-2]
        # employer address
        employer_address = raw_employer_address['Content'][:-2]
        # employer city state zip
        employer_city_state_zip = raw_employer_city_state_zip['Content'][:-14]
        # employer phone
        employer_phone = raw_employer_phone['Content'][7:-25]
        
        return employer_name, employer_address, employer_city_state_zip, employer_phone
    
    def _extract_employee_info(self) -> tuple:
        """employer name, address, pnone"""
        raw_employee_name = self.raw_data[10]
        raw_employee_address = self.raw_data[11]
        raw_employee_city_state_zip = self.raw_data[12]
        employee_name = raw_employee_name['Content']

        employee_array = employee_name.split()
        employee_firstname = employee_array[0]
        employee_lastname = employee_array[1]
        employee_address = raw_employee_address['Content'][:-2]
        employee_city_state_zip = raw_employee_city_state_zip['Content'][:-15]

        return employee_name, employee_address, employee_city_state_zip, employee_firstname, employee_lastname


    def _extract_pay_dates(self) -> tuple:
        """"""
        raw_pay_date = self.raw_data[9]
        raw_pay_period = self.raw_data[6]

        start_date, end_date = "", ""
        period_match = re.search(r'\s+(\d{1,2}/\d{1,2}/\d{4})\s*-\s*(\d{1,2}/\d{1,2}/\d{4})', raw_pay_period['Content'], re.IGNORECASE)
        if period_match:
            start_date = period_match.group(1)
            end_date = period_match.group(2)
        
        pay_date = ""
        pay_date_match = re.search(r'\s+(\d{1,2}/\d{1,2}/\d{4})', raw_pay_date['Content'], re.IGNORECASE)
        if pay_date_match:
            pay_date = pay_date_match.group(1)

        return pay_date, start_date, end_date
    

    def _extract_earnings(self) -> tuple:
        """"""
        raw_earnings_net = self.raw_data[16]
        raw_earnings_gross = self.raw_data[13]
        net_pay = 0.0
        gross_pay = 0.0
        earnings_match = re.search(r'\$\d+\.?\d*', raw_earnings_gross['Content'], re.IGNORECASE)
        if earnings_match:
            """"""
            gross_pay = earnings_match.group(0)
        net_pay = raw_earnings_net['Content']

        return net_pay, gross_pay
    
    
    def _extract_pay_details(self) -> tuple:
        """"""
        raw_payments = self.raw_data[20]['Content']
        raw_payments = raw_payments.replace('-', '0.00')
        raw_payments = raw_payments.replace('$', '').replace(',', '')

        values = re.findall(r'\d+\.?\d*', raw_payments)

        # raw_payments_array = raw_payments.split()

        base_pay_rate = values[0]
        base_pay_current_hours = values[1]
        base_pay_current_period = values[2]
        base_pay_ytd_hours = values[3]
        base_pay_ytd_amount = values[4]

        return base_pay_rate, base_pay_current_hours, base_pay_current_period, base_pay_ytd_hours, base_pay_ytd_amount


    def _extract_employee_taxes(self) -> tuple:
        """"""
        social_security_tax_current_period = 0.0
        social_security_tax_ytd_amout = 0.0

        medicare_tax_current_period = 0.0
        medicare_tax_ytd_amout = 0.0

        kansas_state_tax_current_period = 0.0
        kansas_state_tax_ytd_amout = 0.0

        federal_income_tax_current_period = 0.0
        federal_income_tax_ytd_amout = 0.0

        for item in self.raw_data:
            content = item['Content']
            if 'Social Security Tax - Employee' in content:
                amounts = re.findall(r'\$(\d+(?:\.\d{2})?)', content, re.IGNORECASE)
                social_security_tax_current_period = amounts[0]
                social_security_tax_ytd_amout = amounts[1]

            if 'Medicare Tax - Employee' in content:
                amounts = re.findall(r'\$(\d+(?:\.\d{2})?)', content, re.IGNORECASE)
                medicare_tax_current_period = amounts[0]
                medicare_tax_ytd_amout = amounts[1]

            if 'Federal Income Tax' in content:
                amounts = re.findall(r'\$(\d+(?:\.\d{2})?)', content, re.IGNORECASE)
                federal_income_tax_current_period = amounts[0]
                federal_income_tax_ytd_amout = amounts[1]
                test = ""

            if 'Kansas State Tax' in content:
                amounts = re.findall(r'\$(\d+(?:\.\d{2})?)', content, re.IGNORECASE)
                kansas_state_tax_current_period = amounts[0]
                kansas_state_tax_ytd_amout = amounts[1]

        return  (
                    social_security_tax_current_period, 
                    social_security_tax_ytd_amout, 
                    medicare_tax_current_period, 
                    medicare_tax_ytd_amout, 
                    federal_income_tax_current_period, 
                    federal_income_tax_ytd_amout, 
                    kansas_state_tax_current_period, 
                    kansas_state_tax_ytd_amout
                )
    
    def _extract_summary(self) -> tuple:
        """"""
        summary_gross_pay_current = 0
        summary_gross_pay_ytd = 0
        summary_deductions_current = 0
        summary_deductions_ytd = 0
        summary_taxes_current = 0
        summary_taxes_ytd = 0
        summary_net_pay_current = 0
        summary_net_pay_ytd = 0
        paystub_id = ''
        source_file = ''

        # Source_PDF
        if len(self.raw_data) > 0:
            source_file = self.raw_data[0]['Source_PDF']

        for item in self.raw_data:
            content = item['Content']
            if 'Gross Pay' in content:
                summary_gross_pay_pattern = r"Gross\sPay.*?\$(\d+(?:\.\d{2})?).*?\$(\d+(?:\.\d{2})?)"
                match_summary_gross_pay = re.search(summary_gross_pay_pattern, content, re.IGNORECASE)
                if match_summary_gross_pay:
                    summary_gross_pay = match_summary_gross_pay.group(0)
                    summary_gross_pay_current = match_summary_gross_pay.group(1)
                    summary_gross_pay_ytd = match_summary_gross_pay.group(2)

            if 'Deductions' in content:
                summary_deductions_pattern = r"Deductions.*?\$(\d+(?:\.\d{2})?).*?\$(\d+(?:\.\d{2})?)"
                match_summary_deductions = re.search(summary_deductions_pattern, content, re.IGNORECASE)
                if match_summary_deductions:
                    summary_deductions = match_summary_deductions.group(0)
                    summary_deductions_current = match_summary_deductions.group(1)
                    summary_deductions_ytd = match_summary_deductions.group(2)

            if 'Taxes' in content:
                summary_taxes_pattern = r"Taxes.*?\$(\d+(?:\.\d{2})?).*?\$(\d+(?:\.\d{2})?)"
                match_summary_taxes = re.search(summary_taxes_pattern, content, re.IGNORECASE)
                if match_summary_taxes:
                    summary_taxes = match_summary_taxes.group(0)
                    summary_taxes_current = match_summary_taxes.group(1)
                    summary_taxes_ytd = match_summary_taxes.group(2)
            
            if 'Net Pay' in content:
                summary_net_pay_pattern = r"Net\sPay.*?\$(\d+(?:\.\d{2})?).*?\$(\d+(?:\.\d{2})?)"
                match_net_pay_taxes = re.search(summary_net_pay_pattern, content, re.IGNORECASE) 
                if match_net_pay_taxes:
                    summary_net_pay = match_net_pay_taxes.group(0)
                    summary_net_pay_current = match_net_pay_taxes.group(1)
                    summary_net_pay_ytd = match_net_pay_taxes.group(2)

            if 'Paystub generated by PAYSTUB ID' in content:
                summary_paystub_pattern = r"PAYSTUB\sID:\s*([a-f0-9]+)"
                match_paystub = re.search(summary_paystub_pattern, content, re.IGNORECASE)
                if match_paystub:
                    paystub_id = match_paystub.group(1)

        return (
                summary_gross_pay_current, 
                summary_gross_pay_ytd, 
                summary_deductions_current, 
                summary_deductions_ytd,
                summary_taxes_current,
                summary_taxes_ytd,
                summary_net_pay_current,
                summary_net_pay_ytd,
                paystub_id,
                source_file
            )

    # parser
    def parse(self) -> EarningsStatement:

        employer_info = self._extract_employer_info()
        employee_info = self._extract_employee_info()
        pay_dates = self._extract_pay_dates()
        earnings = self._extract_earnings()
        base_pay_details = self._extract_pay_details()
        employee_taxes = self._extract_employee_taxes()
        summary = self._extract_summary()

        result = EarningsStatement(
            # employer
            employer_name=employer_info[0],
            employer_address=employer_info[1],
            employer_city_state_zip=employer_info[2],
            employer_phone=employer_info[3],
            
            #employee
            employee_name=employee_info[0],
            employee_address=employee_info[1],
            employee_city_state_zip=employee_info[2],
            employee_firstname=employee_info[3],
            employee_lastname=employee_info[4],

            #pay dates
            pay_date=pay_dates[0],
            pay_period_start=pay_dates[1],
            pay_period_end=pay_dates[2],

            #earning
            net_pay=earnings[0],
            gross_pay=earnings[1],

            #payments
            base_pay_rate=base_pay_details[0],
            base_pay_current_hours=base_pay_details[1],
            base_pay_current_period=base_pay_details[2],
            base_pay_ytd_hours=base_pay_details[3],
            base_pay_ytd_amount=base_pay_details[4],

            #taxes
            social_security_tax_current_period = employee_taxes[0], 
            social_security_tax_ytd_amout = employee_taxes[1], 
            medicare_tax_current_period = employee_taxes[2], 
            medicare_tax_ytd_amout = employee_taxes[3], 
            federal_income_tax_current_period = employee_taxes[4], 
            federal_income_tax_ytd_amout = employee_taxes[5], 
            kansas_state_tax_current_period = employee_taxes[6], 
            kansas_state_tax_ytd_amout = employee_taxes[7],

            #summary
            summary_gross_pay_current = summary[0], 
            summary_gross_pay_ytd = summary[1], 
            summary_deductions_current = summary[2], 
            summary_deductions_ytd = summary[3],
            summary_taxes_current = summary[4],
            summary_taxes_ytd = summary[5],
            summary_net_pay_current = summary[6],
            summary_net_pay_ytd = summary[7],
            paystub_id=summary[8],
            source_file=summary[9]
        )   

        return result
