import requests
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
import os
import urllib3


urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

load_dotenv()

# --- Configuration ---
DOLIBARR_URL = os.getenv("DOLIBARR_URL")
API_KEY = os.getenv("API_KEY")
OUTPUT_FILE = f"{os.getenv('OUTPUT_FILE_LOCATION')}/Rapport_Vente_{datetime.now().strftime('%Y-%m-%d')}.xlsx"

headers = {
    "DOLAPIKEY": API_KEY,
    "Accept": "application/json"
}

def get_daily_sales():
    # 1. Define the date filter (Today)
    today_start = datetime.now().replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d')
    
    # 2. Fetch Invoices (filter by date and status)
    # We use a filter for 'delivery_date' or 'date' depending on your workflow
    params = {
        "sortfield": "datef",
        "sortorder": "ASC",
        "limit": 100,
        "sqlfilters": f"(datef:>=:{today_start})" 
    }
    
    # 3. Make the API request
    print(f"Fetching invoices for today: {today_start}")

    response = requests.get(f"{DOLIBARR_URL}/invoices", headers=headers, params=params, verify=False)
    
    if response.status_code == 404:
        print("No sales found for today.")
        return
    
    invoices = response.json()
    print(invoices)
    report_data = []

    # 4. Process each invoice to get line items
    for inv in invoices:
        ref = inv.get("ref")
        payment_type = inv.get("mode_reglement_code", "N/A")
        
        for line in inv.get("lines", []):
            report_data.append({
                "Produit": line.get("libelle") or line.get("product_label"),
                "Quantité": line.get("qty"),
                "Prix Unitaire": line.get("subprice"),
                "Total (TTC)": line.get("total_ttc")
            })

    # 5. Export to Excel
    if report_data:
        df = pd.DataFrame(report_data)
        df[['Quantité', 'Prix Unitaire', 'Total (TTC)']] = df[['Quantité', 'Prix Unitaire', 'Total (TTC)']].apply(pd.to_numeric)
        
        # Add Numbering column at index 0 (1-based)
        df.insert(0, 'Num', range(1, len(df) + 1))
        
        # --- Prepare Summary Data (Before writing to Excel) ---
        summary_df = df.groupby('Produit').agg({'Quantité': 'sum', 'Total (TTC)': 'sum'}).reset_index()
        summary_df.columns = ['Produit', 'Qté Totale', 'Total Ventes']
        summary_df.insert(0, 'Num', range(1, len(summary_df) + 1))
        
        # Create a Pandas Excel writer using XlsxWriter as the engine.
        with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
            # Layout Configuration
            start_row = 3
            summary_start_col = 0
            
            # Write Summary Table (Left)
            summary_df.to_excel(writer, sheet_name='Sales', startrow=start_row, startcol=summary_start_col, header=False, index=False)
            
            # Calculate Report Table position (Right of Summary with gap)
            report_start_col = len(summary_df.columns) + 1 # Gap of 1 column
            
            # Write Main Report Table (Right)
            df.to_excel(writer, sheet_name='Sales', startrow=start_row, startcol=report_start_col, header=False, index=False)
            
            # Get the xlsxwriter workbook and worksheet objects.
            workbook  = writer.book
            worksheet = writer.sheets['Sales']
            
            # Dimensions
            (sum_rows, sum_cols) = summary_df.shape
            (report_rows, report_cols) = df.shape
            
            # Formats
            table_header_format = workbook.add_format({
                'bold': True,
                'fg_color': '#82413e',
                'font_color': 'white',
                'border': 1,
                'align': 'center',
                'valign': 'vcenter'
            })
            
            currency_format = workbook.add_format({'num_format': '#,##0.00 CFA'})
            
            title_format = workbook.add_format({
                'bold': True,
                'font_size': 16,
                'align': 'center',
                'valign': 'vcenter',
                'fg_color': '#943734',
                'font_color': 'white',
                'border': 1
            })

            # --- Formatting Summary Table Columns (A-C) ---
            worksheet.set_column(0, 0, 10) # Num
            worksheet.set_column(1, 1, 40) # Produit
            worksheet.set_column(2, 2, 15) # Qté Totale
            worksheet.set_column(3, 3, 20, currency_format) # Total Ventes
            
            # Summary Headers
            sum_col_settings = [
                {'header': 'Num', 'header_format': table_header_format},
                {'header': 'Produit', 'header_format': table_header_format},
                {'header': 'Qté Totale', 'header_format': table_header_format},
                {'header': 'Total Ventes', 'header_format': table_header_format}
            ]
            
            # Add Summary Table
            worksheet.add_table(start_row - 1, summary_start_col, start_row + sum_rows - 1, summary_start_col + sum_cols - 1, {
                'columns': sum_col_settings,
                'style': 'Table Style Medium 3',
                'name': 'SummaryTable'
            })
            
            # Summary Title
            worksheet.merge_range(start_row - 2, summary_start_col, start_row - 2, summary_start_col + sum_cols - 1, "Résumé par Produit", title_format)

            # --- Formatting Main Report Columns (Starts at F usually) ---
            # Columns are 0-indexed. report_start_col is where N° starts.
            # Report Columns: N°, Produit, Quantité, Prix Unitaire, Total (TTC)
            worksheet.set_column(report_start_col, report_start_col, 10)     # N°
            worksheet.set_column(report_start_col + 1, report_start_col + 1, 40) # Produit
            worksheet.set_column(report_start_col + 2, report_start_col + 2, 10) # Quantité
            worksheet.set_column(report_start_col + 3, report_start_col + 3, 20, currency_format) # Prix Unitaire
            worksheet.set_column(report_start_col + 4, report_start_col + 4, 20, currency_format) # Total (TTC)
            
            # Report Headers
            report_col_settings = [{'header': column, 'header_format': table_header_format} for column in df.columns]
            
            # Add Main Report Table
            worksheet.add_table(start_row - 1, report_start_col, start_row + report_rows - 1, report_start_col + report_cols - 1, {
                'columns': report_col_settings,
                'style': 'Table Style Medium 3',
                'name': 'SalesTable'
            })
            
            # Main Title (Center over Report Table)
            report_date = datetime.now().strftime('%Y-%m-%d')
            title = f"{os.getenv('COMPANY_NAME')} - Rapport de Vente - {report_date}"
            worksheet.merge_range(0, report_start_col, 1, report_start_col + report_cols - 1, title, title_format)
                
        print(f"Report generated successfully: {OUTPUT_FILE}")
    else:
        print("No line items found.")

if __name__ == "__main__":
    get_daily_sales()