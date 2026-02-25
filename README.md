# Dolibarr Daily Sales Report

This script fetches daily sales data from a Dolibarr ERP instance via its API and generates an Excel report.

The report includes:

- A summary table of sales aggregated by product.
- A detailed list of sales line items.

## Setup

1. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

2. Configure environment variables in a `.env` file:

   ```ini 
   DOLIBARR_URL=https://your-dolibarr-instance/api/index.php
   API_KEY=your_api_key
   OUTPUT_FILE_LOCATION=/path/to/output
   COMPANY_NAME="Your Company Name"
   ```

3. Run the script:

   ```bash
   python daily_report.py
   ```
