Bank Reconciliation Tool
A Python tool that automates bank reconciliation by matching bank statements with accounting exports. Handles simple one-to-one and complex many-to-one matches (like payroll).

📋 Features
Interactive file selection - Guided prompts for input files

Dual bank file support - Separate handling of debits and credits

Smart matching - Exact matches, date tolerance, amount tolerance, complex grouping

Comprehensive Excel output - 8 sheets including summary, matches, unmatched items, and suggestions

Confidence scoring - High/Medium indicators for matches

Progress tracking - Visual feedback during processing

📁 Input Files
File	Description	Expected Columns
Bank Debits	Money leaving account	Date, Amount, Description, Reference
Bank Credits	Money entering account	Date, Amount, Description, Reference
Accounting Export	General ledger entries	Date, Amount, Reference, Description, Category
🚀 Quick Start
Install requirements:

bash
pip install pandas numpy openpyxl matplotlib
Run the tool:

bash
python bank_reconciliation.py
Follow the prompts to select your Excel files

📊 Output
Excel report with these sheets:

Executive Summary - Key metrics

Matched Transactions - Successful matches

Unmatched Bank Items - Bank transactions not found

Unmatched Accounting Items - Accounting entries not matched

Bank Details - All debits and credits

Analysis - Breakdown by type

Matching Suggestions - Potential matches for review

⚙️ Configuration
Customize in code:

python
self.config = {
    'date_tolerance_days': 3,
    'amount_tolerance': 0.01,
    'complex_categories': ['Payroll', 'Bulk Payment', 'Tax']
}
🔍 How It Works
Loads and validates three Excel files

Standardizes column names and dates

Matches simple one-to-one transactions

Groups complex items (e.g., payroll by date)

Generates detailed Excel report with analysis


============================================================
RECONCILIATION SUMMARY
============================================================
Total Bank Transactions      : 245
Total Accounting Entries     : 312
Matched Transactions         : 213
Match Rate (%)               : 86.94
Reconciled Amount ($)        : 151,450.75
============================================================
