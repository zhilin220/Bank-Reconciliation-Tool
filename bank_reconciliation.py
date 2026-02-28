import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
import warnings
import os
warnings.filterwarnings('ignore')



class BankReconciliationTool:
    def __init__(self, config=None):
        """
        Initialize the reconciliation tool with configuration options
        """
        self.config = config or {
            'date_tolerance_days': 3,
            'amount_tolerance': 0.01,
            'grouping_fields': ['Date', 'Category', 'Description'],
            'complex_categories': ['Payroll', 'Bulk Payment', 'Tax', 'Salary'],
            'bank_debit_columns': {'date': 'Date', 'amount': 'Amount', 'desc': 'Description', 'ref': 'Reference'},
            'bank_credit_columns': {'date': 'Date', 'amount': 'Amount', 'desc': 'Description', 'ref': 'Reference'},
            'accounting_columns': {'date': 'Date', 'amount': 'Amount', 'ref': 'Reference', 'desc': 'Description', 'category': 'Category'}
        }
        self.results = {}
        
    def get_file_paths(self):
        """
        Interactively prompt user for file paths
        """
        print("\n" + "="*60)
        print("BANK RECONCILIATION TOOL - FILE SELECTION")
        print("="*60)
        
        while True:
            # Get bank debits file
            while True:
                bank_debits = input("\n📁 Enter path to BANK DEBITS Excel file (money leaving account): ").strip()
                if bank_debits.lower() == 'quit':
                    return None, None, None
                if os.path.exists(bank_debits):
                    if bank_debits.endswith(('.xlsx', '.xls')):
                        break
                    else:
                        print("❌ File must be Excel format (.xlsx or .xls)")
                else:
                    print(f"❌ File not found: {bank_debits}")
            
            # Get bank credits file
            while True:
                bank_credits = input("\n📁 Enter path to BANK CREDITS Excel file (money entering account): ").strip()
                if bank_credits.lower() == 'quit':
                    return None, None, None
                if os.path.exists(bank_credits):
                    if bank_credits.endswith(('.xlsx', '.xls')):
                        break
                    else:
                        print("❌ File must be Excel format (.xlsx or .xls)")
                else:
                    print(f"❌ File not found: {bank_credits}")
            
            # Get accounting file
            while True:
                accounting = input("\n📁 Enter path to ACCOUNTING SYSTEM export Excel file: ").strip()
                if accounting.lower() == 'quit':
                    return None, None, None
                if os.path.exists(accounting):
                    if accounting.endswith(('.xlsx', '.xls')):
                        break
                    else:
                        print("❌ File must be Excel format (.xlsx or .xls)")
                else:
                    print(f"❌ File not found: {accounting}")
            
            # Confirm files
            print("\n" + "-"*40)
            print("Selected files:")
            print(f"  Bank Debits: {bank_debits}")
            print(f"  Bank Credits: {bank_credits}")
            print(f"  Accounting: {accounting}")
            print("-"*40)
            
            confirm = input("\n✅ Are these files correct? (yes/no): ").strip().lower()
            if confirm in ['yes', 'y', '']:
                return bank_debits, bank_credits, accounting
            else:
                print("\n🔄 Let's try again...")
    
    def load_files(self, bank_debits_file=None, bank_credits_file=None, accounting_file=None):
        """
        Load data from three Excel files
        """
        # If files not provided, prompt user
        if not all([bank_debits_file, bank_credits_file, accounting_file]):
            bank_debits_file, bank_credits_file, accounting_file = self.get_file_paths()
            if not all([bank_debits_file, bank_credits_file, accounting_file]):
                print("\n❌ File selection cancelled.")
                return False
        
        print("\n" + "="*60)
        print("LOADING FILES...")
        print("="*60)
        
        try:
            # Load bank debits (money leaving account)
            print(f"\n📊 Loading bank debits: {os.path.basename(bank_debits_file)}")
            self.df_bank_debits = pd.read_excel(bank_debits_file)
            print(f"   ✅ Loaded {len(self.df_bank_debits)} debit transactions")
            
            # Load bank credits (money entering account)
            print(f"\n📊 Loading bank credits: {os.path.basename(bank_credits_file)}")
            self.df_bank_credits = pd.read_excel(bank_credits_file)
            print(f"   ✅ Loaded {len(self.df_bank_credits)} credit transactions")
            
            # Load accounting data
            print(f"\n📊 Loading accounting data: {os.path.basename(accounting_file)}")
            self.df_accounting = pd.read_excel(accounting_file)
            print(f"   ✅ Loaded {len(self.df_accounting)} accounting entries")
            
            # Add type indicators
            self.df_bank_debits['Type'] = 'Debit'
            self.df_bank_debits['Amount'] = -abs(self.df_bank_debits[self.config['bank_debit_columns']['amount']])  # Negative for debits
            
            self.df_bank_credits['Type'] = 'Credit'
            self.df_bank_credits['Amount'] = abs(self.df_bank_credits[self.config['bank_credit_columns']['amount']])  # Positive for credits
            
            # Standardize column names
            self._standardize_columns()
            
            # Combine bank transactions
            self.df_bank = pd.concat([self.df_bank_debits, self.df_bank_credits], ignore_index=True)
            self.df_bank = self.df_bank.sort_values('Date')
            
            print(f"\n📈 Total bank transactions: {len(self.df_bank)}")
            print(f"   Debits: {len(self.df_bank_debits)} | Credits: {len(self.df_bank_credits)}")
            
            return True
            
        except Exception as e:
            print(f"\n❌ Error loading files: {str(e)}")
            return False
    
    def _standardize_columns(self):
        """
        Standardize column names across all dataframes
        """
        try:
            # Standardize bank debits
            col_map = self.config['bank_debit_columns']
            rename_dict = {}
            if col_map['date'] in self.df_bank_debits.columns:
                rename_dict[col_map['date']] = 'Date'
            if col_map['desc'] in self.df_bank_debits.columns:
                rename_dict[col_map['desc']] = 'Description'
            if col_map.get('ref') and col_map['ref'] in self.df_bank_debits.columns:
                rename_dict[col_map['ref']] = 'Reference'
            self.df_bank_debits.rename(columns=rename_dict, inplace=True)
            
            # Standardize bank credits
            col_map = self.config['bank_credit_columns']
            rename_dict = {}
            if col_map['date'] in self.df_bank_credits.columns:
                rename_dict[col_map['date']] = 'Date'
            if col_map['desc'] in self.df_bank_credits.columns:
                rename_dict[col_map['desc']] = 'Description'
            if col_map.get('ref') and col_map['ref'] in self.df_bank_credits.columns:
                rename_dict[col_map['ref']] = 'Reference'
            self.df_bank_credits.rename(columns=rename_dict, inplace=True)
            
            # Standardize accounting
            col_map = self.config['accounting_columns']
            rename_dict = {}
            if col_map['date'] in self.df_accounting.columns:
                rename_dict[col_map['date']] = 'Date'
            if col_map['amount'] in self.df_accounting.columns:
                rename_dict[col_map['amount']] = 'Amount'
            if col_map['ref'] in self.df_accounting.columns:
                rename_dict[col_map['ref']] = 'Reference'
            if col_map.get('desc') and col_map['desc'] in self.df_accounting.columns:
                rename_dict[col_map['desc']] = 'Description'
            if col_map.get('category') and col_map['category'] in self.df_accounting.columns:
                rename_dict[col_map['category']] = 'Category'
            self.df_accounting.rename(columns=rename_dict, inplace=True)
            
            # Convert dates
            for df in [self.df_bank_debits, self.df_bank_credits, self.df_accounting]:
                if 'Date' in df.columns:
                    df['Date'] = pd.to_datetime(df['Date'])
                    
        except Exception as e:
            print(f"⚠️  Warning: Column standardization issue: {str(e)}")
            print("   Please ensure your files have the expected column names.")
    
    def match_with_date_tolerance(self, bank_row, acct_rows, days_tolerance=None):
        """
        Match transactions within date tolerance
        """
        if days_tolerance is None:
            days_tolerance = self.config['date_tolerance_days']
            
        bank_date = bank_row['Date']
        date_mask = (acct_rows['Date'] - bank_date).abs() <= timedelta(days=days_tolerance)
        amount_mask = abs(acct_rows['Amount'] - bank_row['Amount']) <= self.config['amount_tolerance']
        
        return acct_rows[date_mask & amount_mask]
    
    def find_complex_matches(self, category):
        """
        Find complex matches (multiple accounting entries to one bank entry)
        """
        # Filter accounting entries for this category
        category_acct = self.df_accounting[self.df_accounting['Category'].str.contains(category, case=False, na=False)]
        
        if category_acct.empty:
            return pd.DataFrame()
        
        # Group by date
        grouped = category_acct.groupby(category_acct['Date'].dt.date).agg({
            'Amount': 'sum',
            'Reference': lambda x: ', '.join(x),
            'Description': lambda x: ' | '.join(x[:3]) + ('...' if len(x) > 3 else '')
        }).reset_index()
        
        grouped.columns = ['Date', 'Grouped_Amount', 'References', 'Descriptions']
        grouped['Date'] = pd.to_datetime(grouped['Date'])
        grouped['Match_Type'] = f'Complex ({category})'
        grouped['Matched_Count'] = category_acct.groupby(category_acct['Date'].dt.date).size().values
        
        return grouped
    
    def run_reconciliation(self):
        """
        Main reconciliation logic
        """
        print("\n" + "="*60)
        print("RUNNING RECONCILIATION...")
        print("="*60)
        
        # Initialize results containers
        matches = []
        unmatched_bank = []
        unmatched_accounting = self.df_accounting.copy()
        unmatched_accounting['Status'] = 'Unmatched'
        
        # Separate complex categories
        complex_pattern = '|'.join(self.config['complex_categories'])
        complex_acct = self.df_accounting[
            self.df_accounting['Category'].str.contains(complex_pattern, case=False, na=False)
        ]
        simple_acct = self.df_accounting[
            ~self.df_accounting['Category'].str.contains(complex_pattern, case=False, na=False)
        ]
        
        # Process each bank transaction
        match_count = 0
        total_bank = len(self.df_bank)
        
        for idx, (_, bank_row) in enumerate(self.df_bank.iterrows()):
            # Show progress
            if (idx + 1) % 10 == 0 or idx + 1 == total_bank:
                print(f"   Processing: {idx + 1}/{total_bank} transactions...")
            
            bank_amount = bank_row['Amount']
            matched = False
            
            # Try simple matches first (one-to-one)
            simple_candidates = simple_acct[
                (abs(simple_acct['Amount'] - bank_amount) <= self.config['amount_tolerance'])
            ]
            
            if not simple_candidates.empty:
                # Find best date match
                simple_candidates = simple_candidates.copy()
                simple_candidates['Date_Diff'] = abs(simple_candidates['Date'] - bank_row['Date']).dt.days
                best_match = simple_candidates.nsmallest(1, 'Date_Diff').iloc[0]
                
                if best_match['Date_Diff'] <= self.config['date_tolerance_days']:
                    # Record match
                    match_record = {
                        'Bank_Date': bank_row['Date'].strftime('%Y-%m-%d'),
                        'Bank_Amount': bank_amount,
                        'Bank_Description': bank_row.get('Description', ''),
                        'Bank_Type': bank_row['Type'],
                        'Bank_Reference': bank_row.get('Reference', ''),
                        'Accounting_Date': best_match['Date'].strftime('%Y-%m-%d'),
                        'Accounting_Amount': best_match['Amount'],
                        'Accounting_Reference': best_match['Reference'],
                        'Accounting_Description': best_match.get('Description', ''),
                        'Accounting_Category': best_match.get('Category', ''),
                        'Match_Type': 'Simple (One-to-One)',
                        'Match_Confidence': 'High'
                    }
                    matches.append(match_record)
                    
                    # Remove matched accounting entry
                    simple_acct = simple_acct[simple_acct['Reference'] != best_match['Reference']]
                    unmatched_accounting = unmatched_accounting[unmatched_accounting['Reference'] != best_match['Reference']]
                    matched = True
                    match_count += 1
            
            # If no simple match, try complex matches
            if not matched:
                for category in self.config['complex_categories']:
                    complex_candidates = self.find_complex_matches(category)
                    
                    if not complex_candidates.empty:
                        complex_candidates = complex_candidates[
                            abs(complex_candidates['Grouped_Amount'] - bank_amount) <= self.config['amount_tolerance']
                        ]
                        
                        if not complex_candidates.empty:
                            # Find best date match
                            complex_candidates = complex_candidates.copy()
                            complex_candidates['Date_Diff'] = abs(complex_candidates['Date'] - bank_row['Date']).dt.days
                            best_match = complex_candidates.nsmallest(1, 'Date_Diff').iloc[0]
                            
                            if best_match['Date_Diff'] <= self.config['date_tolerance_days']:
                                match_record = {
                                    'Bank_Date': bank_row['Date'].strftime('%Y-%m-%d'),
                                    'Bank_Amount': bank_amount,
                                    'Bank_Description': bank_row.get('Description', ''),
                                    'Bank_Type': bank_row['Type'],
                                    'Bank_Reference': bank_row.get('Reference', ''),
                                    'Accounting_Date': best_match['Date'].strftime('%Y-%m-%d'),
                                    'Accounting_Amount': best_match['Grouped_Amount'],
                                    'Accounting_Reference': best_match['References'],
                                    'Accounting_Description': best_match['Descriptions'],
                                    'Accounting_Category': category,
                                    'Match_Type': f'Complex (Multiple {category} Entries)',
                                    'Match_Confidence': 'Medium',
                                    'Matched_Count': best_match['Matched_Count']
                                }
                                matches.append(match_record)
                                
                                # Remove matched accounting entries
                                mask = (unmatched_accounting['Category'].str.contains(category, case=False, na=False)) & \
                                       (unmatched_accounting['Date'].dt.date == best_match['Date'].date())
                                unmatched_accounting = unmatched_accounting[~mask]
                                matched = True
                                match_count += 1
                                break
            
            if not matched:
                # Add to unmatched bank
                bank_row_dict = bank_row.to_dict()
                bank_row_dict['Status'] = 'Unmatched'
                unmatched_bank.append(bank_row_dict)
        
        # Store results
        self.results = {
            'matches': pd.DataFrame(matches) if matches else pd.DataFrame(),
            'unmatched_bank': pd.DataFrame(unmatched_bank) if unmatched_bank else pd.DataFrame(),
            'unmatched_accounting': unmatched_accounting,
            'statistics': self._calculate_statistics(len(matches), len(unmatched_bank), len(unmatched_accounting))
        }
        
        print(f"\n✅ Reconciliation complete! Found {len(matches)} matches.")
        
        return self.results
    
    def _calculate_statistics(self, matched_count, unmatched_bank_count, unmatched_acct_count):
        """
        Calculate reconciliation statistics
        """
        total_bank = matched_count + unmatched_bank_count
        total_acct = matched_count + unmatched_acct_count
        
        return {
            'Date': datetime.now().strftime('%Y-%m-%d %H:%M'),
            'Total Bank Transactions': total_bank,
            'Total Accounting Entries': total_acct,
            'Matched Transactions': matched_count,
            'Unmatched Bank Items': unmatched_bank_count,
            'Unmatched Accounting Items': unmatched_acct_count,
            'Match Rate (%)': round((matched_count / total_bank * 100) if total_bank > 0 else 0, 2),
            'Total Bank Amount ($)': round(self.df_bank['Amount'].sum(), 2) if hasattr(self, 'df_bank') else 0,
            'Total Accounting Amount ($)': round(self.df_accounting['Amount'].sum(), 2) if hasattr(self, 'df_accounting') else 0,
            'Reconciled Amount ($)': round(sum([m['Bank_Amount'] for m in self.results.get('matches', [])]), 2) if 'matches' in self.results else 0
        }
    
    def generate_excel_report(self, output_file=None):
        """
        Generate comprehensive Excel report with multiple sheets
        """
        if output_file is None:
            # Generate default filename with timestamp
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            output_file = f'bank_reconciliation_{timestamp}.xlsx'
        
        print(f"\n📝 Generating Excel report: {output_file}")
        
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Sheet 1: Executive Summary
            summary_df = pd.DataFrame(list(self.results['statistics'].items()), 
                                    columns=['Metric', 'Value'])
            summary_df.to_excel(writer, sheet_name='Executive Summary', index=False)
            
            # Sheet 2: Matched Transactions
            if not self.results['matches'].empty:
                self.results['matches'].to_excel(writer, sheet_name='Matched Transactions', index=False)
                print(f"   ✓ Added {len(self.results['matches'])} matched transactions")
            
            # Sheet 3: Unmatched Bank Items
            if not self.results['unmatched_bank'].empty:
                self.results['unmatched_bank'].to_excel(writer, sheet_name='Unmatched Bank Items', index=False)
                print(f"   ✓ Added {len(self.results['unmatched_bank'])} unmatched bank items")
            
            # Sheet 4: Unmatched Accounting Items
            if not self.results['unmatched_accounting'].empty:
                self.results['unmatched_accounting'].to_excel(writer, sheet_name='Unmatched Accounting Items', index=False)
                print(f"   ✓ Added {len(self.results['unmatched_accounting'])} unmatched accounting items")
            
            # Sheet 5: Bank Debits Detail
            self.df_bank_debits.to_excel(writer, sheet_name='Bank Debits', index=False)
            
            # Sheet 6: Bank Credits Detail
            self.df_bank_credits.to_excel(writer, sheet_name='Bank Credits', index=False)
            
            # Sheet 7: Reconciliation Analysis
            analysis_data = self._generate_analysis()
            if not analysis_data.empty:
                analysis_data.to_excel(writer, sheet_name='Analysis', index=False)
            
            # Sheet 8: Matching Suggestions
            suggestions = self._generate_matching_suggestions()
            if not suggestions.empty:
                suggestions.to_excel(writer, sheet_name='Matching Suggestions', index=False)
                print(f"   ✓ Added {len(suggestions)} matching suggestions")
        
        print(f"\n✅ Report saved to: {output_file}")
        return output_file
    
    def _generate_analysis(self):
        """
        Generate detailed analysis of reconciliation
        """
        analysis = []
        
        # Analysis by bank transaction type
        if not self.results['matches'].empty:
            for bank_type in ['Debit', 'Credit']:
                type_matches = self.results['matches'][self.results['matches']['Bank_Type'] == bank_type]
                if not type_matches.empty:
                    analysis.append({
                        'Analysis Category': f'{bank_type} Transactions',
                        'Count': len(type_matches),
                        'Total Amount': round(type_matches['Bank_Amount'].sum(), 2),
                        'Average Amount': round(type_matches['Bank_Amount'].mean(), 2)
                    })
        
        # Analysis by match type
        if not self.results['matches'].empty and 'Match_Type' in self.results['matches'].columns:
            for match_type in self.results['matches']['Match_Type'].unique():
                type_matches = self.results['matches'][self.results['matches']['Match_Type'] == match_type]
                analysis.append({
                    'Analysis Category': f'Match Type: {match_type}',
                    'Count': len(type_matches),
                    'Total Amount': round(type_matches['Bank_Amount'].sum(), 2),
                    'Average Amount': round(type_matches['Bank_Amount'].mean(), 2)
                })
        
        return pd.DataFrame(analysis)
    
    def _generate_matching_suggestions(self):
        """
        Generate suggestions for unmatched items
        """
        suggestions = []
        
        if self.results['unmatched_bank'].empty or self.results['unmatched_accounting'].empty:
            return pd.DataFrame()
        
        # Look for potential matches with date tolerance
        for _, bank_row in self.results['unmatched_bank'].iterrows():
            for _, acct_row in self.results['unmatched_accounting'].iterrows():
                date_diff = abs((bank_row['Date'] - acct_row['Date']).days)
                amount_diff = abs(bank_row['Amount'] - acct_row['Amount'])
                
                if date_diff <= self.config['date_tolerance_days'] and amount_diff <= self.config['amount_tolerance'] * 100:
                    suggestions.append({
                        'Bank_Date': bank_row['Date'].strftime('%Y-%m-%d'),
                        'Bank_Amount': round(bank_row['Amount'], 2),
                        'Bank_Description': bank_row.get('Description', ''),
                        'Accounting_Date': acct_row['Date'].strftime('%Y-%m-%d'),
                        'Accounting_Amount': round(acct_row['Amount'], 2),
                        'Accounting_Reference': acct_row['Reference'],
                        'Date_Difference_Days': date_diff,
                        'Amount_Difference': round(amount_diff, 2),
                        'Suggestion_Confidence': 'High' if date_diff == 0 and amount_diff == 0 else 'Medium'
                    })
        
        # Remove duplicates and sort
        if suggestions:
            suggestions_df = pd.DataFrame(suggestions)
            suggestions_df = suggestions_df.drop_duplicates(subset=['Bank_Date', 'Bank_Amount', 'Accounting_Reference'])
            suggestions_df = suggestions_df.sort_values(['Suggestion_Confidence', 'Date_Difference_Days'])
            return suggestions_df.head(20)  # Limit to top 20 suggestions
        
        return pd.DataFrame()
    
    def print_summary(self):
        """
        Print reconciliation summary to console
        """
        print("\n" + "="*60)
        print("RECONCILIATION SUMMARY")
        print("="*60)
        
        stats = self.results['statistics']
        for key, value in stats.items():
            if isinstance(value, float):
                print(f"{key:30}: {value:,.2f}")
            else:
                print(f"{key:30}: {value}")
        
        print("="*60)


def main():
    """
    Main function to run the reconciliation tool
    """
    print("\n" + "="*60)
    print("BANK RECONCILIATION TOOL")
    print("="*60)
    print("\nThis tool will help you reconcile bank statements with accounting records.")
    print("You'll need three Excel files:")
    print("  1. Bank Debits - Money leaving your account")
    print("  2. Bank Credits - Money entering your account")
    print("  3. Accounting Export - Your general ledger entries")
    print("\nType 'quit' at any prompt to exit.")
    
    # Initialize tool
    tool = BankReconciliationTool()
    
    # Load files (will prompt interactively)
    if not tool.load_files():
        print("\n❌ File loading failed. Exiting...")
        return
    
    # Run reconciliation
    results = tool.run_reconciliation()
    
    # Print summary
    tool.print_summary()
    
    # Ask for output file name
    print("\n" + "-"*40)
    custom_output = input("📝 Enter output Excel filename (or press Enter for default): ").strip()
    
    if custom_output:
        if not custom_output.endswith('.xlsx'):
            custom_output += '.xlsx'
        output_file = custom_output
    else:
        output_file = None
    
    # Generate report
    tool.generate_excel_report(output_file)
    
    print("\n" + "="*60)
    print("✅ RECONCILIATION COMPLETE!")
    print("="*60)


if __name__ == "__main__":
    main()
    
    