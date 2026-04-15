# python-finance-scripts
Collection of Python utilities for financial data processing and reconciliation


# Python Finance Scripts

Collection of production-ready Python scripts for financial operations, reconciliation, and data processing. These utilities were developed for internal banking operations and third-party payment processing workflows.

## Scripts Overview

| Script | Purpose | Input Format |
|--------|---------|--------------|
| `reconcile_swift.py` | Match SWIFT messages to internal ledgers | CSV, MT940 |
| `fx_converter.py` | Multi-currency conversion with historical rates | JSON, API |
| `batch_payment.py` | Generate batch payment files for multiple banks | CSV templates |
| `compliance_check.py` | Basic AML/sanctions screening simulation | Text, CSV |
| `account_statement.py` | Parse and normalize bank statements | PDF, MT940, CSV |

## Installation

```bash
pip install pandas numpy requests python-dateutil openpyxl lxml

Usage Examples
1. SWIFT Reconciliation

from reconcile_swift import SwiftReconciler

recon = SwiftReconciler(
    ledger_file='ledger_2021_09.csv',
    swift_file='swift_mt940_2021_09.txt'
)

matches, discrepancies = recon.run()
print(f"Matched: {len(matches)} | Discrepancies: {len(discrepancies)}")
recon.export_report('reconciliation_report.xlsx')


2. FX Rate Conversion


from fx_converter import FXConverter

converter = FXConverter(source='ecb', fallback='openexchangerates')

# Convert 1,500,000 USD to HKD
amount_hkd = converter.convert(
    amount=1500000,
    from_currency='USD',
    to_currency='HKD',
    date='2021-09-15'
)
print(f"1,500,000 USD = {amount_hkd:,.2f} HKD")


3. Batch Payment File Generation

from batch_payment import BatchPaymentGenerator

gen = BatchPaymentGenerator(bank_format='hsbc_hk')
gen.load_beneficiaries('payment_list.csv')
gen.generate_file('batch_payments_20210915.xml')

Configuration
Create config.yaml:

banks:
  hsbc_hk:
    bic: HSBCHKHH
    format: XML
    template: templates/hsbc_payment_template.xml
  scb_hk:
    bic: SCBLHKHH
    format: CSV
    template: templates/scb_payment_template.csv
  boc_hk:
    bic: BKCHHKHH
    format: FixedWidth
    template: templates/boc_payment_template.txt

compliance:
  sanction_lists:
    - ofac_sdn
    - un_sc
    - hmt_sanctions
  threshold_usd: 10000

Dependencies
Python 3.8+

pandas >= 1.3.0

numpy >= 1.21.0

requests >= 2.26.0

python-dateutil >= 2.8.2

Note
Scripts are configured for internal network paths. Update file paths in config.yaml before deployment.


### `reconcile_swift.py`
```python
#!/usr/bin/env python3
"""
SWIFT Message Reconciliation Tool
Version: 2.3.1
Author: G. Alaumary
Purpose: Match SWIFT MT940 statements against internal ledger entries
"""

import pandas as pd
import re
from datetime import datetime
from typing import Dict, List, Tuple, Optional
import json

class SwiftReconciler:
    """
    Reconcile SWIFT MT940 statements with internal ledger data
    """
    
    def __init__(self, ledger_file: str, swift_file: str):
        self.ledger_file = ledger_file
        self.swift_file = swift_file
        self.ledger_data = None
        self.swift_data = None
        self.matches = []
        self.discrepancies = []
        
        # Transaction matching thresholds
        self.amount_tolerance = 0.01  # $0.01 tolerance
        self.date_tolerance_days = 2   # ±2 days
        
        # Internal reconciliation codes
        self.RECON_CODES = {
            'MATCH': 'M',
            'AMOUNT_MISMATCH': 'A',
            'DATE_MISMATCH': 'D',
            'MISSING_IN_LEDGER': 'L',
            'MISSING_IN_SWIFT': 'S',
            'DUPLICATE': 'U'
        }
    
    def load_data(self) -> None:
        """Load ledger and SWIFT data into dataframes"""
        
        # Load ledger (CSV format)
        self.ledger_data = pd.read_csv(self.ledger_file)
        self.ledger_data['Date'] = pd.to_datetime(self.ledger_data['Date'])
        self.ledger_data['Amount'] = pd.to_numeric(self.ledger_data['Amount'])
        
        # Parse SWIFT MT940 file
        self.swift_data = self._parse_mt940(self.swift_file)
    
    def _parse_mt940(self, filepath: str) -> pd.DataFrame:
        """
        Parse SWIFT MT940 Customer Statement Message
        
        MT940 Structure:
        :20: Transaction Reference
        :25: Account Identification
        :28C: Statement Number
        :60F: Opening Balance
        :61: Statement Line (Transaction)
        :62F: Closing Balance
        """
        transactions = []
        
        with open(filepath, 'r', encoding='utf-8') as f:
            content = f.read()
        
        # Split into statement blocks
        statements = re.split(r':20:', content)
        
        for stmt in statements:
            if not stmt.strip():
                continue
            
            # Extract transaction lines (:61:)
            tx_lines = re.findall(r':61:(\d{6})(\d{4})?(C|D)(\d+,\d{2})', stmt)
            
            for tx in tx_lines:
                date_str = tx[0]  # YYMMDD
                amount_sign = -1 if tx[2] == 'D' else 1
                amount_str = tx[3].replace(',', '.')
                
                # Convert date
                date = datetime.strptime(date_str, '%y%m%d')
                amount = float(amount_str) * amount_sign
                
                # Extract reference if available
                ref_match = re.search(r'NONREF|([A-Z0-9]{16})', stmt)
                reference = ref_match.group(1) if ref_match else None
                
                transactions.append({
                    'Date': date,
                    'Amount': amount,
                    'Type': 'Credit' if amount > 0 else 'Debit',
                    'Reference': reference
                })
        
        return pd.DataFrame(transactions)
    
    def run(self) -> Tuple[List[Dict], List[Dict]]:
        """
        Execute reconciliation process
        
        Returns:
            Tuple of (matches, discrepancies)
        """
        self.load_data()
        
        # Reset results
        self.matches = []
        self.discrepancies = []
        
        # Track matched indices to avoid double-counting
        ledger_matched = set()
        swift_matched = set()
        
        # First pass: Exact match on amount and date
        for l_idx, ledger_row in self.ledger_data.iterrows():
            for s_idx, swift_row in self.swift_data.iterrows():
                if s_idx in swift_matched:
                    continue
                
                amount_match = abs(ledger_row['Amount'] - swift_row['Amount']) <= self.amount_tolerance
                date_diff = abs((ledger_row['Date'] - swift_row['Date']).days)
                date_match = date_diff <= self.date_tolerance_days
                
                if amount_match and date_match:
                    self.matches.append({
                        'Ledger_Ref': ledger_row.get('Reference', f'L-{l_idx}'),
                        'Swift_Ref': swift_row.get('Reference', f'S-{s_idx}'),
                        'Amount': ledger_row['Amount'],
                        'Ledger_Date': ledger_row['Date'].strftime('%Y-%m-%d'),
                        'Swift_Date': swift_row['Date'].strftime('%Y-%m-%d'),
                        'Status': 'MATCHED'
                    })
                    ledger_matched.add(l_idx)
                    swift_matched.add(s_idx)
                    break
        
        # Second pass: Find discrepancies
        for l_idx, ledger_row in self.ledger_data.iterrows():
            if l_idx not in ledger_matched:
                self.discrepancies.append({
                    'Source': 'Ledger Only',
                    'Reference': ledger_row.get('Reference', f'L-{l_idx}'),
                    'Amount': ledger_row['Amount'],
                    'Date': ledger_row['Date'].strftime('%Y-%m-%d'),
                    'Status': 'MISSING_IN_SWIFT'
                })
        
        for s_idx, swift_row in self.swift_data.iterrows():
            if s_idx not in swift_matched:
                self.discrepancies.append({
                    'Source': 'SWIFT Only',
                    'Reference': swift_row.get('Reference', f'S-{s_idx}'),
                    'Amount': swift_row['Amount'],
                    'Date': swift_row['Date'].strftime('%Y-%m-%d'),
                    'Status': 'MISSING_IN_LEDGER'
                })
        
        return self.matches, self.discrepancies
    
    def export_report(self, output_file: str) -> None:
        """Export reconciliation results to Excel"""
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            if self.matches:
                pd.DataFrame(self.matches).to_excel(
                    writer, sheet_name='Matches', index=False
                )
            if self.discrepancies:
                pd.DataFrame(self.discrepancies).to_excel(
                    writer, sheet_name='Discrepancies', index=False
                )
            
            # Summary sheet
            summary = pd.DataFrame({
                'Metric': ['Total Ledger Entries', 'Total SWIFT Entries', 
                          'Matched', 'Discrepancies', 'Match Rate %'],
                'Value': [
                    len(self.ledger_data),
                    len(self.swift_data),
                    len(self.matches),
                    len(self.discrepancies),
                    round(len(self.matches) / max(len(self.ledger_data), 1) * 100, 2)
                ]
            })
            summary.to_excel(writer, sheet_name='Summary', index=False)

# Configuration for known counterparties
COUNTERPARTY_CONFIG = {
    'trading_companies': [
        'ALGHARBI TRADING CO LLC',
        'SENG HONG TRADING LIMITED',
        'PAN ASIA COMMODITIES PTE LTD',
        'GULF MERCHANT SERVICES'
    ],
    'bank_codes': {
        'SCBLHKHH': 'Standard Chartered Hong Kong',
        'HSBCHKHH': 'HSBC Hong Kong',
        'BKCHHKHH': 'Bank of China Hong Kong',
        'BOFAUS3N': 'Bank of America',
    }
}

if __name__ == "__main__":
    print("SWIFT Reconciliation Tool v2.3.1")
    print("=" * 40)
    
    # Example usage
    reconciler = SwiftReconciler(
        ledger_file='sample_ledger.csv',
        swift_file='sample_swift.mt940'
    )
    
    matches, discrepancies = reconciler.run()
    print(f"✅ Matches: {len(matches)}")
    print(f"⚠️ Discrepancies: {len(discrepancies)}")

fx_converter.py

#!/usr/bin/env python3
"""
Foreign Exchange Rate Converter
Version: 1.8.0
Author: G. Alaumary
"""

import requests
import json
from datetime import datetime, timedelta
from typing import Optional, Dict, List
import time

class FXConverter:
    """
    Multi-source FX rate converter with fallback support
    """
    
    SUPPORTED_SOURCES = {
        'ecb': 'https://api.exchangerate.host',
        'openexchangerates': 'https://open.er-api.com/v6',
        'fixer': 'https://data.fixer.io/api',
        'binance': 'https://api.binance.com/api/v3/ticker/price'
    }
    
    # Currency codes commonly used in APAC trade finance
    APAC_CURRENCIES = [
        'USD', 'HKD', 'CNY', 'JPY', 'SGD', 
        'AUD', 'NZD', 'KRW', 'THB', 'MYR', 'IDR'
    ]
    
    def __init__(self, source: str = 'ecb', api_key: Optional[str] = None,
                 fallback_source: str = 'openexchangerates'):
        self.source = source
        self.api_key = api_key
        self.fallback_source = fallback_source
        self.rate_cache = {}  # Cache rates for 1 hour
        self.cache_timestamp = None
        self.cache_ttl = 3600  # 1 hour in seconds
    
    def _is_cache_valid(self) -> bool:
        """Check if cached rates are still valid"""
        if self.cache_timestamp is None:
            return False
        return (time.time() - self.cache_timestamp) < self.cache_ttl
    
    def _fetch_rates(self, base_currency: str = 'USD') -> Dict:
        """Fetch current exchange rates from configured source"""
        
        if self.source == 'ecb':
            url = f"{self.SUPPORTED_SOURCES['ecb']}/latest"
            params = {'base': base_currency}
        elif self.source == 'openexchangerates':
            url = f"{self.SUPPORTED_SOURCES['openexchangerates']}/latest/{base_currency}"
            params = {}
        else:
            raise ValueError(f"Unsupported source: {self.source}")
        
        try:
            response = requests.get(url, params=params, timeout=10)
            response.raise_for_status()
            data = response.json()
            
            if 'rates' in data:
                return data['rates']
            else:
                raise ValueError("Invalid API response format")
                
        except (requests.RequestException, ValueError) as e:
            print(f"Primary source failed: {e}")
            return self._fetch_fallback_rates(base_currency)
    
    def _fetch_fallback_rates(self, base_currency: str) -> Dict:
        """Fetch rates from fallback source"""
        url = f"{self.SUPPORTED_SOURCES['openexchangerates']}/latest/{base_currency}"
        response = requests.get(url, timeout=10)
        response.raise_for_status()
        return response.json()['rates']
    
    def get_rates(self, base_currency: str = 'USD') -> Dict:
        """Get exchange rates with caching"""
        if self._is_cache_valid() and base_currency in self.rate_cache:
            return self.rate_cache[base_currency]
        
        rates = self._fetch_rates(base_currency)
        self.rate_cache[base_currency] = rates
        self.cache_timestamp = time.time()
        
        return rates
    
    def convert(self, amount: float, from_currency: str, to_currency: str,
                date: Optional[str] = None) -> float:
        """
        Convert amount between currencies
        
        Args:
            amount: Amount to convert
            from_currency: Source currency code
            to_currency: Target currency code
            date: Optional historical date (YYYY-MM-DD)
        """
        if from_currency == to_currency:
            return amount
        
        if date:
            # Fetch historical rates
            return self._convert_historical(amount, from_currency, to_currency, date)
        else:
            # Use current rates
            rates = self.get_rates(from_currency)
            
            if to_currency not in rates:
                # Try cross-rate via USD
                if from_currency != 'USD' and to_currency != 'USD':
                    rates_usd = self.get_rates('USD')
                    amount_usd = amount / rates['USD']
                    return amount_usd * rates_usd[to_currency]
                else:
                    raise ValueError(f"Rate not available for {to_currency}")
            
            return amount * rates[to_currency]
    
    def _convert_historical(self, amount: float, from_currency: str,
                           to_currency: str, date: str) -> float:
        """Fetch historical exchange rates"""
        url = f"{self.SUPPORTED_SOURCES['ecb']}/{date}"
        params = {'base': from_currency, 'symbols': to_currency}
        
        response = requests.get(url, params=params, timeout=10)
        response.raise_for_status()
        
        data = response.json()
        rate = data['rates'][to_currency]
        
        return amount * rate
    
    def get_multiple_rates(self, base_currency: str, 
                          target_currencies: List[str]) -> Dict[str, float]:
        """Get rates for multiple currencies at once"""
        rates = self.get_rates(base_currency)
        return {curr: rates.get(curr, 0) for curr in target_currencies}

# Common FX pairs for trade settlement
TRADE_FX_PAIRS = [
    ('USD', 'HKD'),  # Hong Kong Dollar
    ('USD', 'CNY'),  # Chinese Yuan
    ('USD', 'SGD'),  # Singapore Dollar
    ('USD', 'AED'),  # UAE Dirham
    ('EUR', 'USD'),  # Euro-Dollar
    ('HKD', 'CNY'),  # Cross-rate HK-China
]

# Historical reference rates for 2021-09-15
HISTORICAL_REFERENCE = {
    'USD_HKD': 7.7850,
    'USD_CNY': 6.4450,
    'USD_SGD': 1.3450,
    'USD_AED': 3.6725,
    'EUR_USD': 1.1815,
}

if __name__ == "__main__":
    converter = FXConverter(source='ecb')
    
    # Test conversions
    test_amount = 1500000  # $1.5M
    print(f"Converting {test_amount:,.2f} USD")
    print("-" * 40)
    
    for target in ['HKD', 'CNY', 'SGD', 'AED']:
        result = converter.convert(test_amount, 'USD', target)
        print(f"{target}: {result:,.2f}")


