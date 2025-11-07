"""
QuickBooks Online API Integration with Excel
Creates customers and estimates from Excel data
"""

import os
import json
import math
import urllib.parse
from datetime import datetime, timedelta
from typing import Dict, Optional, Tuple, List
import requests
from openpyxl import load_workbook
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# QuickBooks API Configuration
QB_CLIENT_ID = os.getenv('QB_CLIENT_ID', 'ABZO9v640sgGZhxDCBZ4okIfryoQ9sPGLgtwrDtwiDKd96dh9h')
QB_CLIENT_SECRET = os.getenv('QB_CLIENT_SECRET', 'tk6f4ao5BXoHB3Xp08JWx2V5p4gFe8XXbh2nwQcN')
QB_REDIRECT_URI = os.getenv('QB_REDIRECT_URI', 'http://localhost:8080/callback')
QB_ENVIRONMENT = os.getenv('QB_ENVIRONMENT', 'sandbox')
QB_REALM_ID = os.getenv('QB_REALM_ID', '9341455427767229')

# API Base URLs
QB_API_BASE = {
    'sandbox': 'https://sandbox-quickbooks.api.intuit.com',
    'production': 'https://quickbooks.api.intuit.com'
}

QB_AUTH_BASE = {
    'sandbox': 'https://appcenter.intuit.com/connect/oauth2',
    'production': 'https://appcenter.intuit.com/connect/oauth2'
}

TOKEN_FILE = 'qb_tokens.json'


class QuickBooksAPI:
    """Handles QuickBooks Online API interactions"""
    
    def __init__(self):
        self.base_url = QB_API_BASE.get(QB_ENVIRONMENT, QB_API_BASE['sandbox'])
        self.auth_base = QB_AUTH_BASE.get(QB_ENVIRONMENT, QB_AUTH_BASE['sandbox'])
        self.access_token = None
        self.refresh_token = None
        self.realm_id = QB_REALM_ID
        self.load_tokens()
    
    def load_tokens(self):
        """Load stored OAuth tokens from file"""
        if os.path.exists(TOKEN_FILE):
            try:
                with open(TOKEN_FILE, 'r') as f:
                    tokens = json.load(f)
                    self.access_token = tokens.get('access_token')
                    self.refresh_token = tokens.get('refresh_token')
                    self.realm_id = tokens.get('realm_id', QB_REALM_ID)
            except Exception as e:
                print(f"Error loading tokens: {e}")
    
    def save_tokens(self):
        """Save OAuth tokens to file"""
        tokens = {
            'access_token': self.access_token,
            'refresh_token': self.refresh_token,
            'realm_id': self.realm_id
        }
        with open(TOKEN_FILE, 'w') as f:
            json.dump(tokens, f)
    
    def get_authorization_url(self) -> str:
        """Generate OAuth 2.0 authorization URL"""
        scopes = 'com.intuit.quickbooks.accounting'
        auth_url = (
            f"{self.auth_base}/authorize?"
            f"client_id={QB_CLIENT_ID}&"
            f"response_type=code&"
            f"scope={scopes}&"
            f"redirect_uri={QB_REDIRECT_URI}&"
            f"state=random_state"
        )
        return auth_url
    
    def exchange_code_for_tokens(self, auth_code: str) -> bool:
        """Exchange authorization code for access and refresh tokens"""
        token_url = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"

        headers = {
            'Accept': 'application/json',
            'Content-Type': 'application/x-www-form-urlencoded'
        }
        
        data = {
            'grant_type': 'authorization_code',
            'code': auth_code,
            'redirect_uri': QB_REDIRECT_URI
        }
        
        try:
            response = requests.post(
                token_url,
                headers=headers,
                auth=(QB_CLIENT_ID, QB_CLIENT_SECRET),
                data=data
            )
            
            if response.status_code == 200:
                token_data = response.json()
                self.access_token = token_data.get('access_token')
                self.refresh_token = token_data.get('refresh_token')
                self.realm_id = token_data.get('realm_id', self.realm_id)
                self.save_tokens()
                return True
            else:
                print(f"Error exchanging code: {response.status_code} - {response.text}")
                return False
        except Exception as e:
            print(f"Exception during token exchange: {e}")
            return False
    
    def refresh_access_token(self) -> bool:
        """Refresh access token using refresh token"""
        if not self.refresh_token:
            return False
        
        token_url = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"

        
        headers = {
            'Accept': 'application/json',
            'Content-Type': 'application/x-www-form-urlencoded'
        }
        
        data = {
            'grant_type': 'refresh_token',
            'refresh_token': self.refresh_token
        }
        
        try:
            response = requests.post(
                token_url,
                headers=headers,
                auth=(QB_CLIENT_ID, QB_CLIENT_SECRET),
                data=data
            )
            
            if response.status_code == 200:
                token_data = response.json()
                self.access_token = token_data.get('access_token')
                self.refresh_token = token_data.get('refresh_token', self.refresh_token)
                self.save_tokens()
                return True
            else:
                print(f"Error refreshing token: {response.status_code} - {response.text}")
                return False
        except Exception as e:
            print(f"Exception during token refresh: {e}")
            return False
    
    def ensure_authenticated(self) -> bool:
        """Ensure we have a valid access token"""
        if not self.access_token:
            return False
        
        # Try to make a test API call to check if token is valid
        # If it fails, try to refresh
        test_url = f"{self.base_url}/v3/company/{self.realm_id}/query"
        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Accept': 'application/json'
        }
        
        try:
            response = requests.get(
                test_url,
                headers=headers,
                params={'query': 'SELECT COUNT(*) FROM Customer MAXRESULTS 1'}
            )
            
            if response.status_code == 401:
                # Token expired, try to refresh
                print("Access token expired, attempting to refresh...")
                return self.refresh_access_token()
            
            return response.status_code == 200
        except Exception as e:
            print(f"Error checking authentication: {e}")
            return False
    
    def authenticate(self):
        """Complete OAuth authentication flow"""
        if self.ensure_authenticated():
            print("Already authenticated with valid token.")
            return True
        
        print("\n=== QuickBooks OAuth Authentication ===")
        auth_url = self.get_authorization_url()
        print(f"\nPlease open this URL in your browser:\n{auth_url}\n")
        print("After authorizing, you will be redirected to a URL.")
        print("Copy the 'code' parameter from that URL.\n")
        
        auth_code = input("Enter the authorization code: ").strip()
        
        if self.exchange_code_for_tokens(auth_code):
            print("Authentication successful!")
            return True
        else:
            print("Authentication failed!")
            return False
    
    def _make_request(self, method: str, endpoint: str, data: Optional[Dict] = None, params: Optional[Dict] = None) -> Optional[Dict]:
        """Make API request with error handling"""
        if not self.access_token or not self.realm_id:
            raise Exception("Not authenticated. Please run authenticate() first.")
        
        url = f"{self.base_url}/v3/company/{self.realm_id}/{endpoint}"
        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Accept': 'application/json',
            'Content-Type': 'application/json'
        }
        
        # Add minorversion if not already in params
        if params is None:
            params = {}
        if 'minorversion' not in params:
            params['minorversion'] = '65'
        
        try:
            if method.upper() == 'GET':
                response = requests.get(url, headers=headers, params=params)
            elif method.upper() == 'POST':
                response = requests.post(url, headers=headers, json=data, params=params)
            else:
                raise ValueError(f"Unsupported HTTP method: {method}")
            
            if response.status_code == 401:
                # Try to refresh token and retry once
                if self.refresh_access_token():
                    headers['Authorization'] = f'Bearer {self.access_token}'
                    if method.upper() == 'GET':
                        response = requests.get(url, headers=headers, params=params)
                    else:
                        response = requests.post(url, headers=headers, json=data, params=params)
            
            if response.status_code >= 200 and response.status_code < 300:
                return response.json()
            else:
                error_msg = f"API Error {response.status_code}: {response.text}"
                print(error_msg)
                raise Exception(error_msg)
                
        except requests.exceptions.RequestException as e:
            raise Exception(f"Request failed: {e}")
    
    def find_customer_by_email(self, email: str) -> Optional[Dict]:
        """Check if customer exists by email"""
        if not email:
            return None
        query = f"SELECT * FROM Customer WHERE PrimaryEmailAddr = '{email}' MAXRESULTS 1"
        try:
            encoded_query = urllib.parse.quote(query)
            result = self._make_request('GET', f'query?query={encoded_query}')
            if result and 'QueryResponse' in result:
                customers = result['QueryResponse'].get('Customer', [])
                if customers:
                    return customers[0]
            return None
        except Exception as e:
            print(f"Error checking for existing customer: {e}")
            return None
    
    def find_payment_term(self, term_name: str = 'Due on receipt') -> Optional[Dict]:
        """Find payment term by name"""
        query = f"SELECT * FROM Term WHERE Name = '{term_name}' MAXRESULTS 1"
        try:
            encoded_query = urllib.parse.quote(query)
            result = self._make_request('GET', f'query?query={encoded_query}')
            if result and 'QueryResponse' in result:
                terms = result['QueryResponse'].get('Term', [])
                if terms:
                    return terms[0]
            return None
        except Exception as e:
            print(f"Warning: Could not find payment term: {e}")
            return None
    
    def create_customer(self, customer_data: Dict) -> Dict:
        """Create a new customer in QuickBooks"""
        # Check for duplicate by email
        email = customer_data.get('PrimaryEmailAddr', {}).get('Address', '')
        if email:
            existing = self.find_customer_by_email(email)
            if existing:
                raise Exception(f"Customer with email '{email}' already exists (ID: {existing.get('Id')})")
        
        result = self._make_request('POST', 'customer', customer_data)
        if result and 'Customer' in result:
            return result['Customer']
        else:
            raise Exception("Failed to create customer")
    
    def get_item_by_name(self, item_name: str) -> Optional[Dict]:
        """Find item by name"""
        query = f"SELECT * FROM Item WHERE Name = '{item_name}' MAXRESULTS 1"
        try:
            encoded_query = urllib.parse.quote(query)
            result = self._make_request('GET', f'query?query={encoded_query}')
            if result and 'QueryResponse' in result:
                items = result['QueryResponse'].get('Item', [])
                if items:
                    return items[0]
            return None
        except Exception as e:
            print(f"Warning: Could not find item: {e}")
            return None

    def find_tax_code(self, names: List[str]) -> Optional[Dict]:
        """Find TaxCode by one of the provided names and return the first match"""
        for n in names:
            q = f"SELECT * FROM TaxCode WHERE Name = '{n}' MAXRESULTS 1"
            try:
                encoded = urllib.parse.quote(q)
                res = self._make_request('GET', f'query?query={encoded}')
                if res and 'QueryResponse' in res:
                    tcs = res['QueryResponse'].get('TaxCode', [])
                    if tcs:
                        return tcs[0]
            except Exception:
                continue
        return None
    
    def create_estimate(self, estimate_data: Dict) -> Dict:
        """Create a new estimate in QuickBooks"""
        result = self._make_request('POST', 'estimate', estimate_data)
        if result and 'Estimate' in result:
            return result['Estimate']
        else:
            raise Exception("Failed to create estimate")
    
    def send_estimate(self, estimate_id: str, email: str = None) -> bool:
        """Send estimate via email"""
        endpoint = f'estimate/{estimate_id}/send'
        send_data = {}
        if email:
            send_data = {
                'DeliveryInfo': {
                    'DeliveryType': 'Email',
                    'DeliveryAddress': email
                }
            }
        try:
            result = self._make_request('POST', endpoint, send_data)
            return result is not None
        except Exception as e:
            print(f"Error sending estimate: {e}")
            return False


class ExcelReader:
    """Reads data from Excel file"""
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.workbook = None
        self.sheet = None
    
    def load(self):
        """Load Excel workbook and ESTIMATE FORM sheet"""
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"Excel file not found: {self.file_path}")
        
        self.workbook = load_workbook(self.file_path, data_only=True)
        
        if 'ESTIMATE FORM' not in self.workbook.sheetnames:
            raise ValueError("Sheet 'ESTIMATE FORM' not found in Excel file")
        
        self.sheet = self.workbook['ESTIMATE FORM']
    
    def get_cell_value(self, cell_ref: str) -> Optional[str]:
        """Get cell value by reference (e.g., 'B4')"""
        if not self.sheet:
            self.load()
        
        try:
            cell = self.sheet[cell_ref]
            value = cell.value
            
            if value is None:
                return None
            
            # Handle date objects
            if isinstance(value, datetime):
                return value.strftime('%Y-%m-%d')
            
            return str(value).strip() if value else None
        except Exception as e:
            raise ValueError(f"Error reading cell {cell_ref}: {e}")
    
    def get_room_data(self) -> List[Tuple[str, str]]:
        """Get room descriptions and amounts starting from B13"""
        rooms = []
        row = 13
        
        while True:
            desc_cell = f'B{row}'
            amount_cell = f'K{row}'
            
            desc = self.get_cell_value(desc_cell)
            amount = self.get_cell_value(amount_cell)
            
            if not desc or desc == 'None' or desc == '':
                break
            
            amount_str = amount if amount and amount != 'None' else '$0'
            rooms.append((desc, amount_str))
            row += 1
        
        return rooms
    
    def parse_name(self, full_name: str) -> Tuple[str, str, str]:
        """Parse full name into first, middle, last"""
        parts = full_name.strip().split()
        
        if len(parts) == 1:
            return (parts[0], '', '')
        elif len(parts) == 2:
            return (parts[0], '', parts[1])
        elif len(parts) >= 3:
            return (parts[0], ' '.join(parts[1:-1]), parts[-1])
        
        return ('', '', '')


def build_customer_data(excel_reader: ExcelReader, qb_api: QuickBooksAPI) -> Dict:
    """Build customer data dictionary from Excel"""
    name_str = excel_reader.get_cell_value('B4')
    if not name_str:
        raise ValueError("Customer name (B4) is required")
    
    first_name, middle_name, last_name = excel_reader.parse_name(name_str)
    
    street_address = excel_reader.get_cell_value('B5') or ''
    phone = excel_reader.get_cell_value('B6') or ''
    email = excel_reader.get_cell_value('B7') or ''
    
    customer_data = {
        'GivenName': first_name,
        'MiddleName': middle_name,
        'FamilyName': last_name,
        'DisplayName': name_str,
        'BillAddr': {
            'Line1': street_address,
            'City': 'London',
            'CountrySubDivisionCode': 'ON',
            'Country': 'CA'
        },
        'PrimaryPhone': {
            'FreeFormNumber': phone
        },
        'PrimaryEmailAddr': {
            'Address': email
        },
        'PrintOnCheckName': name_str
    }
    
    # Try to find payment term
    payment_term = qb_api.find_payment_term('Due on receipt')
    if payment_term:
        customer_data['SalesTermRef'] = {
            'value': payment_term.get('Id')
        }
    else:
        print("Warning: Payment term 'Due on receipt' not found; skipping SalesTermRef.")
    
    # Default tax code: must reference a valid TaxCode Id; if not found, omit
    tax = qb_api.find_tax_code(['H', 'H (13%)', 'HST ON'])
    if tax and tax.get('Id'):
        customer_data['DefaultTaxCodeRef'] = {
            'value': tax['Id']
        }
    
    # Add customer type custom field (requires custom field to be configured in QuickBooks)
    # If you have a custom field for "Customer Type", you'll need to provide its DefinitionId
    # For now, we'll attempt to add it - you may need to adjust based on your QuickBooks setup
    # customer_data['CustomField'] = [
    #     {
    #         'DefinitionId': '1',  # Replace with your actual custom field DefinitionId
    #         'Name': 'Customer Type',
    #         'Type': 'StringType',
    #         'StringValue': 'home owner'
    #     }
    # ]
    
    return customer_data


def build_estimate_data(excel_reader: ExcelReader, customer_id: str, customer_email: str, qb_api: QuickBooksAPI) -> Dict:
    """Build estimate data dictionary from Excel"""
    estimate_date_str = excel_reader.get_cell_value('B8')
    if not estimate_date_str:
        raise ValueError("Estimate date (B8) is required")
    
    # Parse date and calculate expiration date (1 month later)
    try:
        estimate_date = datetime.strptime(estimate_date_str, '%Y-%m-%d')
    except:
        # Try other date formats
        estimate_date = datetime.now()
    
    expiration_date = estimate_date + timedelta(days=30)
    
    # Get room data
    rooms = excel_reader.get_room_data()
    
    # Build room description
    room_descriptions = []
    for desc, amount in rooms:
        room_descriptions.append(f"-{desc}: ${amount}")
    
    room_desc_text = '\n'.join(room_descriptions)
    description = f"Painting(two coats):\n{room_desc_text}" if room_desc_text else "Painting(two coats):"
    
    # Get rates
    rate1_str = excel_reader.get_cell_value('J29')
    rate1 = float(rate1_str) if rate1_str else 0.0
    
    rate2_str = excel_reader.get_cell_value('L27')
    rate2 = math.ceil(float(rate2_str)) if rate2_str else 0.0
    
    # Find WALL PAINTING item
    wall_painting_item = qb_api.get_item_by_name('WALL PAINTING')
    item_id = wall_painting_item.get('Id') if wall_painting_item else None
    item_name = 'WALL PAINTING'
    
    if not item_id:
        print("Warning: WALL PAINTING item not found. You may need to create it in QuickBooks first.")
    
    # Resolve tax code for line items
    tax = qb_api.find_tax_code(['H', 'H (13%)', 'HST ON'])
    tax_ref = {'value': tax['Id']} if tax and tax.get('Id') else None

    # Helper to build a line with optional tax code ref
    def build_line(amount: float, desc: str) -> Dict:
        line = {
            'DetailType': 'SalesItemLineDetail',
            'Amount': amount,
            'SalesItemLineDetail': {
                'ItemRef': {
                    'value': item_id,
                    'name': item_name
                } if item_id else {
                    'name': item_name
                },
                'UnitPrice': amount,
                'Qty': 1
            },
            'Description': desc
        }
        if tax_ref:
            line['SalesItemLineDetail']['TaxCodeRef'] = tax_ref
        return line

    # Build line items
    line_items = [
        build_line(rate1, description),
        build_line(rate2, 'Materials and paint')
    ]
    
    # Get customer address from Excel
    street_address = excel_reader.get_cell_value('B5') or ''
    
    estimate_data = {
        'CustomerRef': {
            'value': customer_id
        },
        'TxnDate': estimate_date.strftime('%Y-%m-%d'),
        'ExpirationDate': expiration_date.strftime('%Y-%m-%d'),
        'Line': line_items,
        'BillAddr': {
            'Line1': street_address,
            'City': 'London',
            'CountrySubDivisionCode': 'ON',
            'Country': 'CA'
        },
        'GlobalTaxCalculation': 'TaxExcluded'
    }
    
    # Note: CustomField and Tag may need specific configuration in QuickBooks
    # These might need to be adjusted based on your QB setup
    # 
    # For Service field "Interior Painting" and Coverage "5M Liability coverage",
    # you may need to add them as custom fields if your QuickBooks setup requires them.
    # Example structure (requires DefinitionId from your QuickBooks custom fields):
    # estimate_data['CustomField'] = [
    #     {
    #         'DefinitionId': '1',  # Replace with your actual custom field DefinitionId
    #         'Name': 'Service',
    #         'Type': 'StringType',
    #         'StringValue': 'Interior Painting'
    #     },
    #     {
    #         'DefinitionId': '2',  # Replace with your actual custom field DefinitionId
    #         'Name': 'Coverage',
    #         'Type': 'StringType',
    #         'StringValue': '5M Liability coverage'
    #     }
    # ]
    #
    # Tags "MARKETING TYPE: Google Search" and "RESIDENTIAL:HOME OWNER" 
    # may need to be added as custom fields or metadata depending on your QuickBooks setup.
    
    return estimate_data


def main():
    """Main execution function"""
    try:
        # Initialize QuickBooks API
        qb_api = QuickBooksAPI()
        
        # Authenticate if needed
        if not qb_api.ensure_authenticated():
            if not qb_api.authenticate():
                print("Authentication failed. Exiting.")
                return
        
        print("\n=== Reading Excel Data ===")
        excel_file = os.path.join(os.path.dirname(__file__), 'Current Quoting Tool.xlsm')
        
        if not os.path.exists(excel_file):
            raise FileNotFoundError(
                f"Excel file not found: {excel_file}\n"
                f"Please ensure 'Current Quoting Tool.xlsm' is in the same folder as this script."
            )
        
        excel_reader = ExcelReader(excel_file)
        excel_reader.load()
        
        # Validate required cells
        required_cells = ['B4', 'B8']
        for cell_ref in required_cells:
            value = excel_reader.get_cell_value(cell_ref)
            if not value:
                raise ValueError(f"Required cell {cell_ref} is empty. Please fill in the Excel form.")
        
        print("=== Creating Customer ===")
        customer_data = build_customer_data(excel_reader, qb_api)
        customer = qb_api.create_customer(customer_data)
        print(f"Customer created successfully! ID: {customer.get('Id')}")
        
        print("\n=== Creating Estimate ===")
        customer_id = customer.get('Id')
        if not customer_id:
            raise Exception("Customer ID not found after creation")
        
        customer_email = customer_data.get('PrimaryEmailAddr', {}).get('Address', '')
        estimate_data = build_estimate_data(excel_reader, customer_id, customer_email, qb_api)
        estimate = qb_api.create_estimate(estimate_data)
        estimate_id = estimate.get('Id')
        
        if not estimate_id:
            raise Exception("Estimate ID not found after creation")
        
        print(f"Estimate created successfully! ID: {estimate_id}")
        
        print("\n=== Sending Estimate ===")
        if qb_api.send_estimate(estimate_id, customer_email):
            print("Estimate sent successfully!")
        else:
            print("Warning: Estimate created but sending failed.")
        
        print("\n=== Process Complete ===")
        
    except FileNotFoundError as e:
        print(f"\nFile Error: {e}")
        raise
    except ValueError as e:
        print(f"\nValidation Error: {e}")
        raise
    except Exception as e:
        print(f"\nError: {e}")
        import traceback
        traceback.print_exc()
        raise


if __name__ == '__main__':
    main()

