# QuickBooks Online Excel Integration

This Python script integrates with QuickBooks Online API to create customers and estimates from Excel data.

## Setup

1. Install Python dependencies:
```bash
pip install -r requirements.txt
```

2. Copy `.env.example` to `.env` and fill in your QuickBooks API credentials:
   - `QB_CLIENT_ID`: Your QuickBooks Client ID
   - `QB_CLIENT_SECRET`: Your QuickBooks Client Secret
   - `QB_REDIRECT_URI`: OAuth redirect URI (default: http://localhost:8080/callback)
   - `QB_ENVIRONMENT`: Either "sandbox" or "production"
   - `QB_REALM_ID`: Your QuickBooks company ID (found after first OAuth connection)

## OAuth Authentication

1. Run the script for the first time:
```bash
python quickbooks_integration.py
```

2. The script will generate an authorization URL. Open it in your browser.

3. Authorize the application and copy the authorization code from the redirect URL.

4. Paste the authorization code when prompted.

5. The script will save your access token and refresh token for future use.

## Usage

### From Command Line

```bash
python quickbooks_integration.py
```

### From Excel (VBA)

Add the VBA macro code from `excel_macro.vba` to your Excel workbook and assign it to a button or shortcut.

## Excel File Requirements

The script expects an Excel file named `Current Quoting Tool.xlsm` with a sheet named "ESTIMATE FORM" containing:

- B4: Customer name (First/Middle/Last)
- B5: Street address
- B6: Phone number
- B7: Email address
- B8: Estimate date
- B13-B[n]: Room descriptions (optional, stops at first empty cell)
- J29: First product rate
- K13-K[n]: Room amounts (corresponding to B13-B[n])
- L27: Materials rate

## Features

- Creates new QuickBooks customers from Excel data
- Generates estimates with multiple line items
- Automatically sends estimates
- Handles duplicate customer detection
- Comprehensive error handling

