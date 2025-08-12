# Microsoft Graph Term Store Client

A Python script that authenticates to Microsoft 365 using the Graph API and retrieves term store groups using a service principal.

## Features

- ✅ Service Principal authentication using MSAL
- ✅ Microsoft Graph API integration
- ✅ Term Store groups retrieval
- ✅ Comprehensive error handling
- ✅ JSON output for further processing
- ✅ Verbose logging option
- ✅ Clean, formatted console output

## Prerequisites

- Python 3.7 or higher
- Microsoft 365 tenant with Term Store
- Azure AD App Registration with appropriate permissions

## Required Permissions

Your Azure AD application needs the following permissions:
- **TermStore.Read.All** (Application permission)

## Setup

1. **Clone or download this repository**

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure environment variables**
   
   Create or update the `.env` file with your Azure AD app credentials:
   ```
   TENANT_ID=your-tenant-id-here
   APP_ID=your-application-id-here
   APP_SECRET=your-client-secret-here
   ```

## Usage

### Basic Usage
```bash
python termstore_client.py
```

### Verbose Logging
```bash
python termstore_client.py --verbose
```

## Output

The script provides:

1. **Console Output**: Formatted display of term store groups with details
2. **JSON File**: `termstore_groups.json` containing the raw API response
3. **Logging**: Detailed logs of the authentication and API call process

### Sample Output
```
Microsoft Graph Term Store Client
========================================
✅ Authentication successful

============================================================
TERM STORE GROUPS (2 found)
============================================================

1. Group Details:
   ID: 85825593-5593-8582-9355-828593558285
   Display Name: myGroup
   Description: My term group
   Scope: global
   Created: 2019-06-21T20:01:37Z
   --------------------------------------------------

2. Group Details:
   ID: 12345678-1234-1234-1234-123456789012
   Display Name: Corporate Terms
   Description: Corporate taxonomy terms
   Scope: global
   Created: 2023-01-15T10:30:00Z
   --------------------------------------------------

💾 Results saved to 'termstore_groups.json'
```

## Error Handling

The script handles various error scenarios:

- **Missing credentials**: Validates all required environment variables
- **Authentication failures**: Clear error messages for auth issues
- **API errors**: Handles HTTP status codes (401, 403, etc.)
- **Network issues**: Graceful handling of connection problems
- **Permission issues**: Specific messaging for insufficient permissions

## API Endpoint

This script calls the Microsoft Graph beta endpoint:
```
GET https://graph.microsoft.com/beta/termStore/groups
```

## File Structure

```
termStoreFun/
├── .env                    # Environment variables (credentials)
├── requirements.txt        # Python dependencies
├── termstore_client.py     # Main script
├── README.md              # This file
└── termstore_groups.json  # Output file (created after running)
```

## Troubleshooting

### Authentication Issues
- Verify your `TENANT_ID`, `APP_ID`, and `APP_SECRET` are correct
- Ensure your Azure AD app has the required permissions
- Check that permissions are granted admin consent

### Permission Issues
- Verify the app registration has `TermStore.Read.All` application permission
- Ensure admin consent has been granted for the permissions
- Check that the service principal has access to the term store

### API Issues
- The script uses the beta endpoint - ensure your tenant supports it
- Check if your tenant has term store configured
- Verify network connectivity to Microsoft Graph

## Development

The script is structured as a class-based client with the following key methods:

- `authenticate()`: Handles MSAL authentication flow
- `get_termstore_groups()`: Calls the Graph API endpoint
- `display_groups()`: Formats and displays results
- `run()`: Main orchestration method

## License

This project is provided as-is for educational and development purposes.
