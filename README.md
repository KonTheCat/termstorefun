# Microsoft Graph Term Store Client

A comprehensive Python toolkit for working with Microsoft 365 Term Store via the Graph API. Includes scripts for reading term store data and demonstration scripts for creating and managing sample term store items.

## Features

- ✅ Service Principal authentication using MSAL
- ✅ Microsoft Graph API integration
- ✅ Term Store groups retrieval
- ✅ **NEW**: Create sample term store items (groups, sets, terms)
- ✅ **NEW**: Clean up demonstration items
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
- **TermStore.Read.All** (Application permission) - for reading term store data
- **TermStore.ReadWrite.All** (Application permission) - for creating/deleting demo items

**Note**: The demo scripts (`demo_create.py` and `demo_cleanup.py`) require write permissions.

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

### 1. Read Term Store Groups
```bash
python termstore_client.py
```

### 2. Create Demo Items
```bash
python demo_create.py
```

### 3. Clean Up Demo Items
```bash
python demo_cleanup.py
```

### Verbose Logging (available for all scripts)
```bash
python termstore_client.py --verbose
python demo_create.py --verbose
python demo_cleanup.py --verbose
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

## Scripts Overview

### `termstore_client.py`
The original script that retrieves and displays term store groups from your Microsoft 365 tenant.

### `demo_create.py` ⭐ NEW
Creates sample term store items for demonstration purposes:
- Creates a demo group named "Demo Group - Test"
- Creates a demo term set named "Demo Term Set"
- Creates 3 sample terms within the term set
- Saves created item IDs to `demo_created_items.json` for cleanup

### `demo_cleanup.py` ⭐ NEW
Removes the demo items created by `demo_create.py`:
- Reads item IDs from `demo_created_items.json`
- Deletes terms, term set, and group in proper order
- Confirms deletion with user before proceeding
- Removes the tracking file after successful cleanup

## Error Handling

The scripts handle various error scenarios:

- **Missing credentials**: Validates all required environment variables
- **Authentication failures**: Clear error messages for auth issues
- **API errors**: Handles HTTP status codes (401, 403, etc.)
- **Network issues**: Graceful handling of connection problems
- **Permission issues**: Specific messaging for insufficient permissions

## API Endpoints Used

### Read Operations (termstore_client.py)
```
GET https://graph.microsoft.com/beta/termStore/groups
```

### Create Operations (demo_create.py)
```
POST https://graph.microsoft.com/beta/termStore/groups
POST https://graph.microsoft.com/beta/termStore/sets
POST https://graph.microsoft.com/beta/termStore/sets/{setId}/children
```

### Delete Operations (demo_cleanup.py)
```
DELETE https://graph.microsoft.com/beta/termStore/groups/{groupId}
DELETE https://graph.microsoft.com/beta/termStore/sets/{setId}
DELETE https://graph.microsoft.com/beta/termStore/sets/{setId}/terms/{termId}
```

## File Structure

```
termStoreFun/
├── .env                      # Environment variables (credentials)
├── requirements.txt          # Python dependencies
├── termstore_client.py       # Main retrieval script
├── demo_create.py           # Demo creation script ⭐ NEW
├── demo_cleanup.py          # Demo cleanup script ⭐ NEW
├── instructions.txt         # API endpoint reference
├── README.md               # This file
├── termstore_groups.json   # Output from termstore_client.py
└── demo_created_items.json # Tracking file for demo items (created by demo_create.py)
```

## Troubleshooting

### Authentication Issues
- Verify your `TENANT_ID`, `APP_ID`, and `APP_SECRET` are correct
- Ensure your Azure AD app has the required permissions
- Check that permissions are granted admin consent

### Permission Issues
- Verify the app registration has `TermStore.Read.All` application permission (for reading)
- Verify the app registration has `TermStore.ReadWrite.All` application permission (for demo scripts)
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
