#!/usr/bin/env python3
"""
Microsoft Graph API Term Store Client

This script authenticates to Microsoft 365 using a service principal
and retrieves term store groups using the Graph API.
"""

import os
import sys
import json
import logging
from typing import Dict, List, Optional
import requests
import msal
from dotenv import load_dotenv


class TermStoreClient:
    """Client for accessing Microsoft Graph Term Store API."""
    
    def __init__(self, log_level: str = "INFO"):
        """Initialize the Term Store client."""
        # Setup logging
        logging.basicConfig(
            level=getattr(logging, log_level.upper()),
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger(__name__)
        
        # Load environment variables
        load_dotenv()
        
        # Get credentials from environment
        self.tenant_id = os.getenv('TENANT_ID')
        self.client_id = os.getenv('APP_ID')
        self.client_secret = os.getenv('APP_SECRET')
        
        # Validate credentials
        self._validate_credentials()
        
        # Microsoft Graph configuration
        self.authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        self.scope = ["https://graph.microsoft.com/.default"]
        self.graph_endpoint = "https://graph.microsoft.com/beta"
        
        # Initialize MSAL client
        self.app = msal.ConfidentialClientApplication(
            client_id=self.client_id,
            client_credential=self.client_secret,
            authority=self.authority
        )
        
        self.access_token = None
    
    def _validate_credentials(self) -> None:
        """Validate that all required credentials are present."""
        missing_creds = []
        
        if not self.tenant_id:
            missing_creds.append('TENANT_ID')
        if not self.client_id:
            missing_creds.append('APP_ID')
        if not self.client_secret:
            missing_creds.append('APP_SECRET')
        
        if missing_creds:
            raise ValueError(f"Missing required environment variables: {', '.join(missing_creds)}")
        
        self.logger.info("All required credentials found in environment")
    
    def authenticate(self) -> bool:
        """Authenticate with Microsoft Graph using client credentials flow."""
        try:
            self.logger.info("Attempting to authenticate with Microsoft Graph...")
            
            # Acquire token using client credentials flow
            result = self.app.acquire_token_silent(self.scope, account=None)
            
            if not result:
                self.logger.info("No cached token found, acquiring new token...")
                result = self.app.acquire_token_for_client(scopes=self.scope)
            
            if "access_token" in result:
                self.access_token = result["access_token"]
                self.logger.info("Successfully authenticated with Microsoft Graph")
                return True
            else:
                error_msg = result.get("error_description", result.get("error", "Unknown error"))
                self.logger.error(f"Authentication failed: {error_msg}")
                return False
                
        except Exception as e:
            self.logger.error(f"Authentication error: {str(e)}")
            return False
    
    def _make_graph_request(self, endpoint: str) -> Optional[Dict]:
        """Make a request to Microsoft Graph API."""
        if not self.access_token:
            self.logger.error("No access token available. Please authenticate first.")
            return None
        
        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Content-Type': 'application/json'
        }
        
        url = f"{self.graph_endpoint}/{endpoint}"
        
        try:
            self.logger.info(f"Making request to: {url}")
            response = requests.get(url, headers=headers)
            
            if response.status_code == 200:
                return response.json()
            elif response.status_code == 401:
                self.logger.error("Authentication token expired or invalid")
                return None
            elif response.status_code == 403:
                self.logger.error("Insufficient permissions to access term store")
                return None
            else:
                self.logger.error(f"API request failed with status {response.status_code}: {response.text}")
                return None
                
        except requests.exceptions.RequestException as e:
            self.logger.error(f"Request error: {str(e)}")
            return None
    
    def get_termstore_groups(self) -> Optional[List[Dict]]:
        """Retrieve term store groups from Microsoft Graph."""
        self.logger.info("Retrieving term store groups...")
        
        result = self._make_graph_request("termStore/groups")
        
        if result and "value" in result:
            groups = result["value"]
            self.logger.info(f"Successfully retrieved {len(groups)} term store groups")
            return groups
        else:
            self.logger.error("Failed to retrieve term store groups")
            return None
    
    def display_groups(self, groups: List[Dict]) -> None:
        """Display term store groups in a formatted way."""
        if not groups:
            print("No term store groups found.")
            return
        
        print(f"\n{'='*60}")
        print(f"TERM STORE GROUPS ({len(groups)} found)")
        print(f"{'='*60}")
        
        for i, group in enumerate(groups, 1):
            print(f"\n{i}. Group Details:")
            print(f"   ID: {group.get('id', 'N/A')}")
            print(f"   Display Name: {group.get('displayName', 'N/A')}")
            print(f"   Description: {group.get('description', 'N/A')}")
            print(f"   Scope: {group.get('scope', 'N/A')}")
            print(f"   Created: {group.get('createdDateTime', 'N/A')}")
            print(f"   {'-'*50}")
    
    def run(self) -> bool:
        """Main execution method."""
        print("Microsoft Graph Term Store Client")
        print("=" * 40)
        
        # Authenticate
        if not self.authenticate():
            print("❌ Authentication failed. Please check your credentials.")
            return False
        
        print("✅ Authentication successful")
        
        # Get term store groups
        groups = self.get_termstore_groups()
        
        if groups is None:
            print("❌ Failed to retrieve term store groups")
            return False
        
        # Display results
        self.display_groups(groups)
        
        # Also save to JSON file for reference
        try:
            with open('termstore_groups.json', 'w', encoding='utf-8') as f:
                json.dump(groups, f, indent=2, ensure_ascii=False)
            print(f"\n💾 Results saved to 'termstore_groups.json'")
        except Exception as e:
            self.logger.warning(f"Could not save results to file: {str(e)}")
        
        return True


def main():
    """Main entry point."""
    try:
        # Check if verbose logging is requested
        log_level = "DEBUG" if "--verbose" in sys.argv else "INFO"
        
        # Create and run client
        client = TermStoreClient(log_level=log_level)
        success = client.run()
        
        sys.exit(0 if success else 1)
        
    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ Unexpected error: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()
