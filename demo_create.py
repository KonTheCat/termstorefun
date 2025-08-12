#!/usr/bin/env python3
"""
Microsoft Graph Term Store Demo - Create Sample Items

This script creates sample term store items including:
- A demo group
- A demo term set within that group
- Sample terms within the term set

This demonstrates the CREATE operations for the Term Store API.
"""

import os
import sys
import json
import logging
import uuid
from typing import Dict, List, Optional
import requests
import msal
from dotenv import load_dotenv


class TermStoreDemo:
    """Demo client for creating Microsoft Graph Term Store items."""
    
    def __init__(self, log_level: str = "INFO"):
        """Initialize the Term Store demo client."""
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
        
        # Demo data configuration
        self.demo_group_name = "Demo Group - Test"
        self.demo_set_name = "Demo Term Set"
        self.demo_terms = [
            "Demo Term 1",
            "Demo Term 2", 
            "Demo Term 3"
        ]
        
        # Store created item IDs for reference
        self.created_items = {
            "group_id": None,
            "set_id": None,
            "term_ids": []
        }
    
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
    
    def _make_graph_request(self, endpoint: str, method: str = "GET", data: Optional[Dict] = None) -> Optional[Dict]:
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
            self.logger.info(f"Making {method} request to: {url}")
            if data:
                self.logger.debug(f"Request data: {json.dumps(data, indent=2)}")
            
            if method.upper() == "GET":
                response = requests.get(url, headers=headers)
            elif method.upper() == "POST":
                response = requests.post(url, headers=headers, json=data)
            elif method.upper() == "DELETE":
                response = requests.delete(url, headers=headers)
            elif method.upper() == "PATCH":
                response = requests.patch(url, headers=headers, json=data)
            else:
                self.logger.error(f"Unsupported HTTP method: {method}")
                return None
            
            self.logger.info(f"Response status: {response.status_code}")
            
            if response.status_code in [200, 201]:
                return response.json() if response.content else {}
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
    
    def create_demo_group(self) -> Optional[str]:
        """Create a demo term store group."""
        print(f"\n📁 Creating demo group: '{self.demo_group_name}'")
        
        group_data = {
            "displayName": self.demo_group_name
        }
        
        result = self._make_graph_request("termStore/groups", method="POST", data=group_data)
        
        if result and "id" in result:
            group_id = result["id"]
            self.created_items["group_id"] = group_id
            print(f"✅ Successfully created group with ID: {group_id}")
            self.logger.info(f"Created group: {self.demo_group_name} (ID: {group_id})")
            return group_id
        else:
            print(f"❌ Failed to create group: {self.demo_group_name}")
            return None
    
    def create_demo_set(self, group_id: str) -> Optional[str]:
        """Create a demo term set within the specified group."""
        print(f"\n📋 Creating demo term set: '{self.demo_set_name}'")
        
        set_data = {
            "parentGroup": {
                "id": group_id
            },
            "localizedNames": [
                {
                    "languageTag": "en-US",
                    "name": self.demo_set_name
                }
            ]
        }
        
        result = self._make_graph_request("termStore/sets", method="POST", data=set_data)
        
        if result and "id" in result:
            set_id = result["id"]
            self.created_items["set_id"] = set_id
            print(f"✅ Successfully created term set with ID: {set_id}")
            self.logger.info(f"Created term set: {self.demo_set_name} (ID: {set_id})")
            return set_id
        else:
            print(f"❌ Failed to create term set: {self.demo_set_name}")
            return None
    
    def create_demo_terms(self, set_id: str) -> List[str]:
        """Create demo terms within the specified term set."""
        print(f"\n🏷️  Creating {len(self.demo_terms)} demo terms...")
        
        created_term_ids = []
        
        for term_name in self.demo_terms:
            print(f"   Creating term: '{term_name}'")
            
            term_data = {
                "labels": [
                    {
                        "languageTag": "en-US",
                        "name": term_name,
                        "isDefault": True
                    }
                ]
            }
            
            result = self._make_graph_request(f"termStore/sets/{set_id}/children", method="POST", data=term_data)
            
            if result and "id" in result:
                term_id = result["id"]
                created_term_ids.append(term_id)
                print(f"   ✅ Created term '{term_name}' with ID: {term_id}")
                self.logger.info(f"Created term: {term_name} (ID: {term_id})")
            else:
                print(f"   ❌ Failed to create term: {term_name}")
        
        self.created_items["term_ids"] = created_term_ids
        print(f"\n✅ Successfully created {len(created_term_ids)} out of {len(self.demo_terms)} terms")
        
        return created_term_ids
    
    def save_created_items(self) -> None:
        """Save the created item IDs to a JSON file for cleanup reference."""
        try:
            with open('demo_created_items.json', 'w', encoding='utf-8') as f:
                json.dump(self.created_items, f, indent=2, ensure_ascii=False)
            print(f"\n💾 Created item IDs saved to 'demo_created_items.json'")
            self.logger.info("Saved created item IDs for cleanup reference")
        except Exception as e:
            self.logger.warning(f"Could not save created items to file: {str(e)}")
    
    def display_summary(self) -> None:
        """Display a summary of created items."""
        print(f"\n{'='*60}")
        print("DEMO CREATION SUMMARY")
        print(f"{'='*60}")
        
        if self.created_items["group_id"]:
            print(f"📁 Group: {self.demo_group_name}")
            print(f"   ID: {self.created_items['group_id']}")
        
        if self.created_items["set_id"]:
            print(f"\n📋 Term Set: {self.demo_set_name}")
            print(f"   ID: {self.created_items['set_id']}")
        
        if self.created_items["term_ids"]:
            print(f"\n🏷️  Terms ({len(self.created_items['term_ids'])}):")
            for i, (term_name, term_id) in enumerate(zip(self.demo_terms, self.created_items["term_ids"]), 1):
                print(f"   {i}. {term_name}")
                print(f"      ID: {term_id}")
        
        print(f"\n{'='*60}")
        print("Use 'demo_cleanup.py' to remove these demo items")
        print(f"{'='*60}")
    
    def run(self) -> bool:
        """Main execution method."""
        print("Microsoft Graph Term Store Demo - CREATE")
        print("=" * 50)
        
        # Authenticate
        if not self.authenticate():
            print("❌ Authentication failed. Please check your credentials.")
            return False
        
        print("✅ Authentication successful")
        
        # Create demo group
        group_id = self.create_demo_group()
        if not group_id:
            print("❌ Failed to create demo group. Aborting.")
            return False
        
        # Create demo term set
        set_id = self.create_demo_set(group_id)
        if not set_id:
            print("❌ Failed to create demo term set. Aborting.")
            return False
        
        # Create demo terms
        term_ids = self.create_demo_terms(set_id)
        
        # Save created items for cleanup
        self.save_created_items()
        
        # Display summary
        self.display_summary()
        
        success = bool(group_id and set_id and term_ids)
        if success:
            print("\n🎉 Demo creation completed successfully!")
        else:
            print("\n⚠️  Demo creation completed with some issues.")
        
        return success


def main():
    """Main entry point."""
    try:
        # Check if verbose logging is requested
        log_level = "DEBUG" if "--verbose" in sys.argv else "INFO"
        
        # Create and run demo
        demo = TermStoreDemo(log_level=log_level)
        success = demo.run()
        
        sys.exit(0 if success else 1)
        
    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ Unexpected error: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()
