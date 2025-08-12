#!/usr/bin/env python3
"""
Microsoft Graph Term Store Demo - Cleanup Sample Items

This script removes the sample term store items created by demo_create.py:
- Demo terms
- Demo term set
- Demo group

This demonstrates the DELETE operations for the Term Store API.
"""

import os
import sys
import json
import logging
from typing import Dict, List, Optional
import requests
import msal
from dotenv import load_dotenv


class TermStoreCleanup:
    """Cleanup client for removing Microsoft Graph Term Store demo items."""
    
    def __init__(self, log_level: str = "INFO"):
        """Initialize the Term Store cleanup client."""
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
        
        # Load created items from file
        self.created_items = self._load_created_items()
        
        # Track cleanup results
        self.cleanup_results = {
            "terms_deleted": 0,
            "terms_failed": 0,
            "set_deleted": False,
            "group_deleted": False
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
    
    def _load_created_items(self) -> Optional[Dict]:
        """Load the created item IDs from the JSON file."""
        try:
            with open('demo_created_items.json', 'r', encoding='utf-8') as f:
                items = json.load(f)
            self.logger.info("Successfully loaded created items from demo_created_items.json")
            return items
        except FileNotFoundError:
            print("❌ Could not find 'demo_created_items.json'. Please run 'demo_create.py' first.")
            return None
        except json.JSONDecodeError as e:
            print(f"❌ Error reading 'demo_created_items.json': {str(e)}")
            return None
        except Exception as e:
            print(f"❌ Unexpected error loading created items: {str(e)}")
            return None
    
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
            
            if response.status_code in [200, 201, 204]:
                return response.json() if response.content else {}
            elif response.status_code == 404:
                self.logger.warning("Resource not found (may have been already deleted)")
                return {"status": "not_found"}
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
    
    def delete_demo_terms(self, set_id: str, term_ids: List[str]) -> None:
        """Delete demo terms from the term set."""
        if not term_ids:
            print("🏷️  No terms to delete")
            return
        
        print(f"\n🏷️  Deleting {len(term_ids)} demo terms...")
        
        for i, term_id in enumerate(term_ids, 1):
            print(f"   Deleting term {i}/{len(term_ids)}: {term_id}")
            
            # Note: Terms are deleted via the sets endpoint, not directly
            result = self._make_graph_request(f"termStore/sets/{set_id}/terms/{term_id}", method="DELETE")
            
            if result is not None:
                if result.get("status") == "not_found":
                    print(f"   ⚠️  Term {term_id} not found (may have been already deleted)")
                else:
                    print(f"   ✅ Successfully deleted term: {term_id}")
                self.cleanup_results["terms_deleted"] += 1
                self.logger.info(f"Deleted term: {term_id}")
            else:
                print(f"   ❌ Failed to delete term: {term_id}")
                self.cleanup_results["terms_failed"] += 1
        
        print(f"\n✅ Deleted {self.cleanup_results['terms_deleted']} terms")
        if self.cleanup_results["terms_failed"] > 0:
            print(f"⚠️  Failed to delete {self.cleanup_results['terms_failed']} terms")
    
    def delete_demo_set(self, set_id: str) -> bool:
        """Delete the demo term set."""
        print(f"\n📋 Deleting demo term set: {set_id}")
        
        result = self._make_graph_request(f"termStore/sets/{set_id}", method="DELETE")
        
        if result is not None:
            if result.get("status") == "not_found":
                print(f"⚠️  Term set {set_id} not found (may have been already deleted)")
            else:
                print(f"✅ Successfully deleted term set: {set_id}")
            self.cleanup_results["set_deleted"] = True
            self.logger.info(f"Deleted term set: {set_id}")
            return True
        else:
            print(f"❌ Failed to delete term set: {set_id}")
            return False
    
    def delete_demo_group(self, group_id: str) -> bool:
        """Delete the demo group."""
        print(f"\n📁 Deleting demo group: {group_id}")
        
        result = self._make_graph_request(f"termStore/groups/{group_id}", method="DELETE")
        
        if result is not None:
            if result.get("status") == "not_found":
                print(f"⚠️  Group {group_id} not found (may have been already deleted)")
            else:
                print(f"✅ Successfully deleted group: {group_id}")
            self.cleanup_results["group_deleted"] = True
            self.logger.info(f"Deleted group: {group_id}")
            return True
        else:
            print(f"❌ Failed to delete group: {group_id}")
            return False
    
    def display_items_to_delete(self) -> None:
        """Display the items that will be deleted."""
        print(f"\n{'='*60}")
        print("ITEMS TO DELETE")
        print(f"{'='*60}")
        
        if self.created_items.get("group_id"):
            print(f"📁 Group ID: {self.created_items['group_id']}")
        
        if self.created_items.get("set_id"):
            print(f"📋 Term Set ID: {self.created_items['set_id']}")
        
        if self.created_items.get("term_ids"):
            print(f"🏷️  Terms ({len(self.created_items['term_ids'])}):")
            for i, term_id in enumerate(self.created_items["term_ids"], 1):
                print(f"   {i}. {term_id}")
        
        print(f"{'='*60}")
    
    def display_cleanup_summary(self) -> None:
        """Display a summary of cleanup results."""
        print(f"\n{'='*60}")
        print("CLEANUP SUMMARY")
        print(f"{'='*60}")
        
        print(f"🏷️  Terms:")
        print(f"   ✅ Deleted: {self.cleanup_results['terms_deleted']}")
        if self.cleanup_results["terms_failed"] > 0:
            print(f"   ❌ Failed: {self.cleanup_results['terms_failed']}")
        
        print(f"\n📋 Term Set:")
        if self.cleanup_results["set_deleted"]:
            print(f"   ✅ Deleted successfully")
        else:
            print(f"   ❌ Failed to delete")
        
        print(f"\n📁 Group:")
        if self.cleanup_results["group_deleted"]:
            print(f"   ✅ Deleted successfully")
        else:
            print(f"   ❌ Failed to delete")
        
        print(f"\n{'='*60}")
    
    def cleanup_created_items_file(self) -> None:
        """Remove the created items JSON file after successful cleanup."""
        try:
            if os.path.exists('demo_created_items.json'):
                os.remove('demo_created_items.json')
                print(f"\n🗑️  Removed 'demo_created_items.json' file")
                self.logger.info("Removed created items file")
        except Exception as e:
            self.logger.warning(f"Could not remove created items file: {str(e)}")
    
    def run(self) -> bool:
        """Main execution method."""
        print("Microsoft Graph Term Store Demo - CLEANUP")
        print("=" * 50)
        
        # Check if we have items to delete
        if not self.created_items:
            print("❌ No created items found. Nothing to cleanup.")
            return False
        
        # Display items to delete
        self.display_items_to_delete()
        
        # Confirm deletion
        try:
            confirm = input("\n⚠️  Are you sure you want to delete these items? (y/N): ").strip().lower()
            if confirm not in ['y', 'yes']:
                print("❌ Cleanup cancelled by user.")
                return False
        except KeyboardInterrupt:
            print("\n❌ Cleanup cancelled by user.")
            return False
        
        # Authenticate
        if not self.authenticate():
            print("❌ Authentication failed. Please check your credentials.")
            return False
        
        print("✅ Authentication successful")
        
        # Delete items in reverse order (terms -> set -> group)
        # This ensures dependencies are handled correctly
        
        # Delete terms first
        if self.created_items.get("term_ids") and self.created_items.get("set_id"):
            self.delete_demo_terms(self.created_items["set_id"], self.created_items["term_ids"])
        
        # Delete term set
        if self.created_items.get("set_id"):
            self.delete_demo_set(self.created_items["set_id"])
        
        # Delete group
        if self.created_items.get("group_id"):
            self.delete_demo_group(self.created_items["group_id"])
        
        # Display summary
        self.display_cleanup_summary()
        
        # Check if cleanup was successful
        success = (
            self.cleanup_results["group_deleted"] and 
            self.cleanup_results["set_deleted"] and
            self.cleanup_results["terms_failed"] == 0
        )
        
        if success:
            print("\n🎉 Cleanup completed successfully!")
            self.cleanup_created_items_file()
        else:
            print("\n⚠️  Cleanup completed with some issues.")
            print("   The 'demo_created_items.json' file has been preserved.")
        
        return success


def main():
    """Main entry point."""
    try:
        # Check if verbose logging is requested
        log_level = "DEBUG" if "--verbose" in sys.argv else "INFO"
        
        # Create and run cleanup
        cleanup = TermStoreCleanup(log_level=log_level)
        success = cleanup.run()
        
        sys.exit(0 if success else 1)
        
    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ Unexpected error: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()
