"""
SharePoint client for Teams bot
Extracted from event_recap scripts
"""
import json
import os
from typing import List, Dict, Optional
import msal
import requests


class SharePointClient:
    """Client for SharePoint operations via Microsoft Graph API"""

    def __init__(self, tenant_id: str, client_id: str, client_secret: str,
                 hostname: str, site_path: str):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.hostname = hostname
        self.site_path = site_path
        self.graph_base = "https://graph.microsoft.com/v1.0"
        self.graph_scope = ["https://graph.microsoft.com/.default"]

        self._token = None
        self._site_id = None

    def get_access_token(self) -> str:
        """Authenticate and get access token"""
        app = msal.ConfidentialClientApplication(
            client_id=self.client_id,
            client_credential=self.client_secret,
            authority=f"https://login.microsoftonline.com/{self.tenant_id}",
        )
        result = app.acquire_token_for_client(scopes=self.graph_scope)
        if "access_token" not in result:
            raise RuntimeError(f"Could not acquire token: {json.dumps(result, indent=2)}")
        self._token = result["access_token"]
        return self._token

    @property
    def token(self) -> str:
        """Get cached token or acquire new one"""
        if not self._token:
            self.get_access_token()
        return self._token

    def get_site_id(self) -> str:
        """Get SharePoint site ID"""
        if self._site_id:
            return self._site_id

        url = f"{self.graph_base}/sites/{self.hostname}:{self.site_path}"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        self._site_id = res.json()["id"]
        return self._site_id

    def get_drive_id_by_name(self, drive_name: str) -> str:
        """Get drive ID by name"""
        site_id = self.get_site_id()
        url = f"{self.graph_base}/sites/{site_id}/drives"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        drives = res.json().get("value", [])

        for drive in drives:
            if drive.get("name") == drive_name:
                return drive["id"]

        raise ValueError(f"Drive '{drive_name}' not found")

    def list_files_in_folder(self, drive_id: str, folder_path: str) -> List[Dict]:
        """List all files in a SharePoint folder"""
        url = f"{self.graph_base}/drives/{drive_id}/root:{folder_path}:/children"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        return res.json().get("value", [])

    def download_file(self, drive_id: str, file_path: str) -> str:
        """Download file content from SharePoint"""
        url = f"{self.graph_base}/drives/{drive_id}/root:{file_path}:/content"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        return res.text

    def upload_file_content(self, drive_id: str, file_path: str, content: str) -> None:
        """Upload text content to SharePoint file"""
        url = f"{self.graph_base}/drives/{drive_id}/root:{file_path}:/content"
        res = requests.put(
            url,
            headers={"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"},
            data=content.encode('utf-8')
        )
        res.raise_for_status()

    def upload_file_bytes(self, drive_id: str, folder_path: str,
                         file_name: str, file_bytes: bytes) -> str:
        """Upload file to SharePoint and return web URL"""
        path = folder_path.rstrip("/") + "/" + file_name
        url = f"{self.graph_base}/drives/{drive_id}/root:{path}:/content"
        res = requests.put(
            url,
            headers={"Authorization": f"Bearer {self.token}"},
            data=file_bytes,
        )
        res.raise_for_status()
        return res.json().get("webUrl")

    def get_folder_id(self, drive_id: str, folder_path: str) -> str:
        """Get folder ID by path"""
        url = f"{self.graph_base}/drives/{drive_id}/root:{folder_path}"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        return res.json()["id"]

    def move_file(self, drive_id: str, file_id: str, dest_folder_id: str, new_name: str) -> None:
        """Move a file to a different folder"""
        url = f"{self.graph_base}/drives/{drive_id}/items/{file_id}"
        payload = {
            "parentReference": {"id": dest_folder_id},
            "name": new_name
        }
        res = requests.patch(
            url,
            headers={"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"},
            json=payload
        )
        res.raise_for_status()

    def get_all_lists(self) -> List[Dict]:
        """Get all SharePoint lists (filtered)"""
        site_id = self.get_site_id()
        url = f"{self.graph_base}/sites/{site_id}/lists"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        lists = res.json().get("value", [])

        # Filter out system lists
        user_lists = [
            lst for lst in lists
            if not lst.get("list", {}).get("hidden", False)
            and lst.get("displayName") not in ["Style Library", "Form Templates", "Site Pages"]
        ]

        return user_lists

    def get_list_items(self, list_id: str) -> List[Dict]:
        """Get all items from a SharePoint list"""
        site_id = self.get_site_id()
        items: List[Dict] = []
        url = f"{self.graph_base}/sites/{site_id}/lists/{list_id}/items?expand=fields&top=5000"
        while url:
            res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
            res.raise_for_status()
            data = res.json()
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
        return items

    def get_list_columns(self, list_id: str) -> List[Dict]:
        """Get all columns from a SharePoint list"""
        site_id = self.get_site_id()
        url = f"{self.graph_base}/sites/{site_id}/lists/{list_id}/columns"
        res = requests.get(url, headers={"Authorization": f"Bearer {self.token}"})
        res.raise_for_status()
        columns = res.json().get("value", [])

        # Filter out system columns
        system_columns = [
            "ContentType", "Modified", "Created", "AuthorLookupId", "EditorLookupId",
            "_UIVersionString", "Attachments", "Edit", "LinkTitleNoMenu", "ItemChildCount",
            "FolderChildCount", "_ComplianceFlags", "_ComplianceTag", "_ComplianceTagWrittenTime",
            "_ComplianceTagUserId", "LinkTitle", "@odata.etag", "id"
        ]

        user_columns = [
            col for col in columns
            if col.get("name") not in system_columns
            and not col.get("hidden", False)
            and not col.get("readOnly", False)
        ]

        return user_columns

    def create_sharepoint_list(self, list_name: str, columns: List[Dict]) -> str:
        """
        Create a SharePoint list with specified columns
        Returns the list ID
        """
        site_id = self.get_site_id()
        url = f"{self.graph_base}/sites/{site_id}/lists"

        # Create the list
        list_payload = {
            "displayName": list_name,
            "columns": [],
            "list": {
                "template": "genericList"
            }
        }

        res = requests.post(
            url,
            headers={"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"},
            json=list_payload
        )
        res.raise_for_status()
        list_data = res.json()
        list_id = list_data["id"]

        # Add columns to the list
        for col in columns:
            self.add_column_to_list(list_id, col)

        return list_id

    def add_column_to_list(self, list_id: str, column_def: Dict) -> None:
        """Add a column to a SharePoint list"""
        site_id = self.get_site_id()
        url = f"{self.graph_base}/sites/{site_id}/lists/{list_id}/columns"

        payload = {
            "name": column_def["name"],
            "displayName": column_def["display_name"],
            **column_def["type_definition"]
        }

        res = requests.post(
            url,
            headers={"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"},
            json=payload
        )
        res.raise_for_status()
