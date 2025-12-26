import os
import requests
import pandas as pd
from io import BytesIO
import msal
from dotenv import load_dotenv
import urllib.parse
import logging

# setup logging
logger = logging.getLogger("FeatureExecution")

# Read about class special methods

class FileReader:
    def __init__(self, TENANT_ID, CLIENT_ID,CLIENT_SECRET,SITE_NAME, SHARE_POINT_HOSTNAME):
        logger.debug("File reader started ")
        
        self.TENANT_ID = TENANT_ID
        self.CLIENT_ID = CLIENT_ID
        self.CLIENT_SECRET = CLIENT_SECRET
        self.SITE_NAME = SITE_NAME
        self.SHARE_POINT_HOSTNAME = SHARE_POINT_HOSTNAME

        
        # Check if login is working
        # ==========================
        # Get Access Token
        # ==========================
        AUTHORITY = f"https://login.microsoftonline.com/{self.TENANT_ID}"
        SCOPE = ["https://graph.microsoft.com/.default"]

        app = msal.ConfidentialClientApplication(
            self.CLIENT_ID,
            authority=AUTHORITY,
            client_credential=CLIENT_SECRET
        )

        token_result = app.acquire_token_for_client(scopes=SCOPE)
        if "access_token" not in token_result:
            raise Exception("Failed to get access token:", token_result)

        self.access_token = token_result["access_token"]
        logger.debug("Access Token acquired successfully.")
        
        # if login is passed store access_token in a class level/gloable variable 
        
        
        # ==========================
        # Get Site ID
        # ==========================
        site_url = f"https://graph.microsoft.com/v1.0/sites/{self.SHARE_POINT_HOSTNAME}:/sites/{self.SITE_NAME}"
        site_response = requests.get(site_url, headers={"Authorization": f"Bearer {self.access_token}"})
        site_response.raise_for_status()
        self.site_id = site_response.json()["id"]
        logger.debug(f"Site ID: {self.site_id}")
        
        
        # ==========================
        # Get Drive ID
        # ==========================
        drives_url = f"https://graph.microsoft.com/v1.0/sites/{self.site_id}/drives"
        drives_response = requests.get(drives_url, headers={"Authorization": f"Bearer {self.access_token}"})
        drives_response.raise_for_status()
        drives_data = drives_response.json()

        self.drive_id = None
        for d in drives_data.get("value", []):
            if d["name"].lower() == "shared documents":
                self.drive_id = d["id"]
                break

        if not self.drive_id:
            self.drive_id = drives_data["value"][0]["id"]
   

        logger.debug(f"Drive ID: {self.drive_id}" )
    
    def file_read_from_sharepoint(self,file_name,sheet_name,row_number):
        
        
        try: 
            # ==========================
            # Download File
            # ==========================
            encoded_path = urllib.parse.quote("/" + file_name)
            file_url = f"https://graph.microsoft.com/v1.0/sites/{self.site_id}/drives/{self.drive_id}/root:{encoded_path}:/content"
            file_response = requests.get(file_url, headers={"Authorization": f"Bearer {self.access_token}"})
            file_response.raise_for_status()
            logger.debug(f"Downloaded {file_name}, size: {len(file_response.content)} bytes")
            
            # ==========================
            # Read Excel with optional header & value row selection
            # ========================== 
            df = pd.read_excel(BytesIO(file_response.content), sheet_name=sheet_name, engine="openpyxl",header=0)
            logger.debug(f"DataFrame shape: {df.shape}")
            logger.debug(f"Available columns: {list(df.columns)}")

            
            row_index = row_number - 1 # 1-based → 0-based
            # Check if row exists 
            if row_index < 0 or row_index >= len(df):
                raise ValueError(f"Row number {row_number} is out of range. File '{file_name}' has only {len(df)} rows.")
            
            # Select row   
            row_data = df.iloc[row_index] # keep as DataFrame
            
            # Check if row is empty    
            if row_data.isnull().all():
                raise ValueError(f"Row {row_number} exists but is empty.")
                
            # Convert to dict
            #row_json = row_data.to_dict(orient="records")[0]
            row_json = row_data.to_dict()
                
            print("\n=== Row Data as JSON ===\n")
            print(row_json)
                
            return row_json
            #raise Exception(f"Row number {row_number} out of range. Max rows: {len(df)}")
        except Exception as e:
            # Format the error message nicely
            message = f"Error reading row {row_number} from '{file_name}' in sheet '{sheet_name}': {str(e)}"
            logger.error(message)
            return {"error": message}  # return as JSON-friendly message

        
    def get_file_bytes_from_sharepoint(self, file_name: str) -> bytes:

        try: 
            # ==========================
            # Download File
            # ==========================
            logger.debug("Downloading file from sharepoint")
            
            #Remove "sharepoint/" prefix
            if file_name and file_name.lower().startswith("sharepoint/"):
                file_name = file_name.split("sharepoint/", 1)[1]

            # Encode the path (handles spaces, parentheses, etc.)
            encoded_path = urllib.parse.quote("/" + file_name)
            
            file_url = ( 
                f"https://graph.microsoft.com/v1.0/sites/{self.site_id}/drives/{self.drive_id}/root:{encoded_path}:/content" 
            )
            
            file_response = requests.get(
                file_url, headers={"Authorization": f"Bearer {self.access_token}"}
            )
            
            
            if file_response.status_code != 200:
                error_msg = f"Failed to download {file_path}. HTTP {file_response.status_code} - {file_response.text}"
                logger.error(error_msg)
                raise requests.exceptions.HTTPError(error_msg)

            logger.debug(f"Downloaded {file_name}, size: {len(file_response.content)} bytes")
            return file_response.content
            
            #raise Exception(f"Row number {row_number} out of range. Max rows: {len(df)}")
        except Exception as e:
            # Format the error message nicely
            message = f"Error reading  from '{file_name}' : {str(e)}"
            logger.error(message)
            return None  # return as JSON-friendly message

        
        
    def list_all_files_from_sharepoint(self):
        """
        Fetch and display all files from the SharePoint 'Shared Documents' drive.
        """
        try:
            logger.debug("Fetching all files from SharePoint drive...")

            files_url = f"https://graph.microsoft.com/v1.0/sites/{self.site_id}/drives/{self.drive_id}/root/children"
            logger.debug(f"Constructed SharePoint files URL: {files_url}")
            
            logger.debug("Sending GET request to Microsoft Graph API...")
            files_response = requests.get(files_url, headers={"Authorization": f"Bearer {self.access_token}"})
            logger.debug(f"Response status code: {files_response.status_code}")
            
            files_response.raise_for_status()
            logger.debug("Request successful, parsing response JSON...")
            
            files_data = files_response.json().get("value", [])
            logger.debug(f"Total files fetched from SharePoint: {len(files_data)}")

            if not files_data:
                logger.info("No files found in the SharePoint drive.")
                print("No files found in the drive.")
                return []

            print("\n=== Files in SharePoint ===\n")
            
            for f in files_data:
                name = f.get('name')
                file_id = f.get('id')
                path = f.get('parentReference', {}).get('path')
                created = f.get('createdDateTime')
                modified = f.get('lastModifiedDateTime')
                size = f.get('size',0)
                created_by = f.get('createdBy', {}).get('user', {}).get('displayName', 'Unknown')
                
                # 🔹 Convert bytes to KB or MB
                if size < 1024 * 1024:
                    size_str = f"{size / 1024:.2f} KB"
                else:
                    size_str = f"{size / (1024 * 1024):.2f} MB"

                print(f"Name: {name}")
                print(f"ID: {file_id}")
                print(f"Path: {path}")
                print(f"Created: {created}")
                print(f"Modified: {modified}")
                print(f"Size: {size_str} ")
                print(f"Uploaded by: {created_by}")
                print("-" * 60)

                logger.debug(
                    f"Fetched File -> Name: {name}, ID: {file_id}, Size: {size} bytes, "
                    f"Created: {created}, Uploaded by: {created_by}"
                )

            logger.debug("Step 5: Completed fetching and displaying all files from SharePoint.")
            return files_data

        except requests.exceptions.HTTPError as http_err:
            message = f"HTTP error occurred while fetching SharePoint files: {http_err}"
            logger.error(message)
            return {"error": message}

        except Exception as e:
            message = f"Unexpected error fetching file list from SharePoint: {str(e)}"
            logger.exception(message)
            return {"error": message}
        
    
if __name__ == "__main__":
    TENANT_ID="e7a0780c-f70a-4676-a74e-288d9146e350"
    CLIENT_ID="230280d0-413e-47da-929a-417eebbbb04b"
    CLIENT_SECRET="qpo8Q~Gpo71hXDDWkNyh1p0LiInRZd5RTCDTgcMQ"
    SITE_NAME="MTSL"
    SHARE_POINT_HOSTNAME="teamteki.sharepoint.com"
    FILE_PATH="/Shared Documents/MTSL_TT-Co (version 1)_290725.xlsx"

    reader = FileReader(TENANT_ID, CLIENT_ID, CLIENT_SECRET, SITE_NAME, SHARE_POINT_HOSTNAME)
    reader.list_all_files_from_sharepoint()
