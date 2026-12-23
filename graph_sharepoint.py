from msal import ConfidentialClientApplication
import os
from dotenv import load_dotenv
import requests
import yaml
from dataclasses import dataclass
from io import BytesIO
from docx import Document
from pypdf import PdfReader
from openpyxl import load_workbook
from pptx import Presentation
import sqlite3
import chunking
import time
import embed_and_search

@dataclass
class SharePointFile:
    id: str
    site_id: str
    drive_id: str
    name: str
    mime_type: str
    size: int
    web_url: str
    created_at: str
    modified_at: str
    parent_id: str
    text: str

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")


AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["https://graph.microsoft.com/.default"]

connection = sqlite3.connect(os.getenv("DB_PATH", "sharpoint.db"))

cursor = connection.cursor()

GRAPH = "https://graph.microsoft.com/v1.0"
CONFIG = yaml.safe_load(open("sites.yml", encoding="utf-8"))
HOST = "wi3.sharepoint.com"

STATS = {"new": 0, "skip": 0, "delete": 0, "error": 0}


cursor.execute("""
    CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY,
        site_id TEXT NOT NULL,
        drive_id TEXT NOT NULL,
        name TEXT NOT NULL,
        mime_type TEXT,
        size INTEGER,
        web_url TEXT,
        created_at TEXT,
        modified_at TEXT,
        parent_id TEXT,
        text TEXT
    )
""")

connection.commit()



app = ConfidentialClientApplication(
    CLIENT_ID,
    authority=AUTHORITY,
    client_credential=CLIENT_SECRET
)

def get_headers():
    result = app.acquire_token_for_client(scopes=SCOPES)
    if "access_token" not in result:
        raise Exception("No AccessToken found")
    return {"Authorization": f"Bearer {result['access_token']}"}

def safe_get(url, headers, timeout=30, retries=3):
    for attempt in range(retries):
        try:
            response = requests.get(
                url,
                headers=headers,
                timeout=timeout
            )
            response.raise_for_status()
            return response
        except requests.exceptions.RequestException as e:
            if attempt < retries - 1:
                time.sleep(5)
            else:
                if e.response is not None:
                    print(f" HTTP: {e.response.status_code}: {e.response.text[:400]}")
                raise
'''
def get_all_Sites():
    url = "https://graph.microsoft.com/v1.0/sites?search=*"
    sites = []

    while url:
        response = safe_get(url, get_headers())
        data = response.json()
        for site in data.get("value", []):
            sites.append(site["id"])

        url = data.get("@odata.nextLink")
    return sites

def check_if_sites_exists(sites_list):
    all_sites = get_all_Sites()
    exisiting_sites = set(all_sites)

    return [site_id for site_id in sites_list if site_id in exisiting_sites]

'''

def process_all_sites():
    seen_items = set()
    ok = True

    for s in CONFIG["sites"]:
        try:
            print(f"\n--- {s['name']} ---")
            site = safe_get(f"{GRAPH}/sites/{HOST}:{s['pfad']}", get_headers()).json()
            list = safe_get(f"{GRAPH}/sites/{site['id']}/drive/list", get_headers()).json()

            url = f"{GRAPH}/sites/{site['id']}/lists/{list['id']}/items?$expand=fields($select=RAG_Index)&$top=200"
            while url:
                response = safe_get(url, get_headers())
                data = response.json()
                print(f"{len(data.get('value', []))} Einträge geprüft")

                for i in data.get("value", []):
                    if not i.get("fields", {}).get("RAG_Index"):
                        continue
                    driveItem = safe_get(f"{GRAPH}/sites/{site['id']}/lists/{list['id']}/items/{i['id']}/driveItem", get_headers()).json()
                    if "file" not in driveItem:
                        continue
                    seen_items.add(driveItem['id'])
                    try:
                        process_file(site['id'], driveItem)
                    except Exception as e:
                        STATS["error"] += 1
                        print(f"Fehler bei {driveItem.get('name')}: {e}")

                    '''
                    seen_items.add(i['driveItem']['id'])
                    try:
                        process_file(site['id'], i['driveItem'])
                    except Exception as e:
                        STATS['error'] += 1
                        print(f"Fehler bei {i['driveItem'].get('name')}: {e}")
                    '''
                url = data.get("@odata.nextLink")
        except Exception as e:
            ok = False
            STATS["error"] += 1
            print(f"Error: {e}")
    
    if not ok:
        return
    
    in_db = {row[0] for row in cursor.execute("""SELECT id FROM documents""")}

    for id in in_db:
        if id not in seen_items:
            delete_driveItem(id)
            STATS["delete"] += 1
        


'''
def process_root(siteId, driveId):
    url = f"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/root/children"
    while url:
        response = safe_get(url, get_headers())
        data = response.json()
        for item in data.get("value", []):
            if "folder" in item:
                print("Ordner:", item["name"])
                process_folder(siteId, driveId, item["id"])

            elif "file" in item:
                print("Datei:", item["name"])
                process_file(siteId, driveId, item["id"])
        url = data.get("@odata.nextLink")
    
def process_folder(siteId, driveId, folderId):
    url = f"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/items/{folderId}/children"

    while url:
        response = safe_get(url, get_headers())
        data = response.json()
        for item in data.get("value", []):
            if "folder" in item:
                print("process folder", item["name"])
                process_folder(siteId, driveId, item["id"])
  
            elif "file" in item:
                print("process file", item["name"])
                process_file(siteId, driveId, item["id"])
        url = data.get("@odata.nextLink")
'''
def delete_driveItem(driveItemId):
    embed_and_search.delete_chunks(driveItemId)
    cursor.execute("""DELETE FROM documents WHERE id=?""",(driveItemId,))
    cursor.execute("""DELETE FROM chunks WHERE document_id=?""", (driveItemId,))
    connection.commit()
        

def process_file(siteId, driveItem):
    driveItemId = driveItem['id']

    existing = cursor.execute("""SELECT modified_at FROM documents WHERE id=?""", (driveItem["id"],)).fetchone()
    if existing and existing[0] == driveItem["lastModifiedDateTime"]:
        STATS["skip"] += 1
        return
    elif existing:
        delete_driveItem(driveItemId)

    supported_types = {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "application/pdf",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    }

    if driveItem["file"]["mimeType"] not in supported_types:
        return
    
    response = safe_get(f"{GRAPH}/sites/{siteId}/drive/items/{driveItemId}/content", get_headers())
    text = ""
    try:
        match driveItem["file"]["mimeType"]:
            case "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
                document = Document(BytesIO(response.content))
                paragraphs = []
                for block in document.iter_inner_content():
                    if hasattr(block, "rows"):
                        for row in block.rows:
                            cells = dict.fromkeys(c.text.strip() for c in row.cells if c.text.strip())
                            if cells:
                                paragraphs.append(" | ".join(cells))
                    elif block.text.strip():
                        paragraphs.append(block.text)
                text = "\n".join(paragraphs)

            case "application/pdf":
                document = PdfReader(BytesIO(response.content))
                text_parts = []
                for page in document.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text_parts.append(page_text)
                text = "\n".join(text_parts)
        
            case "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
                document = load_workbook(BytesIO(response.content))
                text_parts = []
                for sheet in document.worksheets:
                    text_parts.append(f"Sheet: {sheet.title}")
                    rows = sheet.iter_rows(values_only=True)
                    col_headers = next(rows, None)

                    if not col_headers:
                        continue
                    for row in rows:
                        values = []

                        for header, value in zip(col_headers,row):
                            if value is not None:
                                values.append(f"{header}: {value}")
                        if values:
                            text_parts.append(" | ".join(values))
                    text_parts.append("")
                text = "\n".join(text_parts)

            case "application/vnd.openxmlformats-officedocument.presentationml.presentation":
                document = Presentation(BytesIO(response.content))
                text_parts = []
                for slide_number, slide in enumerate(document.slides, start=1):
                    text_parts.append(f"Slide: {slide_number}")

                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            shape_text = shape.text.strip()

                            if shape_text:
                                text_parts.append(shape_text)
                        elif shape.has_table:
                            for row in shape.table.rows:
                                text_parts.append(" | ".join(c.text.strip() for c in row.cells))
                    text_parts.append("")
                text = "\n".join(text_parts)
            case _:
                return
    except Exception as e:
        print(f"Fehler beim Verarbeiten von {driveItem['name']}: {e}")
        return
        
    cursor.execute("""
        INSERT INTO documents(
            id,
            site_id,
            drive_id,
            name,
            mime_type,
            size,
            web_url,
            created_at,
            modified_at,
            parent_id,
            text
        )
        VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)

        ON CONFLICT(id) DO UPDATE SET
        site_id=excluded.site_id,
        drive_id=excluded.drive_id,
        name=excluded.name,
        mime_type=excluded.mime_type,
        size=excluded.size,
        web_url=excluded.web_url,
        created_at=excluded.created_at,
        modified_at=excluded.modified_at,
        parent_id=excluded.parent_id,
        text=excluded.text
    """, (
        driveItem["id"],
        driveItem["parentReference"]["siteId"],
        driveItem["parentReference"]["driveId"],
        driveItem["name"],
        driveItem["file"]["mimeType"],
        driveItem["size"],
        driveItem["webUrl"],
        driveItem["createdDateTime"],
        driveItem["lastModifiedDateTime"],
        driveItem["parentReference"]["id"],
        text
    ))
    connection.commit()
    STATS["new"] += 1
    return


process_all_sites()

chunking.process_documents()
embed_and_search.embedd_chunks()

connection.close()
print(STATS)
