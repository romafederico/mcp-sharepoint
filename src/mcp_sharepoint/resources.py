import base64
import io
import logging
import os
import time
from typing import Any, Dict, List, Optional

import fitz
import pandas as pd
from docx import Document
from openpyxl import load_workbook

from .common import graph, logger, SHP_DOC_LIBRARY

logger = logging.getLogger(__name__)

# Configuration
FILE_TYPES = {
    'text': ['.txt', '.csv', '.json', '.xml', '.html', '.md', '.js', '.css', '.py'],
    'pdf': ['.pdf'],
    'excel': ['.xlsx', '.xls'],
    'word': ['.docx', '.doc']
}

# Tree configuration from environment variables with defaults
TREE_CONFIG = {
    'max_depth': int(os.getenv('SHP_MAX_DEPTH', '15')),
    'max_folders_per_level': int(os.getenv('SHP_MAX_FOLDERS_PER_LEVEL', '100')),
    'level_delay': float(os.getenv('SHP_LEVEL_DELAY', '0.5'))
}

# Download configuration
DOWNLOAD_CONFIG = {
    'fallback_dir': './downloads'
}


def _ensure_directory_exists(directory: str) -> bool:
    """Ensure target directory exists, create if necessary"""
    try:
        os.makedirs(directory, exist_ok=True)
        return True
    except Exception as e:
        logger.error(f"Failed to create directory {directory}: {e}")
        return False


def _get_fallback_path(file_name: str) -> str:
    """Generate fallback path for downloads"""
    fallback_dir = DOWNLOAD_CONFIG['fallback_dir']
    _ensure_directory_exists(fallback_dir)
    return os.path.join(fallback_dir, file_name)


def _save_content_to_file(content_bytes: bytes, file_path: str) -> Dict[str, Any]:
    """Save binary content to local file with error handling"""
    try:
        directory = os.path.dirname(file_path)
        if directory and not _ensure_directory_exists(directory):
            raise Exception(f"Cannot create directory: {directory}")

        with open(file_path, 'wb') as f:
            f.write(content_bytes)

        if os.path.exists(file_path) and os.path.getsize(file_path) == len(content_bytes):
            return {"success": True, "path": os.path.abspath(file_path), "size": len(content_bytes)}
        else:
            raise Exception("File verification failed")

    except Exception as e:
        logger.error(f"Failed to save file to {file_path}: {e}")
        return {"success": False, "error": str(e)}


# -- Graph API list helpers --

def _list_children(sub_path: Optional[str], item_type: str) -> List[Dict[str, Any]]:
    """List folders or files under a path using Graph API.

    item_type: 'folder' or 'file'
    """
    path = graph.drive_path(sub_path)
    resp = graph.get(f"{path}/children")
    items = resp.json().get("value", [])

    results = []
    for item in items:
        is_folder = "folder" in item
        if (item_type == "folder" and not is_folder) or (item_type == "file" and is_folder):
            continue

        entry = {
            "name": item["name"],
            "url": item.get("webUrl"),
        }
        if not is_folder:
            entry["size"] = str(item.get("size", ""))
        if item.get("createdDateTime"):
            entry["created"] = item["createdDateTime"]
        if item.get("lastModifiedDateTime"):
            entry["modified"] = item["lastModifiedDateTime"]
        # Store id for operations that need it
        entry["id"] = item["id"]
        results.append(entry)

    return results


def list_folders(parent_folder: Optional[str] = None) -> List[Dict[str, Any]]:
    """List folders in the specified directory or root if not specified"""
    logger.info(f"Listing folders in {parent_folder or 'root directory'}")
    return _list_children(parent_folder, "folder")


def list_documents(folder_name: str) -> List[Dict[str, Any]]:
    """List all documents in a specified folder"""
    logger.info(f"Listing documents in folder: {folder_name}")
    return _list_children(folder_name, "file")


# -- Text extraction (unchanged) --

def extract_text_from_pdf(pdf_content):
    """Extract text from PDF using PyMuPDF"""
    try:
        pdf_document = fitz.open(stream=pdf_content, filetype="pdf")
        text_content = "".join(pdf_document[i].get_text() + "\n" for i in range(len(pdf_document)))
        page_count = len(pdf_document)
        pdf_document.close()
        return text_content.strip(), page_count
    except Exception as e:
        logger.error(f"Error extracting text from PDF: {e}")
        raise


def extract_text_from_excel(content_bytes):
    """Extract text from Excel files"""
    try:
        sheets = pd.read_excel(io.BytesIO(content_bytes), sheet_name=None)
        text_parts = []
        for sheet_name, df in sheets.items():
            text_parts.append(f"=== {sheet_name} ===")
            text_parts.extend(df.head(50).fillna('').astype(str).apply(' | '.join, axis=1).tolist())
        return "\n".join(text_parts), len(sheets)
    except Exception as e:
        logger.error(f"Error extracting text from Excel: {e}")
        raise


def extract_text_from_word(content_bytes):
    """Extract text from Word documents"""
    try:
        doc = Document(io.BytesIO(content_bytes))
        text_parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                text_parts.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(text_parts), len(doc.paragraphs)
    except Exception as e:
        logger.error(f"Error extracting text from Word: {e}")
        raise


# -- Folder tree --

def get_folder_tree(parent_folder: Optional[str] = None) -> Dict[str, Any]:
    """Iteratively build folder tree level by level"""
    logger.info(f"Building iterative tree for {parent_folder or 'root'}")
    tree_nodes = {}

    try:
        # Get root folder metadata
        path = graph.drive_path(parent_folder)
        resp = graph.get(path)
        root_data = resp.json()

        # Process folders level by level
        pending = [parent_folder or ""]
        for level in range(TREE_CONFIG['max_depth']):
            if not pending:
                break
            logger.info(f"Level {level + 1}: {len(pending)} folders")

            current_level_folders = pending.copy()
            next_level_folders = []
            pending = []

            while current_level_folders:
                batch = current_level_folders[:TREE_CONFIG['max_folders_per_level']]
                current_level_folders = current_level_folders[TREE_CONFIG['max_folders_per_level']:]

                for folder_path in batch:
                    try:
                        subfolders = [f["name"] for f in list_folders(folder_path)]
                        files = list_documents(folder_path)

                        tree_nodes[folder_path] = [
                            {"name": name, "type": "folder", "children": []} for name in subfolders
                        ] + [
                            {
                                "name": f["name"],
                                "path": f["url"],
                                "type": "file",
                                **{k: v for k, v in f.items() if k not in ["name", "url", "id"]},
                            }
                            for f in files
                        ]

                        next_level_folders.extend(
                            [f"{folder_path}/{name}".strip('/') for name in subfolders]
                        )
                    except Exception:
                        logger.warning(f"Failed to process: {folder_path}")

                if current_level_folders:
                    time.sleep(0.1)

            pending = next_level_folders

            if level < TREE_CONFIG['max_depth'] - 1:
                time.sleep(TREE_CONFIG['level_delay'])

        # Build nested structure
        def build_node(path_key: str) -> List[Dict]:
            children = tree_nodes.get(path_key, [])
            for child in children:
                if child["type"] == "folder":
                    child["children"] = build_node(f"{path_key}/{child['name']}".strip('/'))
            return children

        return {
            "name": root_data.get("name", os.path.basename(parent_folder or "")),
            "path": root_data.get("webUrl"),
            "type": "folder",
            "created": root_data.get("createdDateTime"),
            "modified": root_data.get("lastModifiedDateTime"),
            "children": build_node(parent_folder or ""),
        }

    except Exception as e:
        logger.error(f"Failed to build tree: {e}")
        return {
            "name": os.path.basename(parent_folder or "root"),
            "path": parent_folder or "",
            "type": "folder",
            "error": "Could not access folder",
            "children": [],
        }


# -- Document content --

def get_document_content(folder_name: str, file_name: str) -> dict:
    """Retrieve document content; supports PDF, Excel, Word text extraction"""
    file_sub_path = f"{folder_name}/{file_name}".strip("/")
    path = graph.drive_path(file_sub_path)

    # Download file content via Graph API
    resp = graph.get(f"{path}/content", allow_redirects=True)
    content_bytes = resp.content

    logger.info(f"Downloaded {file_name}, size: {len(content_bytes)}")

    # Determine file type and process accordingly
    lower_name = file_name.lower()
    file_type = next(
        (t for t, exts in FILE_TYPES.items() if any(lower_name.endswith(ext) for ext in exts)),
        'binary'
    )

    if file_type == 'pdf':
        try:
            text, pages = extract_text_from_pdf(content_bytes)
            return {"name": file_name, "content_type": "text", "content": text, "original_type": "pdf", "page_count": pages, "size": len(content_bytes)}
        except Exception as e:
            logger.warning(f"PDF processing failed: {e}")
            return {"name": file_name, "content_type": "binary", "content_base64": base64.b64encode(content_bytes).decode(), "original_type": "pdf", "size": len(content_bytes)}

    if file_type == 'excel':
        try:
            text, sheets = extract_text_from_excel(content_bytes)
            return {"name": file_name, "content_type": "text", "content": text, "original_type": "excel", "sheet_count": sheets, "size": len(content_bytes)}
        except Exception as e:
            logger.warning(f"Excel processing failed: {e}")
            return {"name": file_name, "content_type": "binary", "content_base64": base64.b64encode(content_bytes).decode(), "original_type": "excel", "size": len(content_bytes)}

    if file_type == 'word':
        try:
            text, paragraphs = extract_text_from_word(content_bytes)
            return {"name": file_name, "content_type": "text", "content": text, "original_type": "word", "paragraph_count": paragraphs, "size": len(content_bytes)}
        except Exception as e:
            logger.warning(f"Word processing failed: {e}")
            return {"name": file_name, "content_type": "binary", "content_base64": base64.b64encode(content_bytes).decode(), "original_type": "word", "size": len(content_bytes)}

    if file_type == 'text':
        try:
            return {"name": file_name, "content_type": "text", "content": content_bytes.decode('utf-8'), "size": len(content_bytes)}
        except UnicodeDecodeError:
            pass

    return {"name": file_name, "content_type": "binary", "content_base64": base64.b64encode(content_bytes).decode(), "size": len(content_bytes)}


def download_document(folder_name: str, file_name: str, local_path: str) -> Dict[str, Any]:
    """Download document from SharePoint to local filesystem with fallback support"""
    logger.info(f"Downloading {folder_name}/{file_name} to {local_path}")

    try:
        file_sub_path = f"{folder_name}/{file_name}".strip("/")
        path = graph.drive_path(file_sub_path)

        resp = graph.get(f"{path}/content", allow_redirects=True)
        content_bytes = resp.content

        # Try to save to requested path first
        save_result = _save_content_to_file(content_bytes, local_path)

        if save_result["success"]:
            return {
                "success": True,
                "path": save_result["path"],
                "size": save_result["size"],
                "method": "primary",
            }

        # Fallback: save to fallback directory
        logger.warning(f"Primary path failed: {save_result['error']}, trying fallback")
        fallback_path = _get_fallback_path(file_name)
        fallback_result = _save_content_to_file(content_bytes, fallback_path)

        if fallback_result["success"]:
            return {
                "success": True,
                "path": fallback_result["path"],
                "size": fallback_result["size"],
                "method": "fallback",
                "primary_error": save_result["error"],
            }

        return {
            "success": False,
            "error": "Both primary and fallback paths failed",
            "primary_error": save_result["error"],
            "fallback_error": fallback_result["error"],
        }

    except Exception as e:
        logger.error(f"Download failed for {folder_name}/{file_name}: {e}")
        return {"success": False, "error": f"Download operation failed: {str(e)}"}


# -- Upload / Create / Delete helpers used by tools.py --

def upload_file(folder_name: str, file_name: str, content_bytes: bytes) -> Dict[str, Any]:
    """Upload a file to SharePoint via Graph API.

    Uses simple upload for files < 4MB, upload session for larger files.
    """
    file_sub_path = f"{folder_name}/{file_name}".strip("/")
    path = graph.drive_path(file_sub_path)

    if len(content_bytes) < 4 * 1024 * 1024:
        # Simple upload
        resp = graph.put(
            f"{path}/content",
            data=content_bytes,
            headers={"Content-Type": "application/octet-stream"},
        )
    else:
        # Large file upload session
        session_resp = graph.post(
            f"{path}/createUploadSession",
            json={"item": {"@microsoft.graph.conflictBehavior": "replace"}},
        )
        upload_url = session_resp.json()["uploadUrl"]
        # Upload in 10MB chunks
        chunk_size = 10 * 1024 * 1024
        total = len(content_bytes)
        for start in range(0, total, chunk_size):
            end = min(start + chunk_size, total)
            chunk = content_bytes[start:end]
            headers = {
                "Content-Range": f"bytes {start}-{end - 1}/{total}",
                "Content-Length": str(len(chunk)),
            }
            resp = graph.put(upload_url, data=chunk, headers=headers)

    item = resp.json()
    return {
        "name": item.get("name", file_name),
        "url": item.get("webUrl", ""),
        "id": item.get("id", ""),
    }


def create_folder(folder_name: str, parent_folder: Optional[str] = None) -> Dict[str, Any]:
    """Create a new folder via Graph API."""
    path = graph.drive_path(parent_folder)
    resp = graph.post(
        f"{path}/children",
        json={"name": folder_name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"},
    )
    item = resp.json()
    return {
        "name": item.get("name", folder_name),
        "url": item.get("webUrl", ""),
        "id": item.get("id", ""),
    }


def delete_item_by_path(sub_path: str) -> None:
    """Delete a drive item by its path."""
    path = graph.drive_path(sub_path)
    # First get the item to obtain its ID
    resp = graph.get(path)
    item_id = resp.json()["id"]
    graph.delete(graph.drive_item_by_id(item_id))


def get_item_metadata(folder_name: str, file_name: str) -> Dict[str, Any]:
    """Get list item fields (metadata) for a file."""
    file_sub_path = f"{folder_name}/{file_name}".strip("/")
    path = graph.drive_path(file_sub_path)
    resp = graph.get(f"{path}/listItem/fields")
    return resp.json()


def update_item_metadata(folder_name: str, file_name: str, fields: Dict[str, Any]) -> Dict[str, Any]:
    """Update list item fields (metadata) for a file."""
    file_sub_path = f"{folder_name}/{file_name}".strip("/")
    path = graph.drive_path(file_sub_path)
    resp = graph.patch(f"{path}/listItem/fields", json=fields)
    return resp.json()


def get_children_info(sub_path: Optional[str] = None) -> List[Dict[str, Any]]:
    """Get all children (files and folders) at a path, including their IDs."""
    path = graph.drive_path(sub_path)
    resp = graph.get(f"{path}/children")
    return resp.json().get("value", [])
