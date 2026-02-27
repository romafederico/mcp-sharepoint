import base64
import os
from functools import wraps
from typing import Any, Dict, Optional

from .common import logger, mcp, SHP_DOC_LIBRARY
from .resources import (
    create_folder as _create_folder,
    delete_item_by_path,
    download_document,
    get_children_info,
    get_document_content,
    get_folder_tree,
    get_item_metadata,
    list_documents,
    list_folders,
    update_item_metadata,
    upload_file,
)


def _handle_sp_operation(func):
    """Decorator for SharePoint operations with error handling"""
    @wraps(func)
    async def wrapper(*args, **kwargs):
        try:
            return await func(*args, **kwargs)
        except Exception as e:
            logger.error(f"Error in {func.__name__}: {str(e)}")
            return {"success": False, "message": f"Operation failed: {str(e)}"}
    return wrapper


def _file_success_response(file_info: Dict[str, Any], message: str) -> Dict[str, Any]:
    """Standard success response for file operations"""
    return {
        "success": True,
        "message": message,
        "file": {"name": file_info["name"], "url": file_info["url"]},
    }


# Tool implementations

@mcp.tool(name="List_SharePoint_Folders", description="List folders in the specified SharePoint directory or root if not specified")
async def list_folders_tool(parent_folder: Optional[str] = None):
    """List folders in the specified SharePoint directory or root if not specified"""
    return list_folders(parent_folder)


@mcp.tool(name="List_SharePoint_Documents", description="List all documents in a specified SharePoint folder")
async def list_documents_tool(folder_name: str):
    """List all documents in a specified SharePoint folder"""
    return list_documents(folder_name)


@mcp.tool(name="Get_SharePoint_Tree", description="Get a recursive tree view of a SharePoint folder")
async def get_sharepoint_tree_tool(parent_folder: Optional[str] = None):
    """Get a recursive tree view of a SharePoint folder."""
    return get_folder_tree(parent_folder)


@mcp.tool(name="Get_Document_Content", description="Get content of a document in SharePoint")
async def get_document_content_tool(folder_name: str, file_name: str):
    """Get content of a document in SharePoint"""
    return get_document_content(folder_name, file_name)


@mcp.tool(name="Create_Folder", description="Create a new folder in the specified directory or root if not specified")
@_handle_sp_operation
async def create_folder_tool(folder_name: str, parent_folder: Optional[str] = None):
    """Create a new folder in the specified directory or root if not specified"""
    logger.info(f"Creating folder '{folder_name}' in {parent_folder or 'root directory'}")

    # Check for existing folder
    if any(f["name"] == folder_name for f in list_folders(parent_folder)):
        return {"success": False, "message": f"Folder {folder_name} already exists"}

    result = _create_folder(folder_name, parent_folder)
    return _file_success_response(result, f"Folder {folder_name} created successfully")


@mcp.tool(name="Upload_Document", description="Upload a new file to a SharePoint directory")
@_handle_sp_operation
async def upload_document(folder_name: str, file_name: str, content: str, is_base64: bool = False):
    """Upload a new file to a directory"""
    logger.info(f"Uploading document {file_name} to folder {folder_name}")

    file_content = base64.b64decode(content) if is_base64 else content.encode('utf-8')
    result = upload_file(folder_name, file_name, file_content)
    return _file_success_response(result, f"File {file_name} uploaded successfully")


@mcp.tool(name="Upload_Document_From_Path", description="Upload a file directly from a file path to SharePoint")
@_handle_sp_operation
async def upload_document_from_path(folder_name: str, file_path: str, new_file_name: Optional[str] = None):
    """Upload a file directly from a path without needing to convert to base64 first"""
    logger.info(f"Uploading document from path {file_path} to folder {folder_name}")

    with open(file_path, "rb") as f:
        file_content = f.read()

    if not new_file_name:
        new_file_name = os.path.basename(file_path)

    result = upload_file(folder_name, new_file_name, file_content)
    return _file_success_response(result, f"File {new_file_name} uploaded successfully")


@mcp.tool(name="Update_Document", description="Update an existing document in a SharePoint directory")
@_handle_sp_operation
async def update_document(folder_name: str, file_name: str, content: str, is_base64: bool = False):
    """Update an existing document in a SharePoint directory"""
    logger.info(f"Updating document {file_name} in folder {folder_name}")

    # Verify file exists by listing documents in the folder
    docs = list_documents(folder_name)
    if not any(d["name"] == file_name for d in docs):
        return {"success": False, "message": f"File {file_name} does not exist in folder {folder_name}"}

    file_content = base64.b64decode(content) if is_base64 else content.encode('utf-8')
    result = upload_file(folder_name, file_name, file_content)
    return _file_success_response(result, f"File {file_name} updated successfully")


@mcp.tool(name="Delete_Document", description="Delete a document from a SharePoint directory")
@_handle_sp_operation
async def delete_document(folder_name: str, file_name: str):
    """Delete a document from a directory"""
    logger.info(f"Deleting document {file_name} from folder {folder_name}")

    file_sub_path = f"{folder_name}/{file_name}".strip("/")
    delete_item_by_path(file_sub_path)
    return {"success": True, "message": f"File {file_name} deleted successfully"}


@mcp.tool(name="Delete_Folder", description="Delete an empty folder from SharePoint")
@_handle_sp_operation
async def delete_folder(folder_path: str):
    """Delete an empty folder from SharePoint"""
    logger.info(f"Deleting folder: {folder_path}")

    # Check if folder is empty
    children = get_children_info(folder_path)
    files = [c for c in children if "file" in c]
    folders = [c for c in children if "folder" in c]

    if files:
        return {"success": False, "message": f"Folder contains {len(files)} files"}
    if folders:
        return {"success": False, "message": f"Folder contains {len(folders)} subfolders"}

    delete_item_by_path(folder_path)
    return {"success": True, "message": f"Folder '{folder_path}' deleted successfully"}


@mcp.tool(name="Download_Document", description="Download a document from SharePoint to local filesystem")
@_handle_sp_operation
async def download_document_tool(folder_name: str, file_name: str, local_path: str):
    """Download a document from SharePoint to local filesystem with fallback support"""
    return download_document(folder_name, file_name, local_path)


@mcp.tool(name="Update_File_Metadata", description="Update metadata fields for a SharePoint file")
@_handle_sp_operation
async def update_file_metadata(folder_name: str, file_name: str, metadata: dict):
    """Update metadata fields for a SharePoint file"""
    if not metadata:
        return {"success": True, "message": "No fields to update"}

    # Convert values to strings for consistency
    form_values = {}
    for key, value in metadata.items():
        if value is not None:
            if isinstance(value, bool):
                form_values[key] = "1" if value else "0"
            elif isinstance(value, list):
                form_values[key] = ";".join(str(v) for v in value)
            else:
                form_values[key] = str(value)

    if not form_values:
        return {"success": True, "message": "No fields to update"}

    update_item_metadata(folder_name, file_name, form_values)
    return {"success": True, "message": f"Updated {len(form_values)} fields for {file_name}"}


@mcp.tool(name="Get_File_Metadata", description="Get metadata fields from a SharePoint file")
@_handle_sp_operation
async def get_file_metadata(folder_name: str, file_name: str):
    """Get metadata fields from a SharePoint file"""
    fields = get_item_metadata(folder_name, file_name)

    # Filter out null values and convert to strings
    metadata = {}
    for prop_name, prop_value in fields.items():
        if prop_value is not None:
            metadata[prop_name] = str(prop_value)

    return {
        "success": True,
        "message": f"Metadata retrieved for {file_name}",
        "metadata": metadata,
        "file": {"name": file_name, "path": f"{folder_name}/{file_name}"},
    }
