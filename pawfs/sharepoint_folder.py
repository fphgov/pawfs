"""SharePointFolder class"""

import requests
import re
import os
from pawfs.graph_client import GraphClient
from pawfs.models import FolderContents, Folder, File, ParentItem
from pawfs.log import logger


class SharePointFolder:
    """Service for managing SharePoint folders through Microsoft Graph.

    Provides methods for searching, creating, retrieving, and
    navigating folders within a specific SharePoint document
    library (drive).

    Attributes:
        graph_connection (GraphClient): Authenticated Microsoft
            Graph API client used to execute requests.
        drive_id (str): Identifier of the SharePoint drive
            (document library) where folder operations are
            performed.

    Class Attributes:
        SEARCH_PAGE_SIZE (int): Number of search results to
            retrieve per page when querying the Graph Search API.
    """

    SEARCH_PAGE_SIZE = 50

    def __init__(self, graph_connection: GraphClient, drive_id: str) -> None:
        """Initialize the service with a Microsoft Graph client and drive ID.

        Args:
            graph_connection (GraphClient): The client used to communicate with
                the Microsoft Graph API.
            drive_id (str): The unique identifier of the drive to operate on.
        """
        self.graph_connection = graph_connection
        self.drive_id = drive_id

    def get_folder_by_path(self, folder_path: str) -> Folder:
        """Retrieve a SharePoint folder using its path.

        Args:
            folder_path (str): Path to the folder relative to the drive root.

        Returns:
            Folder: A Folder object containing the folder name and its ID.
                The ID is an empty string if it is missing from the response.
        """
        folder_path = folder_path.strip("/")
        folder_name = folder_path.split("/")[-1]

        if folder_path == "root":
            endpoint = f"/drives/{self.drive_id}/root"
        else:
            endpoint = f"/drives/{self.drive_id}/root:/{folder_path}"

        response = self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).json()

        return Folder(folder_name, response.get("id", ""))

    def create_folder(self, parent_folder_id: str, folder_name: str) -> dict:
        """Create a new folder inside a specified parent folder.

        Args:
            parent_folder_id (str): The ID of the parent folder where the new
                folder will be created.
            folder_name (str): The name of the folder to create.

        Returns:
            dict: The JSON response containing the metadata of the newly
                created folder.
        """
        json = {"name": folder_name, "folder": {}}
        endpoint = f"/drives/{self.drive_id}/items/{parent_folder_id}/children"
        return self.graph_connection.make_request(
            method="POST", endpoint=endpoint, json=json
        ).json()

    def delete_folder(self, folder_id: str) -> requests.Response:
        """Delete a folder from the drive.

        Args:
            folder_id (str): The ID of the folder to delete.

        Returns:
            requests.Response: The HTTP response returned by the Graph API.
        """
        endpoint = f"/drives/{self.drive_id}/items/{folder_id}"
        return self.graph_connection.make_request(method="DELETE", endpoint=endpoint)

    def list_sharepoint_folder_contents(
        self,
        folder_path: str | None = None,
        folder_id: str | None = None,
    ) -> FolderContents:
        """List the contents of a SharePoint folder by path or ID.

        Args:
            folder_path (str | None): The path of the folder whose contents should
                be listed. Give 'root' as default.
            folder_id (str | None): The ID of the folder whose contents should be
                listed. Give '/' as default.

        Returns:
            FolderContents: The folder contents separated into folders and files.

        Raises:
            ValueError: If neither folder_path nor folder_id is provided.
        """
        if folder_path:
            # If root, use special case
            if (not (normalized_path := folder_path.lstrip("/"))) or folder_path.strip(
                "/"
            ) == "root":
                endpoint = f"/drives/{self.drive_id}/root/children"
            else:
                endpoint = f"/drives/{self.drive_id}/root:/{normalized_path}:/children"
            response = self.graph_connection.make_request(
                method="GET", endpoint=endpoint
            ).json()
        elif folder_id:
            response = self.graph_connection.make_request(
                method="GET",
                endpoint=f"/drives/{self.drive_id}/items/{folder_id}/children",
            ).json()
        else:
            raise ValueError("Either folder_path or folder_id must be provided.")

        items = response.get("value", [])

        files = [
            File(name=item.get("name", ""), id=item.get("id", ""))
            for item in items
            if "folder" not in item
        ]
        folders = [
            Folder(name=item.get("name", ""), id=item.get("id", ""))
            for item in items
            if "folder" in item
        ]
        return FolderContents(folders=folders, files=files)

    def build_kql(self, folder_name: str) -> str:
        """Build a KQL query for searching a folder by name.

        Args:
            folder_name (str): The name of the folder to search for.
            DO NOT use urllib.parse.quote function because it will change the
            characters in folder name for instance white space to %20
            and macron and won't be able to find the exact folder with it's name.

        Returns:
            str: The URL-encoded KQL query used to search for a folder.
        """
        safe = folder_name.replace('"', '\\"')
        return f'(FileName:"{safe}" OR Title:"{safe}" AND IsContainer:true)'

    def search_folder_w_query(self, folder_name: str) -> list[Folder]:
        """Search for folders by name using a Microsoft Graph search query.

        Args:
            folder_name (str): The name of the folder to search for.

        Returns:
            list[Folder]: A list of folders whose names exactly match the specified
                folder name, using case-insensitive comparison.
        """
        endpoint = "/search/query"

        folders = []
        start = 0

        while True:
            body = {
                "requests": [
                    {
                        "entityTypes": ["driveItem"],
                        "query": {
                            "queryString": self.build_kql(folder_name=folder_name)
                        },
                        "fields": ["name", "id"],
                        "region": "EMEA",
                    }
                ]
            }

            response = self.graph_connection.make_request(
                method="POST", endpoint=endpoint, json=body
            )

            container = response.json()["value"][0]["hitsContainers"][0]

            for hit in container.get("hits", []):
                folders.append(hit["resource"])

            if not container.get("moreResultsAvailable"):
                break

            start += self.SEARCH_PAGE_SIZE

        return [
            Folder(folder.get("name", ""), folder.get("id", ""))
            for folder in folders
            if folder.get("name", "").casefold() == folder_name.casefold()
        ]

    def get_parent_folder(self, item_id: str) -> ParentItem:
        """Get an item's parent folder and basic metadata.

        Args:
            item_id (str): The ID of the file or folder whose parent folder
                should be retrieved.

        Returns:
            ParentItem: The item's metadata, including its ID, name, type,
                and parent folder. The parent is None if the item has no
                parent folder.
        """
        endpoint = f"/drives/{self.drive_id}/items/{item_id}?$select=id,name,folder,parentReference"

        response = self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).json()

        # no parent_id of root
        parent_reference = response.get("parentReference") or {}
        parent = None

        if parent_reference.get("id"):
            path = parent_reference.get("path") or ""
            name = parent_reference.get("name", "") or (
                "root" if path.endswith("root:") else path.rsplit("/", 1)[-1]
            )
            parent = Folder(name=name, id=response.get("parentReference").get("id", ""))
        return ParentItem(
            item_id=response.get("id", ""),
            item_name=response.get("name", ""),
            item_type="folder" if "folder" in response else "file",
            parent=parent,
        )

    def get_parent_chain(
        self, item_id: str, _chain: list[ParentItem] | None = None, max_depth: int = 100
    ) -> list[ParentItem]:
        """Build the parent chain of an item recursively.

        Args:
            item_id (str): The ID of the item whose parent chain should be retrieved.
            _chain (list[ParentItem] | None): The accumulated parent chain used
                during recursive calls.
            max_depth (int): The maximum allowed depth of the folder hierarchy.
                Defaults to 100.

        Returns:
            list[ParentItem]: The parent chain from the specified item towards
                the root folder.

        Raises:
            RecursionError: If the folder hierarchy exceeds the maximum allowed
                depth.
        """
        chain = [] if _chain is None else _chain

        if len(chain) >= max_depth:
            raise RecursionError(f"It is too deep folder structure(>{max_depth})")

        item = self.get_parent_folder(item_id=item_id)

        # if the item is root
        if item.parent is None:
            return chain

        chain.append(item)

        return self.get_parent_chain(item_id=item.parent.id, _chain=chain)

    def recursive_download_folder(
        self,
        folder_id: str,
        local_base_path: str,
        exclude_patterns: list[str] | None = None,
    ) -> None:
        """
        Recursively download all files from a SharePoint folder and its subfolders,
        excluding files or folders whose names match any pattern in exclude_patterns.

        Args:
            folder_id: The ID of the folder to start from (e.g., "root" or a folder ID).
            local_base_path: Local path to save files, will mirror SharePoint structure.
            exclude_patterns: List of substrings or regex patterns to exclude.
        """
        from pawfs.sharepoint_file import SharePointFile

        exclude_patterns = exclude_patterns or []
        contents = self.list_sharepoint_folder_contents(folder_id=folder_id)
        logger.info(
            f"Found file: {len(contents.files)} and folders: {len(contents.folders)} items under folder ID: {folder_id}"
        )

        # in case of folders
        for item in contents.folders:
            name = item.name
            item_id = item.id
            # Skip if name matches any exclude pattern
            if any(re.search(pattern, name) for pattern in exclude_patterns):
                logger.info(f"Excluded: {name}")
                continue

            subfolder_path = os.path.join(local_base_path, name)
            os.makedirs(subfolder_path, exist_ok=True)
            self.recursive_download_folder(
                folder_id=item_id,
                local_base_path=subfolder_path,
                exclude_patterns=exclude_patterns,
            )

        # in case of files
        for item in contents.files:
            name = item.name
            item_id = item.id
            # Skip if name matches any exclude pattern
            if any(re.search(pattern, name) for pattern in exclude_patterns):
                logger.info(f"Excluded: {name}")
                continue

            file_contents = SharePointFile(
                graph_connection=self.graph_connection, drive_id=self.drive_id
            ).download_file_to_memory_by_id(file_id=item_id)
            local_file_path = os.path.join(local_base_path, name)
            with open(local_file_path, "wb") as f:
                f.write(file_contents)
            logger.info(f"Downloaded file: {local_file_path}")
