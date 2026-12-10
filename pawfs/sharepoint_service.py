"""SharePointService class"""

from pawfs.graph_client import GraphClient
from pawfs.models import SiteInfo, DriveInfo, File, Folder
from pawfs.log import logger


class SharePointService:
    """Service for managing SharePoint resources through Microsoft Graph.

    Provides high-level operations for working with SharePoint sites,
    document libraries, folders, and files using a GraphClient
    instance.

    Attributes:
        graph_connection (GraphClient): Authenticated Microsoft Graph
            API client used to perform requests.
    """

    def __init__(self, graph_connection: GraphClient):
        """Initialize the service with a Microsoft Graph client.

        Args:
            graph_connection (GraphClient): The client used to communicate with
                the Microsoft Graph API.
        """
        self.graph_connection = graph_connection

    def get_site_by_web_rel_url(self, hostname: str, url_name: str) -> SiteInfo:
        """Retrieve site-id and web-id by web relative url"""
        response = self.graph_connection.make_request(
            method="GET", endpoint=f"/sites/{hostname}:/sites/{url_name}"
        ).json()

        logger.info(response)

        return SiteInfo(
            description=response.get("description"),
            id=response.get("id", ""),
            name=response.get("name", ""),
            web_url=response.get("webUrl", ""),
            display_name=response.get("displayName", ""),
            site_collection=response.get("siteCollection", "").get("hostname", ""),
        )

    def get_drive(self, site_id: str) -> DriveInfo:
        """Retrieve the default document library (drive) for a SharePoint site.

        Calls the Microsoft Graph API `/sites/{site_id}/drive` endpoint
        and returns the site's default document library, typically
        "Documents" (Shared Documents).

        Args:
            site_id (str): Unique identifier of the SharePoint site.

        Returns:
            DriveInfo: Metadata of the SharePoint document library,
                including its ID, name, description, type, and URL.
        """
        response = self.graph_connection.make_request(
            method="GET", endpoint=f"/sites/{site_id}/drive"
        ).json()

        return DriveInfo(
            description=response.get("description", ""),
            id=response.get("id", ""),
            name=response.get("name", ""),
            web_url=response.get("webUrl", ""),
            drive_type=response.get("driveType", ""),
        )

    def get_drives(self, site_id: str) -> list[DriveInfo]:
        """Retrieve all document libraries (drives) for a SharePoint site.

        Calls the Microsoft Graph API `/sites/{site_id}/drives`
        endpoint and returns all document libraries available
        on the specified site.

        Args:
            site_id (str): Unique identifier of the SharePoint site.

        Returns:
            list[DriveInfo]: Information about all drives associated
                with the site.

        Raises:
            GraphApiError: If the Graph API request fails.
        """
        response = self.graph_connection.make_request(
            method="GET", endpoint=f"/sites/{site_id}/drives"
        ).json()

        drives = []

        for drive in response.get("value"):
            drives.append(
                DriveInfo(
                    description=drive.get("description", ""),
                    id=drive.get("id", ""),
                    name=drive.get("name", ""),
                    web_url=drive.get("webUrl", ""),
                    drive_type=drive.get("driveType", ""),
                )
            )

        return drives

    def get_drive_info_by_drive_id(self, drive_id: str) -> dict:
        """Retrieves drive information by its drive ID.

        Args:
            drive_id (str): The unique identifier of the drive.

        Returns:
            dict: The drive information returned by the Microsoft Graph API.
        """
        endpoint = f"/drives/{drive_id}"

        return self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).json()

    def get_drive_id_by_weburl(self, site_id: str, web_url: str) -> str | None:
        """Return the drive ID matching the specified web URL.

        Args:
            site_id (str): Unique identifier of the SharePoint site.
            web_url (str): Drive web URL to match.

        Returns:
            str | None: The matching drive ID, or None if no matching
                drive is found.
        """
        drives = self.get_drives(site_id=site_id)

        for drive in drives:
            return drive.id if drive.web_url == web_url else None

    def search_item_by_item_id(self, drive_id: str, item_id: str) -> File | Folder:
        """Retrieve a file or folder from a drive by its item ID.

        Args:
            drive_id (str): The ID of the drive containing the item.
            item_id (str): The ID of the item to retrieve.

        Returns:
            File | Folder: A File object if the item is a file, or a Folder
            object if the item is a folder.
        """
        endpoint = f"/drives/{drive_id}/items/{item_id}"

        response = self.graph_connection.make_request(method="GET", endpoint=endpoint)

        item = response.json()

        if "file" in item.keys():
            return File(name=item.get("name", ""), id=item.get("id", ""))

        if "folder" in item.keys():
            return Folder(name=item.get("name", ""), id=item.get("id", ""))
