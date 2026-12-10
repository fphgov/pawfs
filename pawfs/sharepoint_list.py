"""SharePointList class"""

from pawfs.graph_client import GraphClient


class SharePointList:
    """Service for managing SharePoint lists through Microsoft Graph.

    Provides methods for working with lists and list items within
    a specific SharePoint site using the Microsoft Graph API.

    Attributes:
        graph_connection (GraphClient): Authenticated Microsoft Graph
            API client used to execute requests.
        site_id (str): Identifier of the SharePoint site where list
            operations are performed.
    """

    def __init__(self, graph_connection: GraphClient, site_id: str) -> None:
        """Initialize the service with a Microsoft Graph client and site ID.

        Args:
            graph_connection (GraphClient): The client used to communicate with
                the Microsoft Graph API.
            site_id (str): The unique identifier of the SharePoint site to operate on.
        """
        self.graph_connection = graph_connection
        self.site_id = site_id

    def get_lists(self, site_id: str) -> dict:
        """Retrieve the lists available in a SharePoint site."""
        return self.graph_connection.make_request(
            method="GET", endpoint=f"/sites/{site_id}/lists"
        ).json()

    def get_list_items(self, site_id: str, list_id: str) -> dict:
        """Retrieve items from a specific list in a SharePoint site, including fields."""
        endpoint = f"/sites/{site_id}/lists/{list_id}/items?expand=fields"
        return self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).json()
