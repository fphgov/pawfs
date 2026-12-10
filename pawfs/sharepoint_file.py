"""SharePointFile class"""

import requests
import os
import pandas as pd
from pawfs.graph_client import GraphClient
from pawfs.log import logger
from pawfs.models import File

from pawfs.utils import get_latest_dated_filename
from io import BytesIO
from typing import Any
from datetime import datetime, timezone, tzinfo


class SharePointFile:
    """Provides file operations for a specific SharePoint drive.

    This service encapsulates file-related operations such as
    uploading, downloading, searching, and managing files
    within a SharePoint document library.

    Attributes:
        graph_connection (GraphClient): Authenticated Microsoft
            Graph API client used to execute requests.
        drive_id (str): Identifier of the SharePoint drive
            (document library) on which file operations are performed.

    Class Attributes:
        SEARCH_PAGE_SIZE (int): Number of search results to
            retrieve per page when querying the Graph Search API.
    """

    SEARCH_PAGE_SIZE = 50

    def __init__(self, graph_connection: GraphClient, drive_id: str):
        """Initialize the service with a Microsoft Graph client and drive ID.

        Args:
            graph_connection (GraphClient): The client used to communicate with
                the Microsoft Graph API.
            drive_id (str): The unique identifier of the drive to operate on.
        """
        self.graph_connection = graph_connection
        self.drive_id = drive_id

    def get_file_by_path(self, file_path: str) -> File:
        """Retrieve a SharePoint file name and ID using its path.

        Args:
            file_path (str): Path to the file relative to the drive root.

        Returns:
            File: A File object containing the file name and its ID.
                The ID is an empty string if it is missing from the response.
        """
        file_path = file_path.strip("/")
        file_name = file_path.split("/")[-1]
        endpoint = f"/drives/{self.drive_id}/root:/{file_path}"

        response = self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).json()

        return File(file_name, response.get("id", ""))

    def copy_file_by_id(self, file_id: str, destination_folder_id: str) -> dict:
        """Copy a file to another folder within the same drive.

        Args:
            file_id (str): The unique identifier of the file to copy.
            destination_folder_id (str): The unique identifier of the destination
                folder.

        Returns:
            dict: The JSON response returned by the Graph API for the copy operation.
        """
        data = {
            "parentReference": {"id": destination_folder_id},
            "name": None,  # Keep the same name
        }
        endpoint = f"/drives/{self.drive_id}/items/{file_id}/copy"
        return self.graph_connection.make_request(
            method="POST", endpoint=endpoint, data=data
        ).json()

    def copy_file_by_path(self, file_path: str, destination_folder_path: str) -> dict:
        """Copy a SharePoint file to a destination folder using its path.

        Args:
            file_path (str): Path to the source file relative to the drive root.
            destination_folder_id (str): ID of the destination folder.

        Returns:
            dict: Response returned by the file copy operation.
        """
        from pawfs.sharepoint_folder import SharePointFolder

        file = self.get_file_by_filepath(file_path=file_path)

        folder = SharePointFolder(
            graph_connection=self.graph_connection, drive_id=self.drive_id
        ).get_folder_by_folderpath(folder_path=destination_folder_path)

        return self.copy_file_by_id(file_id=file.id, destination_folder_id=folder.id)

    def download_file_to_memory_by_id(self, file_id: str) -> Any:
        """Download the contents of a file from the drive without saving it to disk.

        Args:
            file_id (str): The unique identifier of the file to download.

        Returns:
            Any: The raw content of the downloaded file.
        """
        endpoint = f"/drives/{self.drive_id}/items/{file_id}/content"
        logger.info(endpoint)
        return self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).content

    def download_file_to_memory_by_path(self, file_path: str) -> Any:
        """Download a SharePoint file into memory using its path.

        Args:
            file_path (str): Path to the file relative to the drive root.

        Returns:
            Any: HTTP response containing the downloaded file content.
        """
        file_path = file_path.strip("/")
        endpoint = f"/drives/{self.drive_id}/root:/{file_path}:/content"
        return self.graph_connection.make_request(
            method="GET", endpoint=endpoint
        ).content

    def download_file_to_local_by_id(self, file_id: str, destination_path: str) -> str:
        """Download a file from a drive to a physical path."""
        contents = self.download_file_to_memory_by_id(file_id)
        with open(destination_path, "wb") as file:
            file.write(contents)
        return destination_path

    def download_file_to_local_by_path(
        self, file_path: str, destination_path: str
    ) -> str:
        """Download a file from a drive to a physical path."""
        file_path = file_path.strip("/")
        contents = self.download_file_to_memory_by_path(file_path=file_path)
        with open(destination_path, "wb") as file:
            file.write(contents)
        return destination_path

    def move_file_by_id(self, file_id: str, destination_folder_id: str) -> dict:
        """Move a file(by id) to a different folder within the same drive."""
        json = {"parentReference": {"id": destination_folder_id}}
        endpoint = f"/drives/{self.drive_id}/items/{file_id}"
        return self.graph_connection.make_request(
            method="PATCH", endpoint=endpoint, json=json
        ).json()

    def move_file_by_path(self, file_path: str, destination_folder_path: str) -> dict:
        """Move a file(by path) to a different folder within the same drive."""
        from pawfs.sharepoint_folder import SharePointFolder

        destination_folder_path = SharePointFolder(
            graph_connection=self.graph_connection, drive_id=self.drive_id
        ).get_folder_by_path(folder_path=destination_folder_path)
        json = {"parentReference": {"id": destination_folder_path.id}}

        file_path = file_path.strip("/")
        endpoint = f"/drives/{self.drive_id}/root:/{file_path}:"

        return self.graph_connection.make_request(
            method="PATCH", endpoint=endpoint, json=json
        ).json()

    def read_table_from_sharepoint_by_id(
        self, file_id: str, file_type: str, **kwargs
    ) -> Any:
        """Reads a file from SharePoint and returns it as a DataFrame or a dictionary of DataFrames.
        Supports .xlsx and .csv

        Args:
            sp_conn (connector.SharepointConnector): The SharePoint connection instance.
            drive_id (str): The ID of the SharePoint drive.
            file_id (str): The ID of the file to read.
            file_type (str): The type of the file to read ("xlsx" or "csv"). Defaults to "xlsx".
            **kwargs: Additional keyword arguments passed to pd.read_excel or pd.read_csv.
        Returns:
            pd.DataFrame or dict: If file_type is "xlsx", returns a dictionary of DataFrames (sheets).
                                If file_type is "csv", returns a single DataFrame.
        """
        file_contents = self.download_file_to_memory_by_id(file_id=file_id)

        with BytesIO(file_contents) as buffer:
            if file_type == "xlsx":
                sheets = pd.read_excel(
                    buffer,
                    # use kwargs with defaults
                    sheet_name=kwargs.pop("sheet_name", None),
                    header=kwargs.pop("header", None),
                    decimal=kwargs.pop("decimal", ","),
                    engine=kwargs.pop("engine", "openpyxl"),
                    **kwargs,
                )
                logger.info(f"Read {len(sheets)} sheets from file ID: {file_id}")
                return sheets
            if file_type == "csv":
                df = pd.read_csv(
                    buffer,
                    # use kwargs with defaults
                    sep=kwargs.pop("sep", ";"),
                    decimal=kwargs.pop("decimal", ","),
                    encoding=kwargs.pop("encoding", "utf-8-sig"),
                    **kwargs,
                )
                logger.info(f"Read CSV file ID: {file_id}")
                return df
            raise ValueError("Unsupported file type. Use 'xlsx' or 'csv'.")

    def read_table_from_sharepoint_by_path(
        self, file_path: str, file_type: str, **kwargs
    ) -> Any:
        """Reads a file from SharePoint and returns it as a DataFrame or a dictionary of DataFrames.
        Supports .xlsx and .csv

        Args:
            sp_conn (connector.SharepointConnector): The SharePoint connection instance.
            drive_id (str): The ID of the SharePoint drive.
            file_path (str): The SharePoint path of the file to read.
            file_type (str): The type of the file to read ("xlsx" or "csv"). Defaults to "xlsx".
            **kwargs: Additional keyword arguments passed to pd.read_excel or pd.read_csv.
        Returns:
            pd.DataFrame or dict: If file_type is "xlsx", returns a dictionary of DataFrames (sheets).
                                If file_type is "csv", returns a single DataFrame.
        """
        file = self.get_file_by_path(file_path=file_path)
        file_contents = self.download_file_to_memory_by_path(file_path=file_path)

        with BytesIO(file_contents) as buffer:
            if file_type == "xlsx":
                sheets = pd.read_excel(
                    buffer,
                    # use kwargs with defaults
                    sheet_name=kwargs.pop("sheet_name", None),
                    header=kwargs.pop("header", None),
                    decimal=kwargs.pop("decimal", ","),
                    engine=kwargs.pop("engine", "openpyxl"),
                    **kwargs,
                )
                logger.info(f"Read {len(sheets)} sheets from file ID: {file.id}")
                return sheets
            if file_type == "csv":
                df = pd.read_csv(
                    buffer,
                    # use kwargs with defaults
                    sep=kwargs.pop("sep", ";"),
                    decimal=kwargs.pop("decimal", ","),
                    encoding=kwargs.pop("encoding", "utf-8-sig"),
                    **kwargs,
                )
                logger.info(f"Read CSV file ID: {file.id}")
                return df
            raise ValueError("Unsupported file type. Use 'xlsx' or 'csv'.")

    def upload_file_content(
        self,
        file_contents,
        parent_folder_id: str | None,
        file_name: str | None = None,
        file_id: str | None = None,
    ) -> requests.Response:
        """If file_id is added than the exist file will be replaced.
        If file_name is added than new file will be uploaded.
        """
        if file_id:
            endpoint = f"/drives/{self.drive_id}/items/{file_id}/content"

        if file_name:
            endpoint = f"/drives/{self.drive_id}/items/{parent_folder_id}:/{file_name}:/content"

        headers = {"Content-Type": "text/plain"}

        return self.graph_connection.make_request(
            method="PUT", endpoint=endpoint, data=file_contents, headers=headers
        )

    def upload_file(
        self,
        input_file_path: str,
        parent_folder_id: str | None,
        file_id: str | None = None,
        file_name: str | None = None,
    ) -> requests.Response:
        """Upload a local file to the current SharePoint drive.

        Uploads the file located at the specified local path. If a file ID is
        provided, the existing file is replaced. Otherwise, a new file is uploaded
        to the specified parent folder.

        Args:
            input_file_path (str): Path to the local file to upload.
            file_id (str | None): ID of the existing file to replace. If None,
                a new file is uploaded.
            parent_folder_id (str | None): ID of the destination folder for a new
                file.
            file_name (str | None): Name to use for the uploaded file.

        Returns:
            requests.Response: The HTTP response returned by the Graph API.
        """
        if file_name:
            with open(input_file_path, "rb") as file:
                response = self.upload_file_content(
                    file_contents=file,
                    parent_folder_id=parent_folder_id,
                    file_name=file_name,
                )
            logger.info(response)
            return response

        if file_id:
            with open(input_file_path, "rb") as file:
                file_name = os.path.basename(input_file_path)
                response = self.upload_file_content(
                    file_contents=file,
                    parent_folder_id=parent_folder_id,
                    file_id=file_id,
                )
            logger.info(response)
            return response

    def save_file_contents(self, file_contents: bytes, destination_path: str) -> dict:
        """Upload file contents (text or binary) to a specific path in a SharePoint drive."""
        endpoint = f"/drives/{self.drive_id}/root:/{destination_path}:/content"
        headers = {"Content-Type": "application/octet-stream"}

        # Use data= for binary, not json= !!
        response = self.graph_connection.make_request(
            method="PUT", endpoint=endpoint, headers=headers, data=file_contents
        )
        return response.json()

    def save_df_to_sharepoint(
        self,
        df: pd.DataFrame,
        file_name: str,
        sharepoint_folder_path: str,
        index=True,
    ) -> None:
        """Saves a DataFrame to SharePoint as a .csv or .xlsx file.

        Args:
            sp_conn (connector.SharepointConnector): The SharePoint connection instance.
            df (pd.DataFrame): The DataFrame to save.
            file_name (str): The name of the file to create.
            folder_path (str): The path to the folder in SharePoint.
            index (bool): Whether to include the DataFrame index in the saved file. Defaults to True.
        """
        with BytesIO() as buffer:
            if file_name.endswith(".xlsx"):
                # this is untested. probably needs pd.ExcelWriter() context manager.
                df.to_excel(buffer, index=index, engine="openpyxl")
            elif file_name.endswith(".csv"):
                df.to_csv(
                    buffer, sep=";", decimal=",", index=index, encoding="utf-8-sig"
                )
            else:
                raise ValueError(
                    "Unsupported file format. Use .xlsx or .csv in your filename!"
                )

            buffer.seek(0)
            logger.info(f"Saving {file_name} to SharePoint: {sharepoint_folder_path}")
            path_to_file = f"{sharepoint_folder_path.strip('/')}/{file_name}"
            response = self.save_file_contents(
                file_contents=buffer.getvalue(),
                destination_path=path_to_file,
            )
            logger.info(f"Saved {file_name} to SharePoint: {sharepoint_folder_path}")
            logger.info(response)

    def get_file_id_by_name(
        self, searched_file_name: str, files: list[File]
    ) -> File | None:
        """Searched by given file_name by user"""
        for file in files:
            if file.name.upper() == searched_file_name.upper():
                return file

    def get_file_name_by_id(
        self, searched_file_id: str, files: list[File]
    ) -> File | None:
        """Searched by given file_name by user"""
        for file in files:
            if file.id == searched_file_id:
                return file

    def build_kql(self, file_name: str) -> str:
        """Build a KQL query for searching folders by name.

        Args:
            file_name (str): Folder name to search for. DO NOT use
            urllib.parse.quote function because it will change the characters in
            file name for instance white space to %20 and macron and won't be
            able to find the exact file with it's name.

        Returns:
            str: KQL query string suitable for Microsoft Graph
                Search API requests.
        """
        safe = file_name.replace('"', '\\"')
        return f'(FileName:"{safe}" OR Title:"{safe}" AND IsContainer:true)'

    def search_file_w_query(self, file_name: str) -> list[File]:
        """Search for files by name using the Microsoft Graph Search API.

        Executes a KQL-based search query against drive items and
        collects all matching results across pages. The final result
        set is filtered to include only files whose name exactly
        matches the specified file name (case-insensitive).

        Args:
            file_name (str): Exact file name to search for.

        Returns:
            list[File]: A list of matching files containing their
                names and identifiers.
        """
        logger.info(file_name)
        endpoint = "/search/query"

        files = []
        start = 0

        while True:
            body = {
                "requests": [
                    {
                        "entityTypes": ["driveItem"],
                        "query": {"queryString": self.build_kql(file_name=file_name)},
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
                files.append(hit["resource"])

            if not container.get("moreResultsAvailable"):
                break

            start += self.SEARCH_PAGE_SIZE

        return [
            File(file.get("name", ""), file.get("id", ""))
            for file in files
            if file.get("name", "").casefold() == file_name.casefold()
        ]

    def get_latest_file_from_sharepoint(
        self, folder_path: str, file_pattern
    ) -> tuple[str | None, str | None]:
        """
        Get the name and id of the latest version of a file from SharePoint that matches the given pattern.
        This function does not handle downloads!

        Args:
            folder_path: The path to the folder in SharePoint. (Do NOT use '/' at the end of path!)
            file_pattern: The pattern to match the file name (simple substring match).
        """
        from pawfs.sharepoint_folder import SharePointFolder

        # list folder
        folder_contents = SharePointFolder(
            graph_connection=self.graph_connection, drive_id=self.drive_id
        ).list_sharepoint_folder_contents(folder_path=folder_path)

        # get files
        files = folder_contents.files

        # filter for the matching files: get the latest
        matching_files = {
            file.name: file.id
            for file in files
            if file_pattern in file.name
            and (file.name.endswith(".csv") or file.name.endswith(".xlsx"))
        }
        # get the one with the latest date
        latest_name = get_latest_dated_filename(matching_files.keys())
        latest_id = matching_files.get(latest_name)
        return (latest_name, latest_id)

    def export_to_multisheet_excel(
        self,
        sheets: dict[str, pd.DataFrame],
        file_name: str,
        folder_path: str,
        index: bool = False,
        timestamp_format: str | None = None,
        tz: tzinfo | None = None,
    ) -> str:
        """Write several DataFrames into one .xlsx workbook and upload it to SharePoint.

        The workbook is built in memory (never touches local disk) and uploaded
        via ``sp_conn.save_file_contents`` to ``<folder_path>/<file_name>``.

        Args:
            sheets: Mapping of sheet name -> DataFrame, written in dict order.
                Excel limits sheet names to 31 characters and forbids ``[]:*?/\\``.
            file_name: File name including ``.xlsx``. The caller decides the
                name; if the file should be labelled with the period it covers
                (rather than when it was produced), put that in here.
            folder_path: Folder inside the drive, e.g. ``"Reports/2026"``.
            index: Whether to write the DataFrame index. Defaults to False.
            timestamp_format: Optional ``strftime`` pattern. When given, the
                current time formatted with it is inserted before the extension:
                ``report.xlsx`` -> ``report_2026-10-22T14-05-09.xlsx``. Useful
                when every run should produce a distinct file.
            tz: Zone for that timestamp. Defaults to UTC.

        Returns:
            The destination path inside the drive.
        """
        if not sheets:
            raise ValueError("export_to_multisheet_excel needs at least one sheet")
        if not file_name.endswith(".xlsx"):
            raise ValueError(f"file_name must end with .xlsx, got {file_name!r}")
        if timestamp_format:
            stamp = datetime.now(tz or timezone.utc).strftime(timestamp_format)
            fromatted_stamp = stamp.replace(" ", "_").replace(":", "-")
            file_name = f"{file_name[:-5]}_{fromatted_stamp}.xlsx"

        path_to_file = f"{folder_path.strip('/')}/{file_name}"

        with BytesIO() as buffer:
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                for sheet_name, df in sheets.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=index)
            logger.info(f"Saving {path_to_file} to SharePoint")
            self.save_file_contents(
                file_contents=buffer.getvalue(),
                destination_path=path_to_file,
            )

        logger.info(
            f"Saved {path_to_file} to SharePoint",
            extra={
                "method": "export_to_excel",
                "rows": sum(len(d) for d in sheets.values()),
            },
        )

        return path_to_file
