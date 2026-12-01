import marimo

__generated_with = "0.26.0"
app = marimo.App(width="medium")


@app.cell
def _():
    from datetime import datetime
    from pawfs import (
        logger,
        GraphClient,
        SharePointService,
        SharePointFolder,
        SharePointFile,
        get_secret,
    )


    return GraphClient, SharePointFolder, SharePointService, get_secret, logger


@app.cell
def _(GraphClient, get_secret):
    # REST API connection
    conn = GraphClient(
        tenant_id=get_secret(
            secret_name="AZURE_TENANT_ID",
        ),
        client_id=get_secret(
            secret_name="AZURE_CLIENT_ID",
        ),
        client_secret=get_secret(
            secret_name="AZURE_CLIENT_SECRET",
        ),
    )
    return (conn,)


@app.cell
def _(SharePointService, conn, logger):
    # SiteInfo by web url name
    siteinfo = SharePointService(conn).get_site_by_web_rel_url(
        hostname="budapestfph.sharepoint.com", url_name="ai"
    )
    logger.info(siteinfo)
    return (siteinfo,)


@app.cell
def _(SharePointService, conn, logger, siteinfo):
    # get drive id, it is necessary for a lot of requests
    drive_id = SharePointService(conn).get_drive_id_by_weburl(
        site_id=siteinfo.id,
        web_url="https://budapestfph.sharepoint.com/sites/ai/Shared%20Documents",
    )
    logger.info(drive_id)
    return (drive_id,)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # list folder contents
    # use "/" if you want list root folder
    folder_contents_root = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).list_sharepoint_folder_contents(folder_path="/")

    logger.info(folder_contents_root)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # list folder contents
    folder_contents_exact_folder = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).list_sharepoint_folder_contents(folder_path="/DEV_Data_pipeline_interim")

    logger.info(folder_contents_exact_folder)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # search folder with query
    # if response: 500 InternalServerError: An exception occurred, than the problem is on Microsoft side
    searched_folder = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).search_folder_w_query(
        folder_name="koltsegvetes"
    )
    logger.info(searched_folder)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # create folder
    response_create_folder = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).create_folder(
        parent_folder_id="01CLWSBQKL4W72XNIEWFGJLYRGIQJBAJXK",
        folder_name="create_test"
    )
    logger.info(response_create_folder)


@app.cell
def _():
    # delete folder
    """response_delete = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).delete_folder(
        folder_id="xxxx"
    )
    logger.info(response_delete)"""


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # get parent folder
    response_parent_folder = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).get_parent_folder(
        item_id="01CLWSBQJIWO724GG2CVDLFNAZ3ZLNX5H6"
    )
    logger.info(response_parent_folder)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # get parent folders until root
    response_all_parent = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).get_parent_chain(
        item_id="01CLWSBQO4GIVE4Q5SDNDJ5CCC5QI5FX5P"
    )

    logger.info(response_all_parent)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # resursive download folder
    response_recursive_download = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).recursive_download_folder(
        folder_id="01CLWSBQN3Y4NJSDBFIJEZZ3PTNBUJSEZR",
        local_base_path="/home/orban.nagy.z/projects/pawfs/data"
    )

    logger.info(response_recursive_download)


if __name__ == "__main__":
    app.run()
