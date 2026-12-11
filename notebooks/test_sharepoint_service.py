import marimo

__generated_with = "0.26.0"
app = marimo.App(width="medium")


@app.cell
def _():
    from pawfs import (
        logger,
        GraphClient,
        SharePointService,
        SharePointFolder,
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
    # get drive info by drive_id
    drive_info = SharePointService(conn).get_drive_info_by_drive_id(
        drive_id="b!RUt2oP_4TkC-_CWvoUNx68fBAJEFtTxEinZJRKEPP-DYmkAGsYbDR70aG3nMatWL"
    )
    logger.info(drive_info)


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
    # get_drives: gives back all drive under a given site
    drives = SharePointService(conn).get_drives(site_id=siteinfo.id)

    # get_drie: gives back site's default document library
    # drives = SharePointService(conn).get_drive(site_id=siteinfo.id)

    logger.info(drives)


@app.cell
def _(SharePointService, conn, logger, siteinfo):
    # get drive-id
    drive_id = SharePointService(conn).get_drive_id_by_weburl(
        site_id=siteinfo.id,
        web_url="https://budapestfph.sharepoint.com/sites/ai/Shared%20Documents",
    )

    logger.info(drive_id)
    return (drive_id,)


@app.cell
def _(SharePointFolder, conn, drive_id, logger):
    # list SharePoint folder
    folder_contents = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).list_sharepoint_folder_contents(folder_path="DEV_Data_pipeline_interim")

    logger.info(folder_contents)


if __name__ == "__main__":
    app.run()
