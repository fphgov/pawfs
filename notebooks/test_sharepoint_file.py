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
        SharePointFile,
        SharePointFolder,
        get_secret,
    )

    import os
    import pandas as pd
    from zoneinfo import ZoneInfo

    return (
        GraphClient,
        SharePointFile,
        SharePointFolder,
        SharePointService,
        ZoneInfo,
        get_secret,
        logger,
        os,
        pd,
    )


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
def _(SharePointService, conn, drive_id, logger):
    # search file, folder by item_id
    resp_search_file_by_item_id = SharePointService(conn).search_item_by_item_id(
        drive_id=drive_id, item_id="01CLWSBQM56VXKJZKKZFF2CFKA6YMWBFQV"
    )
    logger.info(resp_search_file_by_item_id)


@app.cell
def _(SharePointFile, SharePointFolder, conn, drive_id, logger):
    # list folder contents
    folder_contents = SharePointFolder(
        graph_connection=conn, drive_id=drive_id
    ).list_sharepoint_folder_contents(folder_path="DEV_Data_pipeline_interim")

    logger.info(folder_contents)

    # download file to local
    destination_path=f'/home/orban.nagy.z/projects/pawfs/data/{folder_contents.files[0].name}'
    local_file_path = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).download_file_to_local(
        file_id=folder_contents.files[0].id,
        destination_path=destination_path
    )
    return (folder_contents,)


@app.cell
def _(SharePointFile, conn, drive_id, folder_contents, logger):
    # move file
    move_file_sharepoint = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).move_file(
        file_id=folder_contents.files[0].id,
        destination_folder_id="01CLWSBQLXSOBMNENIA5GJGAMKEUY3YML3"
    )
    logger.info(move_file_sharepoint)


@app.cell
def _(SharePointFile, conn, drive_id, folder_contents, logger):
    # read data from xlsx or csv to sheets and df
    # search for file in folder contents with file name to get file id
    file = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).get_searched_file_id_by_name(
        searched_file_name="name_mapping_export.csv",
        files=folder_contents.files
    )
    logger.info(file)
    sheets_or_df = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).read_table_from_sharepoint(
        file_id=file.id,
        file_type='csv'
    )
    logger.info(sheets_or_df)


@app.cell
def _(SharePointFile, SharePointFolder, conn, drive_id, logger, os):
    # search folder id
    folder_search = SharePointFolder(
        graph_connection=conn,
        drive_id=drive_id
    ).search_folder_w_query(
        folder_name='DEV_Data_pipeline_interim'
    )
    logger.info(folder_search)

    # upload with file_name
    response_upload_w_filename = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).upload_file(
        input_file_path='/home/orban.nagy.z/projects/pawfs/data/name_mapping_export.csv',
        parent_folder_id=folder_search[0].id,
        file_name=os.path.basename('/home/orban.nagy.z/projects/pawfs/data/name_mapping_export.csv')
    )
    logger.info(response_upload_w_filename)


@app.cell
def _(SharePointFile, conn, drive_id, folder, logger):
    # upload with file_id
    response_upload = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).upload_file(
        input_file_path='/home/orban.nagy.z/projects/pawfs/data/name_mapping_export.csv',
        parent_folder_id=folder[0].id,
        file_id="01CLWSBQKHDL5N6FDKNRGYW6QKNJNQ2GGH"
    )
    logger.info(response_upload)


@app.cell
def _(SharePointFile, conn, drive_id, logger, pd):
    # save df to sharepoint
    data = {
        "nev": ["Anna", "Bela", "Csilla", "David"],
        "kor": [25, 30, 28, 35],
        "varos": ["Budapest", "Debrecen", "Szeged", "Gyor"]
    }

    df = pd.DataFrame(data)

    response_df = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).save_df_to_sharepoint(
        df=df,
        file_name="test_df_to_csv.csv",
        sharepoint_folder_path="/DEV_Data_pipeline_interim/"
    )
    logger.info(response_df)


@app.cell
def _(SharePointFile, conn, drive_id, logger):
    # search file with query with exact match
    response_search_file = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).search_file_w_query(
        file_name="Szilvi gombja észrevételek.docx"
    )
    logger.info(response_search_file)


@app.cell
def _(SharePointFile, conn, drive_id, logger):
    # get latest file from SharePoint
    response_latest_file = SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).get_latest_file_from_sharepoint(
        folder_path="DEV_Data_pipeline_interim/koltsegvetes",
        file_pattern="KGR_intézményi_tény_"
    )

    logger.info(response_latest_file)


@app.cell
def _(SharePointFile, ZoneInfo, conn, drive_id, pd):
    # export to multiple sheet excel
    data_first = {
        "nev": ["Anna", "Bela", "Csilla", "David"],
        "kor": [25, 30, 28, 35],
        "varos": ["Budapest", "Debrecen", "Szeged", "Gyor"]
    }

    df_first_sheet = pd.DataFrame(data_first)

    data_second = {
        "nev": ["Zsuzsa", "Bela", "Csilla", "David"],
        "kor": [10, 30, 28, 35],
        "varos": ["Budapest", "Debrecen", "Szeged", "Gyor"]
    }

    df_second_sheet = pd.DataFrame(data_second)

    sheets = {'first_sheet': df_first_sheet, 'second_sheet': df_second_sheet}

    SharePointFile(
        graph_connection=conn,
        drive_id=drive_id
    ).export_to_multisheet_excel(
        sheets=sheets,
        file_name='multiple_sheets_teszt.xlsx',
        folder_path='/DEV_Data_pipeline_interim/koltsegvetes/ez_kell/',
        index=True,
        timestamp_format="%Y-%m-%d %H:%M:%S",
        tz=ZoneInfo("Europe/Budapest")
    )


if __name__ == "__main__":
    app.run()
