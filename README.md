# File_Sync
Here I develop a Pythone code for real time data sync in Excel .
import os
import time
import threading
import ctypes
import pandas as pd

from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler


# ==========================================================
# FOLDER PATHS
# ==========================================================

LOCAL_FOLDER = r"\\192.168.0.113\user data\ERP\inv3 kinetic"

SERVER_FOLDER = r"\\192.168.0.113\user data\ERP\inv3 DMT"


# ==========================================================
# COLUMN MAPPING
# ==========================================================

LOCAL_PART = "Part No."
LOCAL_WHSE = "Prim. Whse"
LOCAL_BAY = "Bay / Line"
LOCAL_QTY = "Qty Transferred - Manual Entry"


SERVER_PART = "PartNum"
SERVER_FROM = "FromWarehouseCode"
SERVER_TO = "ToWarehouseCode"
SERVER_QTY = "TransferQty"



# ==========================================================
# GLOBAL
# ==========================================================

sync_timer = None
sync_lock = threading.Lock()

popup_shown = False



# ==========================================================
# GET LATEST EXCEL FILE
# ==========================================================

def get_latest_excel(folder):

    excel_files = []

    for file in os.listdir(folder):

        if file.lower().endswith(".xlsx"):

            full_path = os.path.join(
                folder,
                file
            )

            excel_files.append(
                full_path
            )


    if not excel_files:

        raise Exception(
            "No Excel file found in\n" + folder
        )


    latest_file = max(
        excel_files,
        key=os.path.getmtime
    )


    return latest_file



# ==========================================================
# READ EXCEL RETRY
# ==========================================================

def read_excel_retry(path):

    while True:

        try:

            return pd.read_excel(path)


        except PermissionError:

            print(
                "Waiting for file close..."
            )

            time.sleep(2)



# ==========================================================
# SAVE EXCEL RETRY
# ==========================================================

def save_excel_retry(df,path):

    global popup_shown


    while True:

        try:

            df.to_excel(
                path,
                index=False
            )

            popup_shown=False

            return


        except PermissionError:


            if not popup_shown:


                ctypes.windll.user32.MessageBoxW(

                    0,

                    "Server Excel file is open.\n\n"
                    "Please close it.\n"
                    "Sync will continue automatically.",

                    "File Locked",

                    0x30

                )


                popup_shown=True


            time.sleep(2)



# ==========================================================
# SYNC FUNCTION
# ==========================================================

def sync_files():


    with sync_lock:


        try:


            print("\n========================")
            print("SYNC START")
            print("========================")



            # GET LATEST FILES

            local_file = get_latest_excel(
                LOCAL_FOLDER
            )


            server_file = get_latest_excel(
                SERVER_FOLDER
            )


            print(
                "LOCAL:",
                local_file
            )


            print(
                "SERVER:",
                server_file
            )



            # READ FILES

            local_df = read_excel_retry(
                local_file
            )


            server_df = read_excel_retry(
                server_file
            )



            # CLEAN HEADERS

            local_df.columns = (
                local_df.columns
                .str.strip()
            )


            server_df.columns = (
                server_df.columns
                .str.strip()
            )



            # CLEAN KEYS


            for col in [
                LOCAL_PART,
                LOCAL_WHSE,
                LOCAL_BAY
            ]:

                local_df[col] = (
                    local_df[col]
                    .astype(str)
                    .str.strip()
                )



            for col in [
                SERVER_PART,
                SERVER_FROM,
                SERVER_TO
            ]:

                server_df[col] = (
                    server_df[col]
                    .astype(str)
                    .str.strip()
                )



            # DUPLICATE CHECK


            duplicate = local_df[
                local_df.duplicated(

                    subset=[
                        LOCAL_PART,
                        LOCAL_WHSE,
                        LOCAL_BAY
                    ],

                    keep=False
                )
            ]



            if not duplicate.empty:


                print(
                    "Duplicate Found"
                )


                ctypes.windll.user32.MessageBoxW(

                    0,

                    "Duplicate found:\n\n"
                    "Part No + Prim Whse + Bay Line",

                    "Duplicate Error",

                    0x10
                )


                return



            # CREATE LOOKUP


            qty_map={}


            for _,row in local_df.iterrows():


                key=(

                    row[LOCAL_PART],

                    row[LOCAL_WHSE],

                    row[LOCAL_BAY]

                )


                qty_map[key]=row[LOCAL_QTY]



            # UPDATE SERVER


            updated=0


            for index,row in server_df.iterrows():


                key=(

                    row[SERVER_PART],

                    row[SERVER_FROM],

                    row[SERVER_TO]

                )


                if key in qty_map:


                    server_df.at[
                        index,
                        SERVER_QTY
                    ] = qty_map[key]


                    updated +=1



            print(
                "Updated Rows:",
                updated
            )



            # SAVE


            save_excel_retry(

                server_df,

                server_file

            )



            print(
                "SYNC COMPLETE"
            )


        except Exception as e:


            print(
                "ERROR:",
                e
            )


            ctypes.windll.user32.MessageBoxW(

                0,

                str(e),

                "Sync Error",

                0x10

            )




# ==========================================================
# WATCH LOCAL FOLDER
# ==========================================================


class ExcelWatcher(FileSystemEventHandler):


    def on_modified(
        self,
        event
    ):


        global sync_timer


        if event.is_directory:

            return



        if event.src_path.lower().endswith(
            ".xlsx"
        ):


            print(
                "Excel Updated..."
            )



            if sync_timer:

                sync_timer.cancel()



            sync_timer = threading.Timer(

                3,

                sync_files

            )


            sync_timer.start()




# ==========================================================
# START
# ==========================================================


observer = Observer()


observer.schedule(

    ExcelWatcher(),

    LOCAL_FOLDER,

    recursive=False

)


observer.start()



print(
    "Watching Latest Local Excel File..."
)



try:

    while True:

        time.sleep(1)


except KeyboardInterrupt:

    observer.stop()



observer.join()
