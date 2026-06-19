import os
import time
import shutil
import pandas as pd
import tkinter as tk
from tkinter import scrolledtext
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# Folder paths
INPUT_FOLDER = r"D:\ExcelMigration\Input"
PROCESSED_FOLDER = r"D:\ExcelMigration\Processed"
REJECTED_FOLDER = r"D:\ExcelMigration\Rejected"
MASTER_FILE = r"D:\ExcelMigration\Master.xlsx"

# Create folders
os.makedirs(PROCESSED_FOLDER, exist_ok=True)
os.makedirs(REJECTED_FOLDER, exist_ok=True)

observer = None
log_box = None


def log(message):
    print(message)
    if log_box:
        log_box.insert(tk.END, message + "\n")
        log_box.see(tk.END)


class ExcelHandler(FileSystemEventHandler):
    def on_created(self, event):
        if event.src_path.endswith((".xlsx", ".xls")):
            time.sleep(2)
            process_file(event.src_path)


def process_file(file_path):
    try:
        log(f"Processing: {file_path}")

        # Read input file
        input_df = pd.read_excel(file_path)

        # Required columns
        required_columns = [
            "sn_sn", "sn_widevine", "sn_chipid", "sn_acs",
            "sn_acshexdata", "sn_version", "sn_hdcp14",
            "sn_hdcp22", "sn_wifimac", "sn_dac",
            "sn_pfid", "sn_youtubekey", "sn_mgkkey",
            "sn_macs_0_values"
        ]

        for col in required_columns:
            if col not in input_df.columns:
                log(f"ERROR: Missing column {col}")
                move_to_rejected(file_path)
                return

        # Map columns
        mapped_df = pd.DataFrame({
            "Part Number": "SDM-STB-FIG-00001",
            "Serial Number": input_df["sn_sn"],
            "WIDEVINE": input_df["sn_widevine"],
            "ChipId": input_df["sn_chipid"],
            "ACS": input_df["sn_acs"],
            "ACSHexData": input_df["sn_acshexdata"],
            "Version": input_df["sn_version"],
            "HDCP14": input_df["sn_hdcp14"],
            "HDCP22": input_df["sn_hdcp22"],
            "WiFiMac": input_df["sn_wifimac"],
            "DAC": input_df["sn_dac"],
            "PFID": input_df["sn_pfid"],
            "YoutubeKey": input_df["sn_youtubekey"],
            "MGKKey": input_df["sn_mgkkey"],
            "MAC": input_df["sn_macs_0_values"],
            "Work Order": ""
        })

        # Read master file
        if os.path.exists(MASTER_FILE):
            master_df = pd.read_excel(MASTER_FILE)
        else:
            master_df = pd.DataFrame()

        # Duplicate check
        if not master_df.empty and "Serial Number" in master_df.columns:
            existing_serials = master_df["Serial Number"].astype(str).tolist()
            new_serials = mapped_df["Serial Number"].astype(str).tolist()

            duplicates = set(new_serials).intersection(set(existing_serials))

            if duplicates:
                log("ERROR: Duplicate serial numbers found. File already migrated.")
                move_to_rejected(file_path)
                return

        # Append
        final_df = pd.concat([master_df, mapped_df], ignore_index=True)

        # Save
        final_df.to_excel(MASTER_FILE, index=False)

        # Move processed
        file_name = os.path.basename(file_path)
        shutil.move(file_path, os.path.join(PROCESSED_FOLDER, file_name))

        log("Migration completed successfully.")

    except Exception as e:
        log(f"Error: {str(e)}")
        move_to_rejected(file_path)


def move_to_rejected(file_path):
    try:
        file_name = os.path.basename(file_path)
        shutil.move(file_path, os.path.join(REJECTED_FOLDER, file_name))
        log("File moved to Rejected folder.")
    except Exception as e:
        log(f"Error moving file to Rejected: {str(e)}")


def start_watch():
    global observer
    event_handler = ExcelHandler()
    observer = Observer()
    observer.schedule(event_handler, INPUT_FOLDER, recursive=False)
    observer.start()
    log("Watching folder for new Excel files...")


def stop_watch():
    global observer
    if observer:
        observer.stop()
        observer.join()
        log("Watching stopped.")


# UI
root = tk.Tk()
root.title("Excel Migration Tool")
root.geometry("700x500")
root.resizable(False, False)

tk.Label(
    root,
    text="Excel Data Migration Tool",
    font=("Arial", 18, "bold")
).pack(pady=15)

tk.Label(root, text=f"Input Folder: {INPUT_FOLDER}", font=("Arial", 10)).pack()
tk.Label(root, text=f"Master File: {MASTER_FILE}", font=("Arial", 10)).pack(pady=5)

tk.Button(
    root,
    text="Start Watching",
    bg="green",
    fg="white",
    width=20,
    command=start_watch
).pack(pady=10)

tk.Button(
    root,
    text="Stop Watching",
    bg="red",
    fg="white",
    width=20,
    command=stop_watch
).pack(pady=5)

tk.Label(root, text="Migration Logs", font=("Arial", 12, "bold")).pack(pady=10)

log_box = scrolledtext.ScrolledText(root, width=80, height=18)
log_box.pack(padx=20)

root.mainloop()