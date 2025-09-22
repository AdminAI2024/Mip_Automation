# import streamlit as st
# import pandas as pd
# import os
# import time
# import glob
# import shutil
# import win32com.client as win32
# import json
# import speech_recognition as sr
# import re
# from datetime import datetime
# import subprocess
# def convert_xlsx_to_csv(excel_file, csv_file):
#     try:
#         import pythoncom
#         pythoncom.CoInitialize()
#         excel = win32.Dispatch("Excel.Application")
#         excel.Visible = False
#         workbook = excel.Workbooks.Open(excel_file)
#         workbook.SaveAs(csv_file, FileFormat=6)
#         workbook.Close(False)
#         excel.Quit()
#         return csv_file
#     except Exception as e:
#         st.error(f"Error converting to CSV: {e}")
#         return None
# def get_latest_downloaded_file():
#     download_path = os.path.expanduser(r"~\Downloads")
#     list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
#     if not list_of_files:
#         return None
#     latest_file = max(list_of_files, key=os.path.getctime)
#     renamed_file = os.path.join(download_path, "ExpandedGL.xlsx")
#     csv_file = renamed_file.replace(".xlsx", ".csv")
#     try:
#         for _ in range(5):
#             try:
#                 if os.path.exists(renamed_file):
#                     os.remove(renamed_file)
#                 shutil.move(latest_file, renamed_file)
#                 return convert_xlsx_to_csv(renamed_file, csv_file)
#             except PermissionError:
#                 time.sleep(1)
#         return None
#     except Exception as e:
#         st.error(f"Error processing file: {e}")
#         return None
# def get_latest_rectified_file():
#     download_path = os.path.expanduser(r"~\Downloads")
#     rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
#     return max(rectified_files, key=os.path.getctime) if rectified_files else None
# # --- Speech to Text Function ---
# def recognize_speech_once():
#     recognizer = sr.Recognizer()
#     st.info("Speak now (you have up to 40 seconds)...")
#     with sr.Microphone() as source:
#         recognizer.adjust_for_ambient_noise(source)
#         audio = recognizer.listen(source, phrase_time_limit=40)
#         try:
#             text = recognizer.recognize_google(audio)
#             return text
#         except sr.UnknownValueError:
#             st.warning("Sorry, could not understand your speech.")
#         except sr.RequestError as e:
#             st.error(f"Could not request results; {e}")
#     return ""
# # --- Extract Dates from Text ---
# def extract_dates_from_text(text):
#     date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
#     date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
#     date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
#     month_dict = {
#         'january': '01', 'february': '02', 'march': '03', 'april': '04',
#         'may': '05', 'june': '06', 'july': '07', 'august': '08',
#         'september': '09', 'october': '10', 'november': '11', 'december': '12'
#     }
#     extracted_dates = []
#     for match in re.finditer(date_pattern1, text, re.IGNORECASE):
#         day = match.group(1).zfill(2)
#         month = month_dict.get(match.group(2).lower(), '00')
#         year = match.group(3)
#         if month != '00':
#             extracted_dates.append(f"{day}/{month}/{year}")
#     for match in re.finditer(date_pattern2, text, re.IGNORECASE):
#         month = month_dict.get(match.group(1).lower(), '00')
#         day = match.group(2).zfill(2)
#         year = match.group(3)
#         if month != '00':
#             extracted_dates.append(f"{day}/{month}/{year}")
#     for match in re.finditer(date_pattern3, text):
#         day = match.group(1).zfill(2)
#         month = match.group(2).zfill(2)
#         year = match.group(3)
#         extracted_dates.append(f"{day}/{month}/{year}")
#     return list(set(extracted_dates))
# # --- Streamlit App ---
# st.title("MIP Automation Web App")
# st.subheader("Report Duration")
# if st.button("🎤 Input Dates via Voice"):
#     spoken_text = recognize_speech_once()
#     st.write("You said:", spoken_text)
#     extracted_dates = extract_dates_from_text(spoken_text)
#     if len(extracted_dates) < 2:
#         st.warning("Less than two dates detected. Please try again with clear 'From' and 'To' dates.")
#         st.stop()
#     else:
#         extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
#         date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
#         date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
#         st.success(f"Extracted Dates: From {date1} To {date4}")
#         with open("extracted_dates.json", "w") as json_file:
#             json.dump({"from": str(date1), "to": str(date4)}, json_file)
#         st.info("Automatically starting MIP Automation... Please wait.")
#         # st.text_area("Press Enter to start the automation...")
#         st.text("Starting automation...")
#         subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
#         st.success("Automation completed! Fetching the report file...")
#         time.sleep(150)  # Adjust as needed
#         latest_csv = get_latest_downloaded_file()
#         if latest_csv:                                                                  
#             st.session_state["latest_file"] = latest_csv
#             st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
#         else:
#             st.error("No report file found in Downloads!")
# # --- Show and Rectify CSV ---
# if "latest_file" in st.session_state:
#     st.subheader("Converted Report File")
#     latest_csv = st.session_state["latest_file"]
#     column_types = {"Grant Code": str}
#     try:
#         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
#         st.dataframe(df)
#     except Exception as e:
#         st.error(f"Error reading CSV file: {e}")
#     # if st.button("Rectify Report - Add 'NET' Column"):
#     st.info("Processing the report file...")
#     result = subprocess.run(["python", "process_csv.py", latest_csv], capture_output=True, text=True, encoding="utf-8", errors="ignore")
#     st.text(f"Process Output: {result.stdout}")
#     st.text(f"Process Errors: {result.stderr}")
#     if "Rectified file saved" in result.stdout or "Rectified file saved" in result.stderr:
#         st.success("Rectified file generated successfully!")
#         time.sleep(10)
#         rectified_file = get_latest_rectified_file()
#         if rectified_file:
#             st.session_state["rectified_file"] = rectified_file
#             st.success(f"Found latest rectified file: {os.path.basename(rectified_file)}")
#         else:
#             st.error("No rectified file found!")
#     else:
#         st.error("Error processing the file. Check console logs for details.")
#     if "rectified_file" in st.session_state:
#         with open(st.session_state["rectified_file"], "rb") as file:
#             st.download_button(
#                 label="Download Rectified File",
#                 data=file,
#                 file_name=os.path.basename(st.session_state["rectified_file"])
#             )










































import streamlit as st
import pandas as pd
import os
import time
import glob
import shutil
import win32com.client as win32
import json
import speech_recognition as sr
import re
from datetime import datetime
import subprocess

# --- Utility Functions ---
def convert_xlsx_to_csv(excel_file, csv_file):
    try:
        import pythoncom
        pythoncom.CoInitialize()
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        workbook = excel.Workbooks.Open(excel_file)
        workbook.SaveAs(csv_file, FileFormat=6)
        workbook.Close(False)
        excel.Quit()
        return csv_file
    except Exception as e:
        st.error(f"Error converting to CSV: {e}")
        return None

def get_latest_downloaded_file():
    download_path = os.path.expanduser(r"~\Downloads")
    list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
    if not list_of_files:
        return None
    latest_file = max(list_of_files, key=os.path.getctime)
    renamed_file = os.path.join(download_path, "ExpandedGL.xlsx")
    csv_file = renamed_file.replace(".xlsx", ".csv")
    try:
        for _ in range(5):
            try:
                if os.path.exists(renamed_file):
                    os.remove(renamed_file)
                shutil.move(latest_file, renamed_file)
                return convert_xlsx_to_csv(renamed_file, csv_file)
            except PermissionError:
                time.sleep(1)
        return None
    except Exception as e:
        st.error(f"Error processing file: {e}")
        return None

def get_latest_rectified_file():
    download_path = os.path.expanduser(r"~\Downloads")
    rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
    return max(rectified_files, key=os.path.getctime) if rectified_files else None

# --- Speech to Text Function ---
def recognize_speech_once():
    recognizer = sr.Recognizer()
    st.info("Speak now (you have up to 40 seconds)...")
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        audio = recognizer.listen(source, phrase_time_limit=40)
        try:
            text = recognizer.recognize_google(audio)
            return text
        except sr.UnknownValueError:
            st.warning("Sorry, could not understand your speech.")
        except sr.RequestError as e:
            st.error(f"Could not request results; {e}")
    return ""

# --- Extract Dates from Text ---
def extract_dates_from_text(text):
    date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
    date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
    date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
    month_dict = {
        'january': '01', 'february': '02', 'march': '03', 'april': '04',
        'may': '05', 'june': '06', 'july': '07', 'august': '08',
        'september': '09', 'october': '10', 'november': '11', 'december': '12'
    }
    extracted_dates = []
    for match in re.finditer(date_pattern1, text, re.IGNORECASE):
        day = match.group(1).zfill(2)
        month = month_dict.get(match.group(2).lower(), '00')
        year = match.group(3)
        if month != '00':
            extracted_dates.append(f"{day}/{month}/{year}")
    for match in re.finditer(date_pattern2, text, re.IGNORECASE):
        month = month_dict.get(match.group(1).lower(), '00')
        day = match.group(2).zfill(2)
        year = match.group(3)
        if month != '00':
            extracted_dates.append(f"{day}/{month}/{year}")
    for match in re.finditer(date_pattern3, text):
        day = match.group(1).zfill(2)
        month = match.group(2).zfill(2)
        year = match.group(3)
        extracted_dates.append(f"{day}/{month}/{year}")
    return list(set(extracted_dates))

# --- Streamlit App ---
st.title("MIP Automation Web App")

st.subheader("Select Dates for Manual Input")
st.write("#### From")
from_date = st.date_input("From Date", key="from_date")
st.write("#### To")
to_date = st.date_input("To Date", key="to_date")

# Three main buttons:
voice_input_clicked = st.button("Voice Input")
manual_input_clicked = st.button("Manual Input")
download_rectified_clicked = st.button("Download Rectified File")

# --- Voice Input Processing ---
if voice_input_clicked:
    spoken_text = recognize_speech_once()
    st.write("You said:", spoken_text)
    extracted_dates = extract_dates_from_text(spoken_text)
    if len(extracted_dates) < 2:
        st.warning("Less than two dates detected. Please try again with clear 'From' and 'To' dates.")
    else:
        extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
        date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
        date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
        st.success(f"Extracted Dates: From {date1} To {date4}")
        # Save dates to JSON
        with open("extracted_dates.json", "w") as json_file:
            json.dump({"from": str(date1), "to": str(date4)}, json_file)
        st.info("Starting MIP Automation... Please wait.")
        subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
        st.success("Automation completed! Fetching the report file...")
        time.sleep(150)  # Adjust delay as needed
        latest_csv = get_latest_downloaded_file()
        if latest_csv:
            st.session_state["latest_file"] = latest_csv
            st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
        else:
            st.error("No report file found in Downloads!")

# --- Manual Input Processing ---
if manual_input_clicked:
    if not from_date or not to_date:
        st.warning("Please select both 'From' and 'To' dates.")
    else:
        # Ensure 'From' <= 'To' if you want chronological order
        if from_date > to_date:
            st.warning("The 'From' date must be before or equal to the 'To' date.")
        else:
            st.success(f"Selected Dates: From {from_date} To {to_date}")
            # Save dates to JSON
            with open("extracted_dates.json", "w") as json_file:
                json.dump({"from": str(from_date), "to": str(to_date)}, json_file)
            st.info("Starting MIP Automation... Please wait.")
            subprocess.run(["python", "MIP_Automation.py", str(from_date), str(from_date), str(from_date), str(to_date)])
            st.success("Automation completed! Fetching the report file...")
            time.sleep(150)  # Adjust delay as needed
            latest_csv = get_latest_downloaded_file()
            if latest_csv:
                st.session_state["latest_file"] = latest_csv
                st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
            else:
                st.error("No report file found in Downloads!")

# --- Rectified File Download Button ---
if download_rectified_clicked:
    if "rectified_file" in st.session_state:
        with open(st.session_state["rectified_file"], "rb") as file:
            st.download_button(
                label="Download Rectified File",
                data=file,
                file_name=os.path.basename(st.session_state["rectified_file"])
            )
    else:
        st.error("No rectified file available. Please run the automation first.")
