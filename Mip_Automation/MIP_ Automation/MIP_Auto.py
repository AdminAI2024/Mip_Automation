# # # import streamlit as st
# # # import pandas as pd
# # # import os
# # # import time
# # # import glob
# # # import shutil
# # # import win32com.client as win32
# # # import json
# # # import re
# # # from datetime import datetime
# # # import subprocess
# # # def convert_xlsx_to_csv(excel_file, csv_file):
# # #     try:
# # #         import pythoncom
# # #         pythoncom.CoInitialize()
# # #         excel = win32.Dispatch("Excel.Application")
# # #         excel.Visible = False
# # #         workbook = excel.Workbooks.Open(excel_file)
# # #         workbook.SaveAs(csv_file, FileFormat=6)
# # #         workbook.Close(False)
# # #         excel.Quit()
# # #         return csv_file
# # #     except Exception as e:
# # #         st.error(f"Error converting to CSV: {e}")
# # #         return None
# # # def get_latest_downloaded_file():
# # #     download_path = os.path.expanduser(r"~\Downloads")
# # #     list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
# # #     if not list_of_files:
# # #         return None
# # #     latest_file = max(list_of_files, key=os.path.getctime)
# # #     renamed_file = os.path.join(download_path, "ExpandedGL.xlsx")
# # #     csv_file = renamed_file.replace(".xlsx", ".csv")
# # #     try:
# # #         for _ in range(5):
# # #             try:
# # #                 if os.path.exists(renamed_file):
# # #                     os.remove(renamed_file)
# # #                 shutil.move(latest_file, renamed_file)
# # #                 return convert_xlsx_to_csv(renamed_file, csv_file)
# # #             except PermissionError:
# # #                 time.sleep(1)
# # #         return None
# # #     except Exception as e:
# # #         st.error(f"Error processing file: {e}")
# # #         return None
# # # def get_latest_rectified_file():
# # #     download_path = os.path.expanduser(r"~\Downloads")
# # #     rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
# # #     return max(rectified_files, key=os.path.getctime) if rectified_files else None
# # # def extract_dates_from_text(text):
# # #     date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
# # #     date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
# # #     date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
# # #     month_dict = {
# # #         'january': '01', 'february': '02', 'march': '03', 'april': '04',
# # #         'may': '05', 'june': '06', 'july': '07', 'august': '08',
# # #         'september': '09', 'october': '10', 'november': '11', 'december': '12'
# # #     }
# # #     extracted_dates = []
# # #     for match in re.finditer(date_pattern1, text, re.IGNORECASE):
# # #         day = match.group(1).zfill(2)
# # #         month = month_dict.get(match.group(2).lower(), '00')
# # #         year = match.group(3)
# # #         if month != '00':
# # #             extracted_dates.append(f"{day}/{month}/{year}")
# # #     for match in re.finditer(date_pattern2, text, re.IGNORECASE):
# # #         month = month_dict.get(match.group(1).lower(), '00')
# # #         day = match.group(2).zfill(2)
# # #         year = match.group(3)
# # #         if month != '00':
# # #             extracted_dates.append(f"{day}/{month}/{year}")
# # #     for match in re.finditer(date_pattern3, text):
# # #         day = match.group(1).zfill(2)
# # #         month = match.group(2).zfill(2)
# # #         year = match.group(3)
# # #         extracted_dates.append(f"{day}/{month}/{year}")
# # #     return list(set(extracted_dates))
# # # st.title("MIP Automation Web App")
# # # st.subheader("Report Duration")
# # # prompt_input = st.text_input("Enter your prompt (e.g., 'Generate reports from 01/10/2020 and 30/09/2021')")
# # # if st.button("Extract Dates & Generate Report"):
# # #     if prompt_input:
# # #         st.write("Your prompt:", prompt_input)
# # #         extracted_dates = extract_dates_from_text(prompt_input)
# # #         if len(extracted_dates) < 2:
# # #             st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
# # #             st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
# # #             st.stop()
# # #         else:
# # #             extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
# # #             date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
# # #             date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
# # #             st.success(f"Extracted Dates: From {date1} To {date4}")
# # #             with open("extracted_dates.json", "w") as json_file:
# # #                 json.dump({"from": str(date1), "to": str(date4)}, json_file)
# # #             st.info("Automatically starting MIP Automation... Please wait.")
# # #             subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
# # #             st.success("Automation completed! Fetching the report file...")
# # #             time.sleep(150)  # Adjust as needed
# # #             latest_csv = get_latest_downloaded_file()
# # #             if latest_csv:
# # #                 st.session_state["latest_file"] = latest_csv
# # #                 st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
# # #             else:
# # #                 st.error("No report file found in Downloads!")
# # #     else:
# # #         st.warning("Please enter a prompt with dates first.")
# # # if "latest_file" in st.session_state:
# # #     st.subheader("Converted Report File")
# # #     latest_csv = st.session_state["latest_file"]
# # #     column_types = {"Grant Code": str}
# # #     try:
# # #         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
# # #         st.dataframe(df)
# # #     except Exception as e:
# # #         st.error(f"Error reading CSV file: {e}")
# # #     st.info("Processing the report file...")
# # #     result = subprocess.run(["python", "process_csv.py", latest_csv], capture_output=True, text=True, encoding="utf-8", errors="ignore")
# # #     st.text(f"Process Output: {result.stdout}")
# # #     st.text(f"Process Errors: {result.stderr}")
# # #     if "Rectified file saved" in result.stdout or "Rectified file saved" in result.stderr:
# # #         st.success("Rectified file generated successfully!")
# # #         time.sleep(10)
# # #         rectified_file = get_latest_rectified_file()
# # #         if rectified_file:
# # #             st.session_state["rectified_file"] = rectified_file
# # #             st.success(f"Found latest rectified file: {os.path.basename(rectified_file)}")                   
# # #         else:
# # #             st.error("No rectified file found!")
# # #     else:
# # #         st.error("Error processing the file. Check console logs for details.")
# # #     if "rectified_file" in st.session_state:
# # #         with open(st.session_state["rectified_file"], "rb") as file:
# # #             st.download_button(
# # #                 label="Download Rectified File",
# # #                 data=file,
# # #                 file_name=os.path.basename(st.session_state["rectified_file"])
# # #             )




























































# # # import streamlit as st
# # # import pandas as pd
# # # import os
# # # import time
# # # import glob
# # # import shutil
# # # import win32com.client as win32
# # # import json
# # # import re
# # # from datetime import datetime
# # # import subprocess

# # # def convert_xlsx_to_csv(excel_file, csv_file):
# # #     try:
# # #         import pythoncom
# # #         pythoncom.CoInitialize()
# # #         excel = win32.Dispatch("Excel.Application")
# # #         excel.Visible = False
# # #         workbook = excel.Workbooks.Open(excel_file)
# # #         workbook.SaveAs(csv_file, FileFormat=6)
# # #         workbook.Close(False)
# # #         excel.Quit()
# # #         return csv_file
# # #     except Exception as e:
# # #         st.error(f"Error converting to CSV: {e}")
# # #         return None

# # # def get_latest_downloaded_file():
# # #     download_path = os.path.expanduser(r"~\Downloads")
# # #     list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
# # #     if not list_of_files:
# # #         return None
# # #     latest_file = max(list_of_files, key=os.path.getctime)
# # #     renamed_file = os.path.join(download_path, "ExpandedGL.xlsx")
# # #     csv_file = renamed_file.replace(".xlsx", ".csv")
# # #     try:
# # #         for _ in range(5):
# # #             try:
# # #                 if os.path.exists(renamed_file):
# # #                     os.remove(renamed_file)
# # #                 shutil.move(latest_file, renamed_file)
# # #                 return convert_xlsx_to_csv(renamed_file, csv_file)
# # #             except PermissionError:
# # #                 time.sleep(1)
# # #         return None
# # #     except Exception as e:
# # #         st.error(f"Error processing file: {e}")
# # #         return None

# # # def get_latest_rectified_file():
# # #     download_path = os.path.expanduser(r"~\Downloads")
# # #     rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
# # #     return max(rectified_files, key=os.path.getctime) if rectified_files else None

# # # def extract_dates_from_text(text):
# # #     date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
# # #     date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
# # #     date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
# # #     month_dict = {
# # #         'january': '01', 'february': '02', 'march': '03', 'april': '04',
# # #         'may': '05', 'june': '06', 'july': '07', 'august': '08',
# # #         'september': '09', 'october': '10', 'november': '11', 'december': '12'
# # #     }
# # #     extracted_dates = []
# # #     for match in re.finditer(date_pattern1, text, re.IGNORECASE):
# # #         day = match.group(1).zfill(2)
# # #         month = month_dict.get(match.group(2).lower(), '00')
# # #         year = match.group(3)
# # #         if month != '00':
# # #             extracted_dates.append(f"{day}/{month}/{year}")
# # #     for match in re.finditer(date_pattern2, text, re.IGNORECASE):
# # #         month = month_dict.get(match.group(1).lower(), '00')
# # #         day = match.group(2).zfill(2)
# # #         year = match.group(3)
# # #         if month != '00':
# # #             extracted_dates.append(f"{day}/{month}/{year}")
# # #     for match in re.finditer(date_pattern3, text):
# # #         day = match.group(1).zfill(2)
# # #         month = match.group(2).zfill(2)
# # #         year = match.group(3)
# # #         extracted_dates.append(f"{day}/{month}/{year}")
# # #     return list(set(extracted_dates))

# # # st.title("MIP Automation Web App")
# # # st.subheader("Report Duration")
# # # prompt_input = st.text_input("Enter your prompt (e.g., 'Generate reports from 01/10/2020 and 30/09/2021')")

# # # if st.button("Extract Dates & Generate Report"):
# # #     if prompt_input:
# # #         st.write("Your prompt:", prompt_input)
# # #         extracted_dates = extract_dates_from_text(prompt_input)
# # #         if len(extracted_dates) < 2:
# # #             st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
# # #             st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
# # #             st.stop()
# # #         else:
# # #             extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
# # #             date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
# # #             date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
# # #             st.success(f"Extracted Dates: From {date1} To {date4}")
# # #             with open("extracted_dates.json", "w") as json_file:
# # #                 json.dump({"from": str(date1), "to": str(date4)}, json_file)
# # #             st.info("Automatically starting MIP Automation... Please wait.")
# # #             # Launch the automation script and pass the dates as parameters.
# # #             subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
# # #             st.success("Automation completed! Fetching the report file...")
# # #             time.sleep(150)  # Adjust wait time as needed
# # #             latest_csv = get_latest_downloaded_file()
# # #             if latest_csv:
# # #                 st.session_state["latest_file"] = latest_csv
# # #                 st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
# # #             else:
# # #                 st.error("No report file found in Downloads!")
# # #     else:
# # #         st.warning("Please enter a prompt with dates first.")

# # # if "latest_file" in st.session_state:
# # #     st.subheader("Converted Report File")
# # #     latest_csv = st.session_state["latest_file"]
# # #     column_types = {"Grant Code": str}
# # #     try:
# # #         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
# # #         st.dataframe(df)
# # #     except Exception as e:
# # #         st.error(f"Error reading CSV file: {e}")
# # #     st.info("Processing the report file...")
# # #     result = subprocess.run(["python", "process_csv.py", latest_csv], capture_output=True, text=True, encoding="utf-8", errors="ignore")
# # #     st.text(f"Process Output: {result.stdout}")
# # #     st.text(f"Process Errors: {result.stderr}")
# # #     if "Rectified file saved" in result.stdout or "Rectified file saved" in result.stderr:
# # #         st.success("Rectified file generated successfully!")
# # #         time.sleep(10)
# # #         rectified_file = get_latest_rectified_file()
# # #         if rectified_file:
# # #             st.session_state["rectified_file"] = rectified_file
# # #             st.success(f"Found latest rectified file: {os.path.basename(rectified_file)}")
# # #         else:
# # #             st.error("No rectified file found!")
# # #     else:
# # #         st.error("Error processing the file. Check console logs for details.")
# # #     if "rectified_file" in st.session_state:
# # #         with open(st.session_state["rectified_file"], "rb") as file:
# # #             st.download_button(
# # #                 label="Download Rectified File",
# # #                 data=file,
# # #                 file_name=os.path.basename(st.session_state["rectified_file"])
# # #             )





















































# # import streamlit as st
# # import pandas as pd
# # import os
# # import time
# # import glob
# # import shutil
# # import win32com.client as win32
# # import json
# # import re
# # from datetime import datetime
# # import subprocess

# # def convert_xlsx_to_csv(excel_file, csv_file):
# #     try:
# #         import pythoncom
# #         pythoncom.CoInitialize()
# #         excel = win32.Dispatch("Excel.Application")
# #         excel.Visible = False
# #         workbook = excel.Workbooks.Open(excel_file)
# #         workbook.SaveAs(csv_file, FileFormat=6)
# #         workbook.Close(False)
# #         excel.Quit()
# #         return csv_file
# #     except Exception as e:
# #         st.error(f"Error converting to CSV: {e}")
# #         return None

# # def get_latest_downloaded_file():
# #     download_path = os.path.expanduser(r"~\Downloads")
# #     list_of_files = glob.glob(os.path.join(download_path, "*.xlsx"))
# #     if not list_of_files:
# #         return None
# #     latest_file = max(list_of_files, key=os.path.getctime)
# #     renamed_file = os.path.join(download_path, "ExpandedGL.xlsx")
# #     csv_file = renamed_file.replace(".xlsx", ".csv")
# #     try:
# #         for _ in range(5):
# #             try:
# #                 if os.path.exists(renamed_file):
# #                     os.remove(renamed_file)
# #                 shutil.move(latest_file, renamed_file)
# #                 return convert_xlsx_to_csv(renamed_file, csv_file)
# #             except PermissionError:
# #                 time.sleep(1)
# #         return None
# #     except Exception as e:
# #         st.error(f"Error processing file: {e}")
# #         return None

# # def get_latest_rectified_file():
# #     download_path = os.path.expanduser(r"~\Downloads")
# #     rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
# #     return max(rectified_files, key=os.path.getctime) if rectified_files else None

# # def extract_dates_from_text(text):
# #     date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
# #     date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
# #     date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
# #     month_dict = {
# #         'january': '01', 'february': '02', 'march': '03', 'april': '04',
# #         'may': '05', 'june': '06', 'july': '07', 'august': '08',
# #         'september': '09', 'october': '10', 'november': '11', 'december': '12'
# #     }
# #     extracted_dates = []
# #     for match in re.finditer(date_pattern1, text, re.IGNORECASE):
# #         day = match.group(1).zfill(2)
# #         month = month_dict.get(match.group(2).lower(), '00')
# #         year = match.group(3)
# #         if month != '00':
# #             extracted_dates.append(f"{day}/{month}/{year}")
# #     for match in re.finditer(date_pattern2, text, re.IGNORECASE):
# #         month = month_dict.get(match.group(1).lower(), '00')
# #         day = match.group(2).zfill(2)
# #         year = match.group(3)
# #         if month != '00':
# #             extracted_dates.append(f"{day}/{month}/{year}")
# #     for match in re.finditer(date_pattern3, text):
# #         day = match.group(1).zfill(2)
# #         month = match.group(2).zfill(2)
# #         year = match.group(3)
# #         extracted_dates.append(f"{day}/{month}/{year}")
# #     return list(set(extracted_dates))

# # st.title("MIP Automation Web App")
# # st.subheader("Report Duration")
# # prompt_input = st.text_input("Enter your prompt (e.g., 'Generate reports from 01/10/2020 and 30/09/2021')")

# # if st.button("Extract Dates & Generate Report"):
# #     if prompt_input:
# #         st.write("Your prompt:", prompt_input)
# #         extracted_dates = extract_dates_from_text(prompt_input)
# #         if len(extracted_dates) < 2:
# #             st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
# #             st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
# #             st.stop()
# #         else:
# #             extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
# #             date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
# #             date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
# #             st.success(f"Extracted Dates: From {date1} To {date4}")
# #             with open("extracted_dates.json", "w") as json_file:
# #                 json.dump({"from": str(date1), "to": str(date4)}, json_file)
# #             st.info("Automatically starting MIP Automation... Please wait.")
# #             # Launch the automation script and pass the dates as parameters.
# #             subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
# #             st.success("Automation completed! Fetching the report file...")
# #             time.sleep(150)  # Adjust wait time as needed
# #             latest_csv = get_latest_downloaded_file()
# #             if latest_csv:
# #                 st.session_state["latest_file"] = latest_csv
# #                 st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
# #             else:
# #                 st.error("No report file found in Downloads!")
# #     else:
# #         st.warning("Please enter a prompt with dates first.")

# # if "latest_file" in st.session_state:
# #     st.subheader("Converted Report File")
# #     latest_csv = st.session_state["latest_file"]
# #     column_types = {"Grant Code": str}
# #     try:
# #         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
# #         st.dataframe(df)
# #     except Exception as e:
# #         st.error(f"Error reading CSV file: {e}")
# #     st.info("Processing the report file...")
# #     result = subprocess.run(["python", "process_csv.py", latest_csv], capture_output=True, text=True, encoding="utf-8", errors="ignore")
# #     st.text(f"Process Output: {result.stdout}")
# #     st.text(f"Process Errors: {result.stderr}")
# #     if "Rectified file saved" in result.stdout or "Rectified file saved" in result.stderr:
# #         st.success("Rectified file generated successfully!")
# #         time.sleep(10)
# #         rectified_file = get_latest_rectified_file()
# #         if rectified_file:
# #             st.session_state["rectified_file"] = rectified_file
# #             st.success(f"Found latest rectified file: {os.path.basename(rectified_file)}")
# #         else:
# #             st.error("No rectified file found!")
# #     else:
# #         st.error("Error processing the file. Check console logs for details.")
# #     if "rectified_file" in st.session_state:
# #         with open(st.session_state["rectified_file"], "rb") as file:
# #             st.download_button(
# #                 label="Download Rectified File",
# #                 data=file,
# #                 file_name=os.path.basename(st.session_state["rectified_file"])
# #             )

# # # ----- MFA Code Section -----
# # st.subheader("MFA Code")
# # # If the file exists and has some lines, load the latest code; otherwise, leave the field empty.
# # mfa_file = "mfa_code.txt"
# # if os.path.exists(mfa_file):
# #     with open(mfa_file, "r") as f:
# #         lines = f.readlines()
# #     if lines:
# #         latest_mfa = lines[-1].strip()
# #     else:
# #         latest_mfa = ""
# # else:
# #     latest_mfa = ""

# # # Pre-populate the input with the latest code (if any)
# # mfa_input = st.text_input("Enter or update MFA Code", value=latest_mfa)

# # # When the user clicks the button, append the new code to the file.
# # if st.button("Submit MFA Code"):
# #     if mfa_input:
# #         with open(mfa_file, "a") as f:
# #             # Append with a newline so that each code is on a separate line
# #             f.write(mfa_input + "\n")
# #         st.success("MFA Code appended successfully!")
# #     else:
# #         st.warning("Please enter an MFA code before submitting.")


























# import streamlit as st
# import pandas as pd
# import os
# import time
# import glob
# import shutil
# import win32com.client as win32
# import json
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

# st.title("MIP Automation Web App")
# st.subheader("Report Duration")
# prompt_input = st.text_input("Enter your prompt (e.g., 'Generate reports from 01/10/2020 and 30/09/2021')")

# if st.button("Extract Dates & Generate Report"):
#     if prompt_input:
#         st.write("Your prompt:", prompt_input)
#         extracted_dates = extract_dates_from_text(prompt_input)
#         if len(extracted_dates) < 2:
#             st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
#             st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
#             st.stop()
#         else:
#             extracted_dates.sort(key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
#             date1 = datetime.strptime(extracted_dates[0], "%d/%m/%Y").date()
#             date4 = datetime.strptime(extracted_dates[1], "%d/%m/%Y").date()
#             st.success(f"Extracted Dates: From {date1} To {date4}")
#             with open("extracted_dates.json", "w") as json_file:
#                 json.dump({"from": str(date1), "to": str(date4)}, json_file)
#             st.info("Automatically starting MIP Automation... Please wait.")
#             # Launch the automation script and pass the dates as parameters.
#             subprocess.run(["python", "MIP_Automation.py", str(date1), str(date1), str(date1), str(date4)])
#             st.success("Automation completed! Fetching the report file...")
#             time.sleep(150)  # Adjust wait time as needed
#             latest_csv = get_latest_downloaded_file()
#             if latest_csv:
#                 st.session_state["latest_file"] = latest_csv
#                 st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
#             else:
#                 st.error("No report file found in Downloads!")
#     else:
#         st.warning("Please enter a prompt with dates first.")

# if "latest_file" in st.session_state:
#     st.subheader("Converted Report File")
#     latest_csv = st.session_state["latest_file"]
#     column_types = {"Grant Code": str}
#     try:
#         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
#         st.dataframe(df)
#     except Exception as e:
#         st.error(f"Error reading CSV file: {e}")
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

# # ----- MFA Code Section -----
# st.subheader("MFA Code")
# mfa_file = "mfa_code.txt"
# if os.path.exists(mfa_file):
#     with open(mfa_file, "r") as f:
#         lines = [line.strip() for line in f if line.strip()]
#     latest_mfa = lines[-1] if lines else ""
# else:
#     latest_mfa = ""
# mfa_input = st.text_input("Enter or update MFA Code", value=latest_mfa)
# if st.button("Submit MFA Code"):
#     if mfa_input:
#         # Overwrite the file so that only the latest MFA code remains
#         with open(mfa_file, "w") as f:
#             f.write(mfa_input + "\n")
#         st.success("MFA Code updated successfully!")
#     else:
#         st.warning("Please enter an MFA code before submitting.")


































# import streamlit as st
# import pandas as pd
# import os
# import time
# import glob
# import shutil
# import win32com.client as win32
# import json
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
#             extracted_dates.append(f"{month}-{day}-{year}")
#     for match in re.finditer(date_pattern2, text, re.IGNORECASE):
#         month = month_dict.get(match.group(1).lower(), '00')
#         day = match.group(2).zfill(2)
#         year = match.group(3)
#         if month != '00':
#             extracted_dates.append(f"{month}-{day}-{year}")
#     for match in re.finditer(date_pattern3, text):
#         day = match.group(1).zfill(2)
#         month = match.group(2).zfill(2)
#         year = match.group(3)
#         extracted_dates.append(f"{month}-{day}-{year}")
#     return list(set(extracted_dates))
# st.title("MIP Automation Web App")
# st.subheader("Report Duration")
# prompt_input = st.text_input("Enter your prompt (e.g., '.Generate reports from 01/10/2020 and 30/09/2021')")
# if st.button("Extract Dates & Generate Report"):
#     if prompt_input:
#         st.write("Your prompt:", prompt_input)
#         extracted_dates = extract_dates_from_text(prompt_input)
#         if len(extracted_dates) < 2:
#             st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
#             st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
#             st.stop()
#         else:
#             extracted_dates.sort(key=lambda x: datetime.strptime(x, "%m-%d-%Y"))
#             date1 = extracted_dates[0]  # Already in mm-dd-yyyy
#             date4 = extracted_dates[1]  # Already in mm-dd-yyyy
#             st.success(f"Extracted Dates: From {date1} To {date4}")
#             with open("extracted_dates.json", "w") as json_file:
#                 json.dump({"from": date1, "to": date4}, json_file)
#             st.info("Automatically starting MIP Automation... Please wait.")
#             subprocess.run(["python", "MIP_Automation.py", date1, date1, date1, date4])
#             st.success("Automation completed! Fetching the report file...")
#             time.sleep(150)  # Adjust wait time as needed
#             latest_csv = get_latest_downloaded_file()
#             if latest_csv:
#                 st.session_state["latest_file"] = latest_csv
#                 st.success(f"Latest file converted: {os.path.basename(latest_csv)}")
#             else:
#                 st.error("No report file found in Downloads!")
#     else:
#         st.warning("Please enter a prompt with dates first.")
# if "latest_file" in st.session_state:
#     st.subheader("Converted Report File")
#     latest_csv = st.session_state["latest_file"]
#     column_types = {"Grant Code": str}
#     try:
#         df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
#         st.dataframe(df)
#     except Exception as e:
#         st.error(f"Error reading CSV file: {e}")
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
# # st.subheader("MFA Code")
# # mfa_file = "mfa_code.txt"
# # if os.path.exists(mfa_file):
# #     with open(mfa_file, "r") as f:
# #         lines = [line.strip() for line in f if line.strip()]
# #     latest_mfa = lines[-1] if lines else ""
# # else:
# #     latest_mfa = ""
# # mfa_input = st.text_input("Enter or update MFA Code", value=latest_mfa)
# # if st.button("Submit MFA Code"):
# #     if mfa_input:
# #         with open(mfa_file, "w") as f:
# #             f.write(mfa_input + "\n")
# #         st.success("MFA Code updated successfully!")
# #     else:
# #         st.warning("Please enter an MFA code before submitting.")












































# main_code.py
import streamlit as st
import pandas as pd
import os
import time
import glob
import shutil
import win32com.client as win32
import json
import re
from datetime import datetime
import subprocess
def convert_xlsx_to_csv(excel_file, csv_file):
    try:
        # Try pandas first for faster conversion
        df = pd.read_excel(excel_file)
        df.to_csv(csv_file, index=False)
        return csv_file
    except Exception as e:
        st.warning(f"Pandas conversion failed: {e}. Falling back to Excel COM.")
        try:
            import pythoncom
            pythoncom.CoInitialize()
            excel = win32.Dispatch("Excel.Application")
            excel.Visible = False
            workbook = excel.Workbooks.Open(excel_file)
            workbook.SaveAs(csv_file, FileFormat=6)  # 6 is CSV format
            workbook.Close(False)
            excel.Quit()
            return csv_file
        except Exception as e:
            st.error(f"Error converting to CSV with Excel COM: {e}")
            return None
def wait_for_file_stability(file_path, timeout=120, check_interval=2):
    """Wait until the file size stabilizes, indicating download completion."""
    start_time = time.time()
    prev_size = -1
    while time.time() - start_time < timeout:
        if os.path.exists(file_path):
            curr_size = os.path.getsize(file_path)
            if curr_size == prev_size and curr_size > 0:  # Size unchanged and not empty
                return True
            prev_size = curr_size
        time.sleep(check_interval)
    return False
def get_latest_downloaded_file():
    download_path = os.path.expanduser(r"~\Downloads")
    excel_file_pattern = os.path.join(download_path, "*.xlsx")
    csv_file = os.path.join(download_path, "ExpandedGL.csv")
    timeout = 120  # 2 minutes max wait
    start_time = time.time()
    latest_file = None
    while time.time() - start_time < timeout:
        list_of_files = glob.glob(excel_file_pattern)
        if list_of_files:
            latest_file = max(list_of_files, key=os.path.getctime)
            if wait_for_file_stability(latest_file):
                break
        time.sleep(2)
    if not latest_file:
        st.error("No Excel file found in Downloads within timeout!")
        return None
    try:
        return convert_xlsx_to_csv(latest_file, csv_file)
    except Exception as e:
        st.error(f"Failed to convert {os.path.basename(latest_file)} to CSV: {e}")
        return None
def get_latest_rectified_file():
    download_path = os.path.expanduser(r"~\Downloads")
    rectified_files = glob.glob(os.path.join(download_path, "*_rectified.csv"))
    return max(rectified_files, key=os.path.getctime) if rectified_files else None
def extract_dates_from_text(text):
    date_pattern1 = r'(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
    date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
    date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
    month_dict = {
        'january': '01', 'february': '02', 'march': '03', 'april': '04',
        'may': '05', 'june': '06', 'july': '07', 'august': '08',
        'sept': '09', 'september': '09', 'october': '10', 'november': '11', 'december': '12'
    }
    extracted_dates = []
    for match in re.finditer(date_pattern1, text, re.IGNORECASE):
        day = match.group(1).zfill(2)
        month = month_dict.get(match.group(2).lower(), '00')
        year = match.group(3)
        if month != '00':
            extracted_dates.append(f"{month}-{day}-{year}")
    for match in re.finditer(date_pattern2, text, re.IGNORECASE):
        month = month_dict.get(match.group(1).lower(), '00')
        day = match.group(2).zfill(2)
        year = match.group(3)
        if month != '00':
            extracted_dates.append(f"{month}-{day}-{year}")
    for match in re.finditer(date_pattern3, text):
        day = match.group(1).zfill(2)
        month = match.group(2).zfill(2)
        year = match.group(3)
        extracted_dates.append(f"{month}-{day}-{year}")
    return list(set(extracted_dates))
st.title("MIP Automation Web App")
st.subheader("Report Duration")
prompt_input = st.text_input("Enter your prompt (e.g., 'Generate reports from 01/10/2020 and 30/09/2021')")
if st.button("Extract Dates & Generate Report"):
    if prompt_input:
        st.write("Your prompt:", prompt_input)
        extracted_dates = extract_dates_from_text(prompt_input)
        if len(extracted_dates) < 2:
            st.warning("Less than two dates detected. Please provide a prompt with clear 'From' and 'To' dates.")
            st.warning("Example: 'Generate reports from 01/10/2020 and 30/09/2021'")
            st.stop()
        else:
            extracted_dates.sort(key=lambda x: datetime.strptime(x, "%m-%d-%Y"))
            date1 = extracted_dates[0]
            date4 = extracted_dates[1]
            st.success(f"Extracted Dates: From {date1} To {date4}")
            with open("extracted_dates.json", "w") as json_file:
                json.dump({"from": date1, "to": date4}, json_file)
            st.info("Automatically starting MIP Automation... Please wait.")
            subprocess.run(["python", "MIP_Automation.py", date1, date1, date1, date4])
            st.success("Automation completed! Fetching the report file...")
            latest_csv = get_latest_downloaded_file()
            if latest_csv:
                st.session_state["latest_file"] = latest_csv
                st.success(f"Latest file fetched: {os.path.basename(latest_csv)}")
            else:
                st.error("Failed to fetch report file!")
    else:
        st.warning("Please enter a prompt with dates first.")
if "latest_file" in st.session_state:
    st.subheader("Converted Report File")
    latest_csv = st.session_state["latest_file"]
    column_types = {"Grant Code": str}
    try:
        df = pd.read_csv(latest_csv, dtype=column_types, encoding="utf-8", low_memory=False)
        st.dataframe(df)
    except Exception as e:
        st.error(f"Error reading CSV file: {e}")
    st.info("Processing the report file...")
    result = subprocess.run(["python", "process_csv.py", latest_csv], capture_output=True, text=True, encoding="utf-8", errors="ignore")
    st.text(f"Process Output: {result.stdout}")
    st.text(f"Process Errors: {result.stderr}")
    if "Rectified file saved" in result.stdout or "Rectified file saved" in result.stderr:
        st.success("Rectified file generated successfully!")
        time.sleep(10)
        rectified_file = get_latest_rectified_file()
        if rectified_file:
            st.session_state["rectified_file"] = rectified_file
            st.success(f"Found latest rectified file: {os.path.basename(rectified_file)}")
        else:
            st.error("No rectified file found!")
    else:
        st.error("Error processing the file. Check console logs for details.")
    if "rectified_file" in st.session_state:
        with open(st.session_state["rectified_file"], "rb") as file:
            st.download_button(
                label="Download Rectified File",
                data=file,
                file_name=os.path.basename(st.session_state["rectified_file"])
            )