# import re
# import pandas as pd
# from datetime import datetime
# import os
# def extract_dates_times():
#     input_file = r"trans_capture.txt"
#     output_file = r"extracted_dates_times.xlsx"
#     if not os.path.exists(input_file):
#         print(f"Error: Input file {input_file} not found.")
#         return
#     with open(input_file, 'r') as file:
#         lines = file.readlines()
#     entry_timestamps = []
#     extracted_dates = []
#     extracted_texts = []
#     date_pattern1 = r'(\\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
#     date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
#     date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
#     month_dict = {
#         'january': '01', 'february': '02', 'march': '03', 'april': '04',
#         'may': '05', 'june': '06', 'july': '07', 'august': '08',
#         'september': '09', 'october': '10', 'november': '11', 'december': '12'
#     }
#     for line in lines:
#         timestamp_match = re.match(r'\[(\d{2}:\d{2}:\d{2})\]\s*(.*)', line)
#         if timestamp_match:
#             timestamp = timestamp_match.group(1)
#             text = timestamp_match.group(2)
#             dates_found = []
#             for match in re.finditer(date_pattern1, text, re.IGNORECASE):
#                 day = match.group(1).zfill(2)
#                 month = month_dict.get(match.group(2).lower(), '00')
#                 year = match.group(3)
#                 if month != '00':
#                     dates_found.append(f"{day}/{month}/{year}")
#             for match in re.finditer(date_pattern2, text, re.IGNORECASE):
#                 month = month_dict.get(match.group(1).lower(), '00')
#                 day = match.group(2).zfill(2)
#                 year = match.group(3)
#                 if month != '00':
#                     dates_found.append(f"{day}/{month}/{year}")
#             for match in re.finditer(date_pattern3, text):
#                 day = match.group(1).zfill(2)
#                 month = match.group(2).zfill(2)
#                 year = match.group(3)
#                 dates_found.append(f"{day}/{month}/{year}")
#             for date in dates_found:
#                 entry_timestamps.append(timestamp)
#                 extracted_dates.append(date)
#                 extracted_texts.append(text)
#     data = {
#         'Entry Timestamp': entry_timestamps,
#         'Extracted Date': extracted_dates,
#         'Original Text': extracted_texts
#     }
#     df = pd.DataFrame(data)
#     df.to_excel(output_file, index=False)
#     print(f"Extracted {len(extracted_dates)} dates to {output_file}")
# if __name__ == "__main__":
#     extract_dates_times()





























import re
import pandas as pd
from datetime import datetime
import os
def extract_dates_times():
    input_file = r"trans_capture.txt"
    output_file = r"extracted_dates_times.xlsx"
    if not os.path.exists(input_file):
        print(f"Error: Input file {input_file} not found.")
        return
    with open(input_file, 'r') as file:
        lines = file.readlines()
    entry_timestamps = []
    extracted_dates = []
    extracted_texts = []
    date_pattern1 = r'(\\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]+)\s+(\d{4})'
    date_pattern2 = r'([A-Za-z]+)\s+(\d{1,2})(?:,|\s)\s*(\d{4})'
    date_pattern3 = r'(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})'
    month_dict = {
        'january': '01', 'february': '02', 'march': '03', 'april': '04',
        'may': '05', 'june': '06', 'july': '07', 'august': '08',
        'september': '09', 'october': '10', 'november': '11', 'december': '12'
    }
    for line in lines:
        timestamp_match = re.match(r'\[(\d{2}:\d{2}:\d{2})\]\s*(.*)', line)
        if timestamp_match:
            timestamp = timestamp_match.group(1)
            text = timestamp_match.group(2)
            dates_found = []
            for match in re.finditer(date_pattern1, text, re.IGNORECASE):
                day = match.group(1).zfill(2)
                month = month_dict.get(match.group(2).lower(), '00')
                year = match.group(3)
                if month != '00':
                    dates_found.append(f"{day}/{month}/{year}")
            for match in re.finditer(date_pattern2, text, re.IGNORECASE):
                month = month_dict.get(match.group(1).lower(), '00')
                day = match.group(2).zfill(2)
                year = match.group(3)
                if month != '00':
                    dates_found.append(f"{day}/{month}/{year}")
            for match in re.finditer(date_pattern3, text):
                day = match.group(1).zfill(2)
                month = match.group(2).zfill(2)
                year = match.group(3)
                dates_found.append(f"{day}/{month}/{year}")
            for date in dates_found:
                entry_timestamps.append(timestamp)
                extracted_dates.append(date)
                extracted_texts.append(text)
    data = {
        'Entry Timestamp': entry_timestamps,
        'Extracted Date': extracted_dates,
        'Original Text': extracted_texts
    }
    df = pd.DataFrame(data)
    df.to_excel(output_file, index=False)
    print(f"Extracted {len(extracted_dates)} dates to {output_file}")
if __name__ == "__main__":
    extract_dates_times()