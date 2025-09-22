import streamlit as st
import speech_recognition as sr
from dateparser.search import search_dates
import pandas as pd
from datetime import date

# Initialize session state for dates if not already present
if 'from_date' not in st.session_state:
    st.session_state['from_date'] = None
if 'to_date' not in st.session_state:
    st.session_state['to_date'] = None

st.title("CSV Date Range Filter App")

# File uploader for CSV input
uploaded_file = st.file_uploader("Upload CSV file", type=["csv"])
if uploaded_file:
    # Read CSV into DataFrame
    try:
        df = pd.read_csv(uploaded_file)
        st.success("CSV file uploaded and loaded successfully.")
    except Exception as e:
        st.error(f"Error reading CSV: {e}")
        st.stop()

    # Button to trigger voice input for date range
    if st.button("🎤 Input Date Range via Voice"):
        # (Optional) Reset previously selected dates
        st.session_state['from_date'] = None
        st.session_state['to_date'] = None

        # Capture voice input and transcribe it to text
        # (If this operation is long, consider running it in a separate thread to avoid blocking the UI)
        recognizer = sr.Recognizer()
        try:
            mic = sr.Microphone()
        except Exception as e:
            mic = None
            st.error("Microphone not accessible. Please connect a microphone and try again.")
        transcription = ""
        if mic:
            with mic as source:
                recognizer.adjust_for_ambient_noise(source, duration=0.5)
                st.info("Listening... Please say the start date **and** the end date.")
                try:
                    audio_data = recognizer.listen(source, timeout=5, phrase_time_limit=8)
                except Exception as e:
                    audio_data = None
                    st.warning("Listening timed out, please try again.")
            if audio_data:
                try:
                    st.info("Transcribing speech to text...")
                    transcription = recognizer.recognize_google(audio_data)
                    st.write(f"**Transcribed Text:** {transcription}")
                except sr.UnknownValueError:
                    st.error("Sorry, I did not catch that. Please try again.")
                    transcription = ""
                except sr.RequestError as e:
                    st.error(f"Speech recognition request failed; check your internet. ({e})")
                    transcription = ""

        # Extract dates from the transcription
        if transcription:
            try:
                results = search_dates(transcription, settings={"DATE_ORDER": "DMY"})
            except Exception as e:
                results = None
            if not results or len(results) < 2:
                st.error("Unable to detect two dates in the input. Please speak both a start and end date clearly and try again.")
            else:
                # Take the first two dates found in the text
                extracted_dates = [dt for _, dt in results[:2]]
                # Convert to date objects (ignore time component if any)
                date1 = extracted_dates[0].date() if hasattr(extracted_dates[0], "date") else extracted_dates[0]
                date2 = extracted_dates[1].date() if hasattr(extracted_dates[1], "date") else extracted_dates[1]
                # Ensure chronological order
                if date1 <= date2:
                    st.session_state['from_date'] = date1
                    st.session_state['to_date'] = date2
                else:
                    st.session_state['from_date'] = date2
                    st.session_state['to_date'] = date1
                st.success(f"Date range set to **{st.session_state['from_date']}** to **{st.session_state['to_date']}**")

                # Clean up: (no temporary files were used in this approach)

    # If dates have been successfully set, display them
    if st.session_state['from_date'] and st.session_state['to_date']:
        st.write(f"**Selected Date Range:** {st.session_state['from_date']} to {st.session_state['to_date']}")

    # Button to generate report using the selected date range
    generate_disabled = not (st.session_state['from_date'] and st.session_state['to_date'])
    generate_btn = st.button("Generate Report", disabled=generate_disabled)
    if generate_btn:
        if generate_disabled:
            st.error("Please input both 'From' and 'To' dates via voice before generating the report.")
        else:
            from_date = st.session_state['from_date']
            to_date = st.session_state['to_date']
            # Filter DataFrame between from_date and to_date if possible
            date_cols = [col for col in df.columns if col.lower() in ["date", "datetime", "timestamp"]]
            if date_cols:
                date_col = date_cols[0]
                try:
                    df[date_col] = pd.to_datetime(df[date_col])
                    mask = (df[date_col].dt.date >= from_date) & (df[date_col].dt.date <= to_date)
                    filtered_df = df[mask]
                except Exception as e:
                    st.error(f"Error filtering data by date: {e}")
                    filtered_df = df
            else:
                st.warning("No date column found in data; generating report for full dataset.")
                filtered_df = df

            # (Existing report generation logic goes here; e.g., summary stats or visualizations)
            st.write("## Report")
            st.write(f"Showing records from {from_date} to {to_date}:")
            st.dataframe(filtered_df)

            # Provide download of filtered data as CSV
            csv_data = filtered_df.to_csv(index=False).encode('utf-8')
            st.download_button("Download Filtered Data as CSV", data=csv_data, file_name="report.csv", mime="text/csv")

else:
    st.info("Upload a CSV file to start.")
