# import speech_recognition as sr
# import time
# from datetime import datetime
# def recognize_speech_from_mic():
#     recognizer = sr.Recognizer()
#     filename = "trans_capture.txt"
#     filepath = r"trans_capture.txt"
#     print("Speech-to-Text Converter with Auto-Save")
#     print("---------------------------------------")
#     print(f"Saving transcriptions to: {filepath}")
#     print("Say something to convert to text. Press Ctrl+C to exit.")
#     try:
#         while True:
#             with sr.Microphone() as source:
#                 print("\nListening...")
#                 recognizer.adjust_for_ambient_noise(source)
#                 audio = recognizer.listen(source)
#                 print("Processing...")
#                 try:
#                     text = recognizer.recognize_google(audio)
#                     print(f"You said: {text}")
#                     with open(filepath, "a") as file:
#                         entry_time = datetime.now().strftime("%H:%M:%S")
#                         file.write(f"[{entry_time}] {text}\n")
#                         print(f"Text saved to {filename}")
#                 except sr.UnknownValueError:
#                     print("Sorry, I couldn't understand what you said.")
#                 except sr.RequestError as e:
#                     print(f"Could not request results; {e}")
#             time.sleep(20)
#     except KeyboardInterrupt:
#         print("\nExiting program.")
#         print(f"All transcriptions saved to {filepath}")
# if __name__ == "__main__":
#     recognize_speech_from_mic()













# import speech_recognition as sr
# from datetime import datetime
# def recognize_speech_once():
#     recognizer = sr.Recognizer()
#     filename = "trans_capture.txt"
#     filepath = r"trans_capture.txt"
#     print("Speech-to-Text Converter (One-Time Listening, 40s max)")
#     print("------------------------------------------------------")
#     print(f"Saving transcription to: {filepath}")
#     print("Speak now... (you have up to 40 seconds)")
#     with sr.Microphone() as source:
#         recognizer.adjust_for_ambient_noise(source)
#         audio = recognizer.listen(source, phrase_time_limit=40)
#         print("Processing...")
#         try:
#             text = recognizer.recognize_google(audio)
#             print(f"You said: {text}")
#             with open(filepath, "a") as file:
#                 entry_time = datetime.now().strftime("%H:%M:%S")
#                 file.write(f"[{entry_time}] {text}\n")
#                 print(f"Text saved to {filename}")
#         except sr.UnknownValueError:
#             print("Sorry, I couldn't understand what you said.")
#         except sr.RequestError as e:
#             print(f"Could not request results; {e}")
# if __name__ == "__main__":
#     recognize_speech_once()
























import speech_recognition as sr
from datetime import datetime
def recognize_speech_once():
    recognizer = sr.Recognizer()
    filename = "trans_capture.txt"
    filepath = r"trans_capture.txt"
    print("Speech-to-Text Converter (One-Time Listening, 20s max)")
    print("------------------------------------------------------")
    print(f"Saving transcription to: {filepath}")
    print("Speak now... (you have up to 20 seconds)")
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        audio = recognizer.listen(source, phrase_time_limit=30)
        print("Processing...")
        try:
            text = recognizer.recognize_google(audio)
            print(f"You said: {text}")
            with open(filepath, "a") as file:
                entry_time = datetime.now().strftime("%H:%M:%S")
                file.write(f"[{entry_time}] {text}\n")
                print(f"Text saved to {filename}")
        except sr.UnknownValueError:
            print("Sorry, I couldn't understand what you said.")
        except sr.RequestError as e:
            print(f"Could not request results; {e}")
if __name__ == "__main__":
    recognize_speech_once()
