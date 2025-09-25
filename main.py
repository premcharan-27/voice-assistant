import sys
import speech_recognition as sr
import win32com.client
import webbrowser
import datetime
import wikipedia
import google.generativeai as genai
import tkinter as tk
from threading import Thread
import os

# ---------- Gemini Setup ----------
genai.configure(api_key=os.getenv("AIzaSyCOHhwHhQPojp415hs12e7lhNnubWdc7VQ"))
model = genai.GenerativeModel("gemini-1.5-flash")

# ---------- Speaker ----------
speaker = win32com.client.Dispatch("SAPI.SpVoice")

# ---------- Websites ----------
sites = [
    ['youtube', "https://youtube.com"],
    ['instagram', "https://instagram.com"],
    ['twitter', "https://twitter.com"],
]

# ---------- Tkinter UI ----------
root = tk.Tk()
root.title("Chocolate AI Assistant")
root.geometry("600x400")
root.config(bg="#1e1e2f")

lbl_title = tk.Label(root, text="🍫 Chocolate AI Assistant", font=("Arial", 18, "bold"), fg="white", bg="#1e1e2f")
lbl_title.pack(pady=10)

text_box = tk.Text(root, wrap="word", font=("Arial", 12), bg="#2d2d44", fg="white", height=15, width=70)
text_box.pack(pady=10)

def update_ui(text, sender="User"):
    text_box.insert(tk.END, f"{sender}: {text}\n\n")
    text_box.see(tk.END)

# ---------- Voice Command ----------
def take_command():
    r = sr.Recognizer()
    with sr.Microphone() as source:
        r.pause_threshold = 0.5
        print("Listening...")
        update_ui("Listening...", "System")
        try:
            audio = r.listen(source, timeout=5, phrase_time_limit=8)
            query = r.recognize_google(audio, language="en-in")
            update_ui(query, "User")
            return query
        except Exception:
            return ""

# ---------- Greeting ----------
h = int(datetime.datetime.now().strftime("%H"))
if h < 12:
    greeting = "Good morning Chocolate sir"
elif h < 16:
    greeting = "Good afternoon Chocolate sir"
elif h < 19:
    greeting = "Good evening Chocolate sir"
else:
    greeting = "Good night Chocolate sir"

speaker.Speak(greeting)
update_ui(greeting, "Assistant")

# ---------- Main Logic ----------
def main_loop():
    while True:
        sp = take_command()
        if sp == "":
            continue

        # Time
        if "time" in sp.lower():
            ctime = datetime.datetime.now().strftime("%H:%M:%S")
            speaker.Speak(f"The time is {ctime} sir")
            update_ui(f"The time is {ctime}", "Assistant")

        # Wikipedia
        elif "wikipedia" in sp.lower():
            try:
                speaker.Speak("Searching Wikipedia...")
                sp = sp.replace("wikipedia", "")
                results = wikipedia.summary(sp, sentences=2)
                speaker.Speak("According to Wikipedia")
                speaker.Speak(results)
                update_ui(results, "Wikipedia")
            except Exception:
                msg = "Sorry, I couldn’t find anything on Wikipedia"
                speaker.Speak(msg)
                update_ui(msg, "Assistant")

        # Exit
        elif any(word in sp.lower() for word in ["shutdown", "exit", "quit", "stop"]):
            speaker.Speak("Shutting down, sir. Goodbye!")
            update_ui("Assistant shutting down...", "System")
            sys.exit()

        # Open sites
        elif any(site[0].lower() in sp.lower() for site in sites):
            for site in sites:
                if site[0].lower() in sp.lower():
                    webbrowser.open(site[1])
                    msg = f"Opening {site[0]} sir"
                    speaker.Speak(msg)
                    update_ui(msg, "Assistant")

        # Otherwise → Gemini AI
        else:
            try:
                speaker.Speak("Let me think...")
                response = model.generate_content(sp)
                reply = response.text
                speaker.Speak(reply)
                update_ui(reply, "Gemini AI")
            except Exception as e:
                error_msg = "Error connecting to Gemini AI"
                speaker.Speak(error_msg)
                update_ui(error_msg, "System")

# Run assistant in separate thread so UI doesn’t freeze
thread = Thread(target=main_loop, daemon=True)
thread.start()

root.mainloop()
