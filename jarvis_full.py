import datetime
import webbrowser
import os
import json
import subprocess

import win32com.client as wincl
import speech_recognition as sr
import wikipedia
import pywhatkit as kit
import cv2
import tkinter as tk

from google import genai
import smtplib
from email.message import EmailMessage

# ==========================
#  CONFIG
# ==========================

GEMINI_API_KEY = "AIzaSyCGuPiWP2bEcuL917Ko37INcDHXfhgX3ZM"  # <-- your Gemini key
EMAIL_ADDRESS = "logamithran111@gmail.com"          # <-- your email (Gmail)
EMAIL_APP_PASSWORD = "mitu@6629"        # <-- app password
MEMORY_FILE = "jarvis_memory.json"

gemini_client = genai.Client(api_key=GEMINI_API_KEY)

# Conversation context for AI
CONTEXT = []  # list of {"user": "...", "jarvis": "..."}
MAX_CONTEXT_TURNS = 6

JARVIS_PERSONA = (
    "You are JARVIS, an advanced, highly capable AI assistant. "
    "You are formal, polite, slightly witty, and completely loyal to your user. "
    "You speak concisely, like the JARVIS from Iron Man. "
    "If the user asks about system actions, describe what you would do, but do not mention APIs."
)

# Modes
MODE_TALKATIVE = True  # if False -> silent mode (no voice, only GUI/console)


# ==========================
#  GUI (Simple HUD)
# ==========================

root = tk.Tk()
root.title("JARVIS")
root.geometry("700x220")
root.configure(bg="black")

user_label = tk.Label(root, text="You: ", fg="cyan", bg="black", font=("Consolas", 11))
user_label.pack(anchor="w", padx=10, pady=5)

jarvis_label = tk.Label(root, text="Jarvis: ", fg="lime", bg="black", font=("Consolas", 11))
jarvis_label.pack(anchor="w", padx=10, pady=5)

status_label = tk.Label(root, text="Status: Idle", fg="orange", bg="black", font=("Consolas", 10))
status_label.pack(anchor="w", padx=10, pady=5)

mode_label = tk.Label(root, text="Mode: Talkative", fg="white", bg="black", font=("Consolas", 10))
mode_label.pack(anchor="w", padx=10, pady=5)


def update_gui(user_text=None, jarvis_text=None, status=None, mode=None):
    if user_text is not None:
        user_label.config(text=f"You: {user_text}")
    if jarvis_text is not None:
        jarvis_label.config(text=f"Jarvis: {jarvis_text}")
    if status is not None:
        status_label.config(text=f"Status: {status}")
    if mode is not None:
        mode_label.config(text=f"Mode: {mode}")
    root.update_idletasks()
    root.update()


# ==========================
#  TTS USING WINDOWS SAPI
# ==========================

speaker = wincl.Dispatch("SAPI.SpVoice")


def speak(text: str):
    print(f"JARVIS: {text}")
    update_gui(jarvis_text=text)
    if MODE_TALKATIVE:
        speaker.Speak(text)


# ==========================
#  GOOGLE AI (GEMINI)
# ==========================

def ask_google_ai(prompt: str) -> str:
    # Build a persona + short conversation history
    history_text = ""
    for turn in CONTEXT[-MAX_CONTEXT_TURNS:]:
        history_text += f"User: {turn['user']}\nJarvis: {turn['jarvis']}\n"

    full_prompt = (
        f"{JARVIS_PERSONA}\n\n"
        f"Conversation so far:\n{history_text}\n"
        f"User: {prompt}\nJarvis:"
    )

    try:
        response = gemini_client.models.generate_content(
            model="gemini-2.5-flash",
            contents=full_prompt,
        )
        return response.text or "I didn't get a proper response."
    except Exception as e:
        print("Google AI Error:", e)
        return "Sorry, I am having trouble connecting to Google AI."


def add_to_context(user_text: str, jarvis_text: str):
    CONTEXT.append({"user": user_text, "jarvis": jarvis_text})
    # keep last N turns
    if len(CONTEXT) > MAX_CONTEXT_TURNS * 2:
        del CONTEXT[0: len(CONTEXT) - MAX_CONTEXT_TURNS * 2]


# ==========================
#  MEMORY SYSTEM
# ==========================

def load_memory():
    if not os.path.exists(MEMORY_FILE):
        return []
    try:
        with open(MEMORY_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def save_memory(memories):
    try:
        with open(MEMORY_FILE, "w", encoding="utf-8") as f:
            json.dump(memories, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("Memory save error:", e)


def remember(text: str):
    memories = load_memory()
    memories.append({"text": text, "time": datetime.datetime.now().isoformat()})
    save_memory(memories)
    speak("Understood. I will remember that.")


def recall_memory():
    memories = load_memory()
    if not memories:
        speak("I currently have no stored memories.")
        return
    speak("Here are the last few things you asked me to remember:")
    for item in memories[-5:]:
        speak(item["text"])


# ==========================
#  VOICE INPUT WITH WAKE WORD
# ==========================

def take_command() -> str:
    r = sr.Recognizer()
    with sr.Microphone() as source:
        update_gui(status="Listening...")
        print("\nListening...")

        # adapt to room noise for 1 second
        r.adjust_for_ambient_noise(source, duration=1)

        r.pause_threshold = 1
        r.energy_threshold = 300  # increase if too sensitive

        try:
            audio = r.listen(source, timeout=6, phrase_time_limit=8)
        except sr.WaitTimeoutError:
            # You stayed silent -> just return "none"
            update_gui(status="Idle")
            print("Timeout: no speech detected.")
            return "none"

    try:
        update_gui(status="Recognizing...")
        print("Recognizing...")
        query = r.recognize_google(audio, language="en-IN")
        print(f"User: {query}")
        update_gui(user_text=query, status="Idle")
        return query.lower()

    except sr.UnknownValueError:
        # Heard something but couldn't understand -> ignore
        print("Could not understand audio.")
        update_gui(status="Idle")
        return "none"

    except sr.RequestError as e:
        # STT service problem -> ignore for now, no voice spam
        print(f"Speech recognition service error: {e}")
        update_gui(status="Idle")
        return "none"

    except Exception as e:
        print("Recognition error:", e)
        update_gui(status="Idle")
        return "none"




# ==========================
#  FEATURES
# ==========================

def wish_me():
    hour = int(datetime.datetime.now().hour)

    if hour < 12:
        speak("Good morning.")
    elif hour < 18:
        speak("Good afternoon.")
    else:
        speak("Good evening.")

    speak("I am JARVIS. Say 'Jarvis' followed by your command.")


def open_website(url, name=""):
    if name:
        speak(f"Opening {name}.")
    webbrowser.open(url)


def search_wikipedia(query):
    speak("Accessing Wikipedia.")
    try:
        result = wikipedia.summary(query, sentences=2)
        speak(result)
    except Exception:
        speak("I could not find that on Wikipedia.")


def play_youtube_song(song_name: str):
    speak(f"Playing {song_name} on YouTube.")
    kit.playonyt(song_name)


def send_whatsapp_message(phone_no: str, message: str):
    now = datetime.datetime.now() + datetime.timedelta(minutes=2)
    hour = now.hour
    minute = now.minute
    speak(f"Scheduling WhatsApp message to {phone_no}.")
    kit.sendwhatmsg(phone_no, message, hour, minute, wait_time=20, tab_close=True)


def send_email(to_email: str, subject: str, body: str):
    msg = EmailMessage()
    msg["From"] = EMAIL_ADDRESS
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(EMAIL_ADDRESS, EMAIL_APP_PASSWORD)
            smtp.send_message(msg)
        speak("Email transmitted successfully.")
    except Exception as e:
        print("Email error:", e)
        speak("I was unable to send the email.")


def close_app(process_name: str, friendly_name: str):
    """
    Close an application by killing its process.
    Example: process_name='Spotify.exe'
    """
    speak(f"Closing {friendly_name}.")
    try:
        subprocess.run(f"taskkill /im {process_name} /f", shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception as e:
        print("Close app error:", e)
        speak(f"I was not able to close {friendly_name}.")


# --- Simple system control helpers (Windows) ---

def lock_system():
    speak("Locking the system.")
    ctypes = __import__("ctypes")
    ctypes.windll.user32.LockWorkStation()


def shutdown_system():
    speak("Shutting down the system.")
    os.system("shutdown /s /t 5")


def open_spotify_app():
    """Open Spotify desktop app (edit the path for your PC)."""
    # TODO: change this path to your actual Spotify.exe path
    spotify_path = r"C:\Users\YourUserName\AppData\Roaming\Spotify\Spotify.exe"

    if os.path.exists(spotify_path):
        speak("Opening Spotify.")
        os.startfile(spotify_path)
    else:
        speak("I could not find the Spotify application. Opening Spotify on the web instead.")
        webbrowser.open("https://open.spotify.com/")


def play_spotify_song(song_name: str):
    """Open Spotify search for the given song."""
    speak(f"Searching for {song_name} on Spotify.")
    query = song_name.strip().replace(" ", "%20")
    url = f"https://open.spotify.com/search/{query}"
    webbrowser.open(url)


def restart_system():
    speak("Restarting the system.")
    os.system("shutdown /r /t 5")


def open_app(path: str, name: str):
    if os.path.exists(path):
        speak(f"Opening {name}.")
        os.startfile(path)
    else:
        speak(f"I could not find {name} on this system.")

def open_any_app(app_name: str):
    """
    Opens almost any app using Windows start command.
    Examples:
    - calculator
    - notepad
    - spotify
    - chrome
    - word
    - power point
    """
    try:
        speak(f"Opening {app_name}.")
        os.system(f'start "" "{app_name}"')
    except Exception as e:
        print("Open app error:", e)
        speak("I was unable to open that application.")


# ==========================
#  FACE RECOGNITION (simple detection)
# ==========================

face_cascade = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")


def start_face_recognition():
    speak("Initiating face recognition. Press Q to terminate the scan.")
    cap = cv2.VideoCapture(0)

    if not cap.isOpened():
        speak("I could not access the camera.")
        return

    while True:
        query = take_command()

        if query == "none":
            # absolutely do NOTHING, just go back to listening
            continue

        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        faces = face_cascade.detectMultiScale(gray, 1.3, 5)

        for (x, y, w, h) in faces:
            cv2.rectangle(frame, (x, y), (x + w, y + h), (0, 255, 0), 2)

        cv2.imshow("Jarvis Face Recognition - Press Q to exit", frame)

        if cv2.waitKey(1) & 0xFF == ord("q"):
            break

    cap.release()
    cv2.destroyAllWindows()
    speak("Face recognition terminated.")


# ==========================
#  MAIN PROGRAM
# ==========================

if __name__ == "__main__":
    speak("Initializing all systems.")
    wish_me()
    update_gui(mode="Talkative" if MODE_TALKATIVE else "Silent")

    while True:
        query = take_command()

        if query == "none":
            continue

        # Global exit without wake word
        if "exit" in query or "quit" in query or "power down" in query or "bye" in query:
            speak("Shutting down. It was a pleasure assisting you.")
            break

        # Wake word check
        if "jarvis" not in query:
            continue

        query = query.replace("jarvis", "").strip()

        # ----- Mode controls -----

        if "silent mode" in query:
            MODE_TALKATIVE = False
            update_gui(mode="Silent")
            speak("Silent mode engaged. I will respond on screen only.")
            continue

        if "talkative mode" in query or "voice mode" in query:
            MODE_TALKATIVE = True
            update_gui(mode="Talkative")
            speak("Talkative mode engaged. I will respond verbally.")
            continue

        # ----- Basic conversation -----
        if "hello" in query or "hi" in query:
            ans = "Hello. How may I assist you today?"
            speak(ans)
            add_to_context("hello", ans)

        elif "how are you" in query:
            ans = "Fully operational and at your service."
            speak(ans)
            add_to_context("how are you", ans)

        # ----- UNIVERSAL OPEN ANY APP -----
        elif query.startswith("open "):
            app_name = query.replace("open", "").strip()

            if app_name:
                open_any_app(app_name)
            else:
                speak("Which application should I open?")


        elif "open spotify" in query:
            open_spotify_app()

            # ----- UNIVERSAL OPEN ANY APP -----
        elif query.startswith("open "):
            app_name = query.replace("open", "").strip()

            if app_name:
                open_any_app(app_name)
            else:
                speak("Which application should I open?")


        # ----- Close apps -----
        elif "close chrome" in query:
            close_app("chrome.exe", "Google Chrome")

        elif "close spotify" in query:
            close_app("Spotify.exe", "Spotify")

        elif "close notepad" in query:
            close_app("notepad.exe", "Notepad")


        elif "status report" in query or "system status" in query:
            ans = "All systems are stable. CPU, memory, and network are functioning within normal parameters."
            speak(ans)
            add_to_context("give me a status report", ans)


        # ----- Time -----
        elif "time" in query:
            time_now = datetime.datetime.now().strftime("%I:%M %p")
            ans = f"The time is {time_now}."
            speak(ans)
            add_to_context("what is the time", ans)

        # ----- Wikipedia -----
        elif "wikipedia" in query:
            q = query.replace("wikipedia", "").strip()
            search_wikipedia(q)

        # ----- Open websites -----
        elif "open youtube" in query:
            open_website("https://youtube.com", "YouTube")

        elif "open google" in query:
            open_website("https://google.com", "Google")

        elif "open gmail" in query:
            open_website("https://mail.google.com", "Gmail")

        elif "open stackoverflow" in query:
            open_website("https://stackoverflow.com", "Stack Overflow")

        # ----- Apps (change paths to match your system) -----
        elif "open chrome" in query:
            open_app(r"C:\Program Files\Google\Chrome\Application\chrome.exe", "Google Chrome")

        elif "open vs code" in query or "open code" in query:
            open_app(r"C:\Users\Public\AppData\Local\Programs\Microsoft VS Code\Code.exe", "Visual Studio Code")

        elif "open notepad" in query:
            subprocess.Popen("notepad.exe")
            speak("Opening Notepad.")

        # ----- System control -----
        elif "lock system" in query or "lock the system" in query:
            lock_system()

        elif "shutdown system" in query or "shut down system" in query:
            shutdown_system()

        elif "restart system" in query:
            restart_system()

        # ----- Play YouTube -----

        elif "play song" in query or "play music" in query:
            # if user mentions spotify, handle separately
            if "spotify" in query:
                song = (
                    query.replace("play song", "")
                    .replace("play music", "")
                    .replace("on spotify", "")
                    .replace("spotify", "")
                    .strip()
                )
                if song:
                    play_spotify_song(song)
                else:
                    speak("Which song should I play on Spotify?")
            else:
                song = (
                    query.replace("play song", "")
                    .replace("play music", "")
                    .strip()
                )
                if song:
                    play_youtube_song(song)
                else:
                    speak("Which song should I play?")

        # ----- WhatsApp -----
        elif "send whatsapp" in query or "send whatsapp message" in query:
            speak("What should I say?")
            msg = take_command()
            if msg != "none":
                # change to your number example: +9198xxxxxxx
                phone = "+911234567890"
                send_whatsapp_message(phone, msg)

        # ----- Email -----
        elif "send email" in query:
            speak("Using default email settings.")
            to_email = EMAIL_ADDRESS
            speak("What is the subject?")
            subject = take_command()
            speak("What is the message?")
            body = take_command()
            if subject != "none" and body != "none":
                send_email(to_email, subject, body)

        # ----- Memory -----
        elif "remember that" in query or "remember this" in query:
            text = query.replace("remember that", "").replace("remember this", "").strip()
            if not text:
                speak("What would you like me to remember?")
                text = take_command()
            if text != "none":
                remember(text)

        elif "what do you remember" in query or "recall memory" in query:
            recall_memory()

        # ----- Face recognition -----
        elif "face recognition" in query or "scan my face" in query:
            start_face_recognition()

        elif "open spotify" in query:
            open_spotify_app()

        # ----- AI fallback -----
        else:
            speak("Accessing higher functions.")
            ai_reply = ask_google_ai(query)
            speak(ai_reply)
            add_to_context(query, ai_reply)
