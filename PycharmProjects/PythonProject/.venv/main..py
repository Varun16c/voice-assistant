import os
import cv2  # From the second code
import pyautogui
import datetime
import tkinter as tk
from tkinter import Toplevel, Text, Scrollbar
import threading
import time
import pyttsx3
import speech_recognition as sr
import webbrowser
import requests
import pygetwindow as gw
from PIL import Image
import pytesseract
import smtplib
import schedule
import subprocess
from bs4 import BeautifulSoup
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
import logging
import ctypes
from pycaw.pycaw import AudioUtilities, IAudioEndpointVolume
from comtypes import CLSCTX_ALL
import keyboard
import sys
import platform

# --- Logging Configuration ---
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
# Suppress INFO messages from comtypes
logging.getLogger('comtypes').setLevel(logging.WARNING)

# --- API Keys ---
API_KEY = "AIzaSyC9BE3adg0ZU-q4w7iZEWNIuB5SZAY4Sng"
CSE_ID = "023ca187e0e8b4317"
YOUTUBE_API_KEY = "AIzaSyB5rbCKURCGG868riC0_HJl8Z7D5ZBfY5E"
OPENWEATHERMAP_API_KEY = "9bd26cf525b240569535cc920cc3bfd8"  # Replace with your API key

# --- Global Variables ---
search_results = []
search_query_history = []
youtube_results = []
NOTES_DIR = "offline_notes"
alarms = []
stop_listening_flag = False
recognizer = sr.Recognizer()
engine = pyttsx3.init()
engine.setProperty('rate', 200)
engine.setProperty('volume', 1)

# --- GUI Components ---
window = None
listen_button = None
output_record = None
volume_slider = None
rate_slider = None

# --- Run as Admin (Windows Only) ---
def run_as_admin():
    if platform.system() == "Windows":
        if ctypes.windll.shell32.IsUserAnAdmin():
            return
        else:
            ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, " ".join(sys.argv), None, 1)
            sys.exit()

# --- Voice Typing Feature ---
def voice_typing():
    speak("Please dictate the text you want to type. Say 'stop typing' when you are done.")
    punctuation_mapping = {
        "comma": ",", "period": ".", "question mark": "?", "exclamation mark": "!", "colon": ":", "semicolon": ";",
        "dash": "-", "quote": "\"", "apostrophe": "'", "at sign": "@", "hashtag": "#", "dollar sign": "$",
        "percent": "%", "ampersand": "&", "star": "*", "plus": "+", "equals": "=", "slash": "/",
        "backslash": "\\", "left parenthesis": "(", "right parenthesis": ")", "left bracket": "[",
        "right bracket": "]", "left brace": "{", "right brace": "}", "space": " ", "negation": "~",
        "underscore": "_", "less than": "<", "greater than": ">", "full stop": ".", "amper": "&",
        "left round bracket": "(", "right round bracket": ")",
    }
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        while True:
            try:
                audio = recognizer.listen(source, timeout=5)
                text = recognizer.recognize_google(audio)
                if "stop typing" in text.lower():
                    speak("Stopped typing.")
                    break
                for phrase, symbol in punctuation_mapping.items():
                    text = text.replace(phrase, symbol)
                pyautogui.typewrite(text + " ")
                speak(f"Typed: {text}")
            except sr.UnknownValueError:
                continue
            except sr.RequestError:
                speak("Could not connect to the speech recognition service.")
                break
            except Exception as e:
                speak(f"An error occurred: {str(e)}")
                break

# --- Text-to-Speech Function ---
def speak(text):
    engine.setProperty('rate', rate_slider.get())
    engine.setProperty('volume', volume_slider.get())
    engine.say(text)
    engine.runAndWait()

# --- Speech-to-Text Function ---
def listen():
    global stop_listening_flag
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        speak("Listening...")
        try:
            audio = recognizer.listen(source, timeout=5)
            command = recognizer.recognize_google(audio)
            return command.lower()
        except sr.UnknownValueError:
            if not stop_listening_flag:
                speak("Sorry, I couldn't understand that.")
            return None
        except sr.RequestError:
            if not stop_listening_flag:
                speak("Could not connect to the speech recognition service.")
            return None
        except Exception as e:
            if not stop_listening_flag:
                speak(f"An error occurred: {str(e)}")
            return None

# --- Display Chat Messages in GUI ---
def display_chat(user_text, assistant_text):
    output_record.config(state=tk.NORMAL)
    output_record.insert(tk.END, f"User: {user_text}\nAssistant: {assistant_text}\n\n")
    output_record.yview(tk.END)
    output_record.config(state=tk.DISABLED)

# --- Open Local Applications ---
def open_application(app_name):
    app_mapping = {
        "notepad": "notepad",
        "powerpoint": "start powerpnt",
        "excel": "start excel",
        "word": "start winword",
        "this pc": "explorer shell:MyComputerFolder",
        "linkedin": "https://www.linkedin.com",  # Will open in browser
        "microsoft edge": "start msedge",
        "recycle bin": "explorer shell:RecycleBinFolder",
        "visual studio code": "code",
        "vs code": "code"
    }
    if app_name.lower() in app_mapping:
        path = app_mapping[app_name.lower()]
        if path.startswith("http"):
            webbrowser.open(path)
            speak(f"Opening {app_name}.")
        else:
            os.system(path)
            speak(f"Opening {app_name}.")
    else:
        speak(f"Sorry, I cannot open {app_name}.")

def operate_word(command):
    word_app = win32.gencache.EnsureDispatch('Word.Application')
    word_app.Visible = True  # Make Word visible

    if "new document" in command:
        doc = word_app.Documents.Add()
        speak("New document created.")
    elif "add text" in command:
        text = command.replace("add text", "").strip()
        word_app.Selection.TypeText(text)
        speak(f"Added text: {text}")
    elif "save document" in command:
        speak("What name do you want to save the document as?")
        filename = listen()  # Get the filename from the user
        if filename:
            doc.SaveAs(os.path.join(os.path.expanduser("~"), f"{filename}.docx"))
            speak(f"Document saved as {filename}.")
    elif "close document" in command:
        word_app.ActiveDocument.Close(SaveChanges=True)
        speak("Document closed.")
    else:
        speak("Sorry, I didn't understand that command for Word.")


# --- Check if Application is Running ---
def is_application_running(app_name):
    try:
        output = subprocess.check_output("tasklist", shell=True, text=True)
        return app_name in output
    except Exception as e:
        speak(f"Could not check if {app_name} is running.")
        return False

# --- Close Local Applications ---
def close_application(app_name):
    app_mapping = {
        "notepad": "taskkill /im notepad.exe",
        "powerpoint": "taskkill /im POWERPNT.EXE",
        "excel": "taskkill /im EXCEL.EXE",
        "word": "taskkill /im WINWORD.EXE",
        "microsoft edge": "taskkill /im msedge.exe",
        "visual studio code": "taskkill /im Code.exe",
        "vs code": "taskkill /im Code.exe",
    }
    if app_name.lower() in app_mapping:
        os.system(app_mapping[app_name.lower()])
        speak(f"Closing {app_name}.")
    elif app_name.lower() in ["recycle bin", "this pc", "linkedin"]:
        speak(f"You cannot directly close {app_name} like a regular application.")
    else:
        speak(f"Sorry, I cannot close {app_name}.")

# --- Control Browser Window ---
def control_browser(command):
    try:
        browser_window = gw.getWindowsWithTitle('Google Chrome')[0]  # Adjust if using a different browser
        if 'maximize browser' in command:
            browser_window.maximize()
            speak("Maximizing browser window.")
        elif 'minimize browser' in command:
            browser_window.minimize()
            speak("Minimizing browser window.")
        elif 'close browser page' in command:
            pyautogui.hotkey('ctrl', 'w')
            speak("Closing current browser page.")
        elif 'page up' in command:
            pyautogui.press('pageup')
            speak("Scrolling page up.")
        elif 'page down' in command:
            pyautogui.press('pagedown')
            speak("Scrolling page down.")
        elif 'close browser' in command:
            browser_window.close()
            speak("Closing browser.")
        elif 'play video' in command:
            pyautogui.press('space')
            speak("Playing/Pausing video.")
        elif 'full screen' in command:
            pyautogui.press('f')
            speak("Toggling fullscreen mode.")
        elif 'go back' in command:
            pyautogui.hotkey('alt', 'left')
            speak("Going back in browser history.")
        elif 'go forward' in command:
            pyautogui.hotkey('alt', 'right')
            speak("Going forward in browser history.")
        elif 'refresh page' in command:
            pyautogui.press('f5')
            speak("Refreshing the page.")
        elif 'zoom in' in command:
            pyautogui.hotkey('ctrl', '+')
            speak("Zooming in.")
        elif 'zoom out' in command:
            pyautogui.hotkey('ctrl', '-')
            speak("Zooming out.")
        elif 'find' in command:
            query = command.replace("find", "").strip()
            if query:
                pyautogui.hotkey('ctrl', 'f')
                time.sleep(0.5)
                pyautogui.typewrite(query)
                speak(f"Searching for '{query}' on the page.")
            else:
                speak("What text do you want to find?")
        else:
            speak("Browser control command not recognized.")
    except IndexError:
        speak("No browser window found.")

# --- Set System Volume ---
def set_volume(percent):
    try:
        if platform.system() == "Windows":
            devices = AudioUtilities.GetSpeakers()
            interface = devices.Activate(IAudioEndpointVolume.iid, CLSCTX_ALL, None)
            volume = interface.QueryInterface(IAudioEndpointVolume)
            volume.SetMasterVolumeLevelScalar(percent / 100, None)
            speak(f"Setting volume to {percent} percent.")
        elif platform.system() == "Linux":
            os.system(f"pactl set-sink-volume @DEFAULT_SINK@ {percent}%")
            speak(f"Setting volume to {percent} percent.")
        elif platform.system() == "Darwin":  # macOS
            os.system(f"osascript -e 'set volume output volume {percent}'")
            speak(f"Setting volume to {percent} percent.")
        else:
            speak("Volume control is not supported on this operating system.")
    except Exception as e:
        speak(f"Could not set volume: {e}")
        logging.error(f"Error setting volume: {e}")

# --- Get Weather Information ---
def get_weather(city):
    if not OPENWEATHERMAP_API_KEY or OPENWEATHERMAP_API_KEY == "YOUR_OPENWEATHERMAP_API_KEY":
        speak("OpenWeatherMap API key is not configured. Please update it in the code.")
        return None
    base_url = "http://api.openweathermap.org/data/2.5/weather?"
    complete_url = base_url + "appid=" + OPENWEATHERMAP_API_KEY + "&q=" + city + "&units=metric"
    response = requests.get(complete_url)
    data = response.json()
    if data["cod"] != "404":
        main_data = data["main"]
        temperature = main_data["temp"]
        humidity = main_data["humidity"]
        weather_description = data["weather"][0]["description"]
        return f"The temperature in {city} is {temperature}°C with {humidity}% humidity. The weather is described as {weather_description}."
    else:
        return f"Could not find weather information for {city}."

# --- Get Top News Headlines ---
def get_news_headlines():
    if not NEWSAPI_ORG_API_KEY or NEWSAPI_ORG_API_KEY == "YOUR_NEWSAPI_ORG_API_KEY":
        speak("NewsAPI.org API key is not configured. Please update it in the code.")
        return None
    base_url = "https://newsapi.org/v2/top-headlines?"
    country = "in"  # You can change the country code
    complete_url = base_url + "country=" + country + "&apiKey=" + NEWSAPI_ORG_API_KEY
    response = requests.get(complete_url)
    data = response.json()
    headlines = []
    if data["status"] == "ok" and data["totalResults"] > 0:
        for article in data["articles"][:5]:
            headlines.append(article["title"])
        return "The top news headlines are: " + ", ".join(headlines)
    else:
        return "Could not fetch news headlines."

# --- Define a Word ---
def define_word(word):
    try:
        url = f"https://api.dictionaryapi.dev/api/v2/entries/en/{word}" # Corrected the URL
        response = requests.get(url)
        response.raise_for_status()
        data = response.json()
        if data and len(data[0]['meanings']) > 0 and len(data[0]['meanings'][0]['definitions']) > 0:
            definition = data[0]['meanings'][0]['definitions'][0]['definition']
            return f"The definition of {word} is: {definition}"
        else:
            return f"Could not find a definition for {word}."
    except requests.exceptions.RequestException as e:
        return f"Error fetching definition for {word}: {e}"
    except Exception as e:
        return f"An unexpected error occurred while defining {word}: {e}"

# --- Solve Math Problems ---
def solve_math_problem(expression):
    try:
        result = eval(expression)
        return f"The answer is {result}"
    except (SyntaxError, TypeError):
        return "Sorry, I couldn't solve that mathematical expression."

# --- Save Offline Notes ---
def save_note(content, is_journal=False):
    if not os.path.exists(NOTES_DIR):
        os.makedirs(NOTES_DIR)
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"{NOTES_DIR}/note_{timestamp}.txt" if not is_journal else f"{NOTES_DIR}/journal_{timestamp}.txt"
    try:
        with open(filename, "w") as f:
            f.write(content)
        logging.info(f"Note saved to {filename}")
    except Exception as e:
        speak(f"Could not save note: {e}")
        logging.error(f"Error saving note: {e}")

# --- Open Offline Notes Directory ---
def open_notes():
    if os.path.exists(NOTES_DIR):
        try:
            subprocess.Popen(f'explorer "{NOTES_DIR}"') if platform.system() == "Windows" else subprocess.Popen(['open', NOTES_DIR]) if platform.system() == "Darwin" else subprocess.Popen(['xdg-open', NOTES_DIR])
            speak("Opening your notes.")
        except OSError as e:
            speak(f"Could not open the notes directory: {e}")
    else:
        speak("No notes found yet.")

def perform_task(command):
    global search_results, search_query_history, youtube_results

    if not command:
        return

        # --- Enhanced Web Interaction and Information Retrieval ---
        if command.startswith('open '):
            website = command[5:].strip()
            # Corrected logic to properly open websites
            if '.' in website:
                if not website.startswith("http://") and not website.startswith("https://"):
                    website = "https://" + website  # Ensure the URL starts with https://
                webbrowser.open(website)
                speak(f"Opening {website}")
                display_chat(f"{command}", f"Opening {website}")
            else:
                open_application(website)
            # Check if the application opened is Word or PowerPoint
            if app_name.lower() in ["word", "microsoft word"]:
                speak("What would you like to do in Word?")
                word_command = listen()  # Get the command for Word
                operate_word(word_command)
            elif app_name.lower() in ["powerpoint", "microsoft powerpoint"]:
                speak("What would you like to do in PowerPoint?")
                ppt_command = listen()  # Get the command for PowerPoint
                operate_powerpoint(ppt_command)

    elif 'go back' in command:
        control_browser(command)
    elif 'go forward' in command:
        control_browser(command)
    elif 'refresh page' in command:
        control_browser(command)
    elif 'zoom in' in command:
        control_browser(command)
    elif 'zoom out' in command:
        control_browser(command)
    elif 'find' in command:
        control_browser(command)
    elif command.startswith('download '):
        url = command[9:].strip()
        if not url.startswith("http"):
            url = "https://" + url
        webbrowser.open(url)
        speak(f"Opening the download link for {url}. The download should start shortly.")
        display_chat(f"{command}", f"Opening the download link for {url}.")
    elif command.startswith('search'):
        parts = command.split(' for ')
        if len(parts) == 2:
            website = parts[0].split('search ')[1]
            query = parts[1]
            search_query = f"{query} site:{website.lower().replace(' ', '')}.com"
            if website.lower() == 'wikipedia':
                search_query = f"{query} site:wikipedia.org"
            elif website.lower() == 'amazon':
                search_query = f"{query} site:amazon.in"
            search_web(search_query)
            search_query_history.append(query)
            webbrowser.open(f"https://www.google.com/search?q={search_query}")
        else:
            search_query = command.replace("search", "").strip()
            if search_query:
                search_web(search_query)
                search_query_history.append(search_query)
                webbrowser.open(f"https://www.google.com/search?q={search_query}")
            else:
                speak("Please specify what you want to search for.")
                display_chat(command, "Please specify what you want to search for.")
    elif 'image search for' in command:
        query = command.replace("image search for", "").strip()
        if query:
            webbrowser.open(f"https://www.google.com/search?q={query}&tbm=isch")
            speak(f"Searching Google Images for {query}")
            display_chat(command, f"Searching Google Images for {query}")
        else:
            speak("What image are you looking for?")
    elif 'news search for' in command:
        query = command.replace("news search for", "").strip()
        if query:
            webbrowser.open(f"https://www.google.com/search?q={query}&tbm=nws")
            speak(f"Searching Google News for {query}")
            display_chat(command, f"Searching Google News for {query}")
        else:
            speak("What news are you looking for?")
    elif 'what\'s the weather like in' in command:
        city = command.split('in')[-1].strip()
        weather_info = get_weather(city)
        if weather_info:
            speak(weather_info)
            display_chat(command, weather_info)
        else:
            speak("Could not retrieve weather information.")
            display_chat(command, "Could not retrieve weather information.")
    elif 'what are the top news headlines' in command:
        headlines = get_news_headlines()
        if headlines:
            speak(headlines)
            display_chat(command, headlines)
        else:
            speak("Could not retrieve news headlines.")
            display_chat(command, "Could not retrieve news headlines.")
    elif 'what is the definition of' in command:
        word = command.split('of')[-1].strip()
        definition = define_word(word)
        if definition:
            speak(definition)
            display_chat(command, definition)
        else:
            speak(f"Could not find the definition for {word}.")
            display_chat(command, f"Could not find the definition for {word}.")
    elif 'what is' in command and 'plus' in command:
        expression = command.replace('what is', '').strip()
        result = solve_math_problem(expression)
        speak(result)
        display_chat(command, result)

    # --- Existing Functionality ---
    elif 'open google' in command:
        webbrowser.open("https://www.google.com")
        speak("Opening Google")
        display_chat(command, "Opening Google")
    elif 'open youtube' in command:
        webbrowser.open("https://www.youtube.com") # Corrected YouTube URL
        speak("Opening YouTube")
        display_chat(command, "Opening YouTube")
    elif 'open facebook' in command:
        webbrowser.open("https://www.facebook.com")
        speak("Opening Facebook")
        display_chat(command, "Opening Facebook")
    elif 'open twitter' in command:
        webbrowser.open("https://www.twitter.com")
        speak("Opening Twitter")
        display_chat(command, "Opening Twitter")
    elif 'open instagram' in command:
        webbrowser.open("https://www.instagram.com")
        speak("Opening Instagram")
        display_chat(command, "Opening Instagram")
    elif 'open moodle' in command:
        webbrowser.open("https://elearn.apsit.edu.in/moodle/?redirect=0")
        speak("Opening e-learning platform")
        display_chat(command, "Opening e-learning platform")
    elif 'search' in command and 'for' not in command:
        search_query = command.replace("search", "").strip()
        if search_query:
            search_web(search_query)
            search_query_history.append(search_query)
            webbrowser.open(f"https://www.google.com/search?q={search_query}")
        else:
            speak("Please specify what you want to search for.")
            display_chat(command, "Please specify what you want to search for.")
    elif 'open' in command and 'link' in command:
        link_number = extract_link_number(command)
        if link_number is not None:
            if 1 <= link_number <= len(search_results):
                webbrowser.open(search_results[link_number - 1]["url"])
                speak(f"Opening the {ordinal(link_number)} link: {search_results[link_number - 1]['title']}")
                display_chat(command, f"Opening the {ordinal(link_number)} link: {search_results[link_number - 1]['title']}")
            else:
                speak(f"Sorry, the link number {link_number} is out of range. Please try a number between 1 and {len(search_results)}.")
                display_chat(command, f"Sorry, the link number {link_number} is out of range.")
        else:
            speak("Sorry, I couldn't find a valid link number in your command.")
            display_chat(command, "Sorry, I couldn't find a valid link number.")
    elif 'generate more' in command:
        if search_query_history:
            speak("Fetching more results...")
            search_web(search_query_history[-1])
        else:
            speak("No previous search results to generate more from.")
            display_chat(command, "No previous search results to generate more from.")
    elif 'read the screen' in command:
        read_screen()
    elif 'minimize browser' in command or 'maximize browser' in command or 'close browser page' in command or 'page up' in command or 'page down' in command or 'close browser' in command or 'play video' in command or 'full screen' in command:
        control_browser(command)
    elif "send email" in command:
        speak("Who do you want to send the email to?")
        recipient = listen()
        speak("What is the subject?")
        subject = listen()
        speak("What is the message?")
        body = listen()
        send_email(recipient, subject, body)
    elif "set a reminder" in command:
        speak("What time do you want to set the reminder for? (in HH:MM format)")
        reminder_time = listen()
        speak("What is the reminder message?")
        message = listen()
        schedule_reminder(reminder_time, message)
    elif "what time is it" in command:
        current_time = datetime.datetime.now().strftime("%H:%M")
        speak(f"The current time is {current_time}.")
        display_chat(command, f"The current time is {current_time}.")
    elif "open notepad" in command:
        os.system("notepad")
        speak("Opening Notepad.")
        display_chat(command, "Opening Notepad.")
    elif 'type' in command or 'type the text' in command:
        voice_typing()
    elif 'open' in command and not command.startswith('open http') and not command.startswith('open link'):
        app_name = command.replace("open", "").strip()
        open_application(app_name)
    elif 'close' in command:
        app_name = command.replace("close", "").strip()
        close_application(app_name)
    elif "exit" in command or "quit" in command:
        speak("Goodbye!")
        exit()
    elif 'play' in command and 'on youtube' in command:
        video_query = command.replace("play", "").replace("on youtube", "").strip()
        if video_query:
            webbrowser.open(f"https://www.youtube.com/results?search_query={requests.utils.quote(video_query)}") # Corrected Youtube URL
            speak(f"Opening YouTube and searching for {video_query}")
            display_chat(command, f"Opening YouTube and searching for {video_query}")
        else:
            speak("Please specify what you want to play on YouTube.")
            display_chat(command, "Please specify what you want to play on YouTube.")
    elif 'scroll up' in command:
        pyautogui.scroll(100)
        speak("Scrolling up.")
        display_chat(command, "Scrolling up.")
    elif 'scroll down' in command:
        pyautogui.scroll(-100)
        speak("Scrolling down.")
        display_chat(command, "Scrolling down.")
    elif 'scroll left' in command:
        pyautogui.hscroll(-100)
        speak("Scrolling left.")
        display_chat(command, "Scrolling left.")
    elif 'scroll right' in command:
        pyautogui.hscroll(100)
        speak("Scrolling right.")
        display_chat(command, "Scrolling right.")
    elif 'pause' in command:
        keyboard.press_and_release('play/pause media')
        speak("Paused.")
    elif 'start video' in command:  # Modified this block to use control_browser
        control_browser("play video")
        speak("Starting the video on the browser.")
        display_chat(command, "Starting the video on the browser.")
    elif 'forward' in command:
        keyboard.press_and_release('next track')
        speak("Skipping forward.")
    elif 'backward' in command:
        keyboard.press_and_release('previous track')
        speak("Skipping backward.")
    elif 'press up' in command:
        pyautogui.press('up')
    elif 'press down' in command:
        pyautogui.press('down')
    elif 'press left' in command:
        pyautogui.press('left')
    elif 'press right' in command:
        pyautogui.press('right')
    elif 'press insert' in command:
        pyautogui.press('insert')
    elif 'press delete' in command:
        pyautogui.press('delete')
    elif 'press enter' in command:
        pyautogui.press('enter')
    elif 'press windows' in command:
        pyautogui.press('win')
    elif 'increase volume' in command:
        if platform.system() == "Windows":
            ctypes.windll.user32.keybd_event(0xAF, 0, 0, 0)
            speak("Increasing volume.")
        else:
            speak("Volume key press simulation is only fully supported on Windows.")
    elif 'decrease volume' in command:
        if platform.system() == "Windows":
            ctypes.windll.user32.keybd_event(0xAE, 0, 0, 0)
            speak("Decreasing volume.")
        else:
            speak("Volume key press simulation is only fully supported on Windows.")
    elif 'mute volume' in command:
        if platform.system() == "Windows":
            ctypes.windll.user32.keybd_event(0xAD, 0, 0, 0)
            speak("Muting volume.")
        else:
            speak("Volume key press simulation is only fully supported on Windows.")
    elif 'unmute volume' in command:
        if platform.system() == "Windows":
            ctypes.windll.user32.keybd_event(0xAD, 0, 0, 0)
            speak("Unmuting volume.")
        else:
            speak("Volume key press simulation is only fully supported on Windows.")
    elif 'set volume' in command:
        try:
            percent = int([word for word in command.split() if word.isdigit()][0])
            if 0 <= percent <= 100:
                set_volume(percent)
            else:
                speak("Please specify a volume between 0 and 100.")
        except IndexError:
            speak("I didn't catch that. Please say a volume between 0 and 100.")
        except ValueError:
            speak("Invalid volume percentage.")
    elif 'increase brightness' in command:
        if platform.system() == "Windows":
            os.system(
                "powershell.exe -Command \"(Get-WmiObject -Namespace root/wmi -Class WmiMonitorBrightnessMethods).WmiSetBrightness(1, (Get-WmiObject -Namespace root/wmi -Class WmiMonitorBrightness).CurrentBrightness + 10)\"")
            speak("Increasing brightness.")
        else:
            speak("Brightness control is not fully supported on this operating system yet.")
    elif 'decrease brightness' in command:
        if platform.system() == "Windows":
            os.system(
                "powershell.exe -Command \"(Get-WmiObject -Namespace root/wmi -Class WmiMonitorBrightnessMethods).WmiSetBrightness(1, (Get-WmiObject -Namespace root/wmi -Class WmiMonitorBrightness).CurrentBrightness - 10)\"")
            speak("Decreasing brightness.")
        else:
            speak("Brightness control is not fully supported on this operating system yet.")
    elif 'refresh pc' in command:
        os.system(
            "powershell.exe -Command \"Get-Process | Where-Object { $.MainWindowTitle -ne '' } | ForEach-Object { $.CloseMainWindow() }\"") # Corrected PowerShell command
        speak("Refreshing the PC.")
    elif 'shutdown' in command:
        os.system("shutdown /s /t 1")
        speak("Shutting down the PC.")
    elif 'caps lock on' in command:
        if platform.system() == "Windows":
            if not ctypes.windll.user32.GetKeyState(0x14) & 1:
                ctypes.windll.user32.keybd_event(0x14, 0, 0, 0)
                ctypes.windll.user32.keybd_event(0x14, 0, 2, 0)
                speak("Caps Lock is now on.")
        else:
            speak("Caps Lock control via key press simulation is only fully supported on Windows.")
    elif 'caps lock off' in command:
        if platform.system() == "Windows":
            if ctypes.windll.user32.GetKeyState(0x14) & 1:
                ctypes.windll.user32.keybd_event(0x14, 0, 0, 0)
                ctypes.windll.user32.keybd_event(0x14, 0, 2, 0)
                speak("Caps Lock is now off.")
        else:
            speak("Caps Lock control via key press simulation is only fully supported on Windows.")

    # --- Offline Notes and Journaling Commands ---
    elif 'take a note' in command:
        speak("What note would you like to take?")
        note_content = listen()
        if note_content:
            save_note(note_content)
            speak("Note saved.")
            display_chat("take a note", "Note saved.")
        else:
            speak("Could not capture the note.")
            display_chat("take a note", "Could not capture the note.")
    elif 'open notes' in command:
        open_notes()
    elif 'start journaling' in command:
        speak("Start speaking your journal entry. Say 'stop journaling' when you are done.")
        journal_entry = ""
        while True:
            entry_part = listen()
            if entry_part and "stop journaling" in entry_part.lower():
                break
            elif entry_part:
                journal_entry += entry_part + " "
        if journal_entry:
            save_note(journal_entry, is_journal=True)
            speak("Journal entry saved.")
            display_chat("start journaling", "Journal entry saved.")
        else:
            speak("No journal entry recorded.")
            display_chat("start journaling", "No journal entry recorded.")

    # --- Offline Alarm Clock ---
    elif 'set an alarm for' in command:
        try:
            time_str = command.split('for')[-1].strip()
            alarm_time = datetime.datetime.strptime(time_str, "%H:%M").time()

            now = datetime.datetime.now().time()
            alarm_datetime = datetime.datetime.combine(datetime.date.today(), alarm_time)
            now_datetime = datetime.datetime.combine(datetime.date.today(), now)

            if alarm_datetime <= now_datetime:
                alarm_datetime += datetime.timedelta(days=1)

            schedule.every().day.at(alarm_datetime.strftime("%H:%M")).do(lambda: speak("Alarm ringing!"))
            alarms.append(alarm_datetime.strftime("%H:%M"))

            speak(f"Alarm set for {alarm_datetime.strftime('%I:%M %p')}.")
            display_chat("set an alarm", f"Alarm set for {alarm_datetime.strftime('%I:%M %p')}.")
        except ValueError:
            speak("Invalid time format. Please use HH:MM format (e.g., 08:30).")
            display_chat("set an alarm", "Invalid time format.")

    # --- Basic Offline File Management ---
    elif command.startswith('open file'):
        filename = command.replace('open file', '').strip()
        if os.path.exists(filename):
            try:
                os.startfile(filename) if platform.system() == "Windows" else subprocess.run(['open', filename]) if platform.system() == "Darwin" else subprocess.run(['xdg-open', filename])
                speak(f"Opening {filename}.")
                display_chat(command, f"Opening {filename}.")
            except FileNotFoundError:
                speak(f"File not found: {filename}.")
                display_chat(command, f"File not found: {filename}.")
                logging.error(f"File not found: {filename}")
            except Exception as e:
                speak(f"Could not open {filename}: {e}")
                display_chat(command, f"Could not open {filename}: {e}.")
                logging.error(f"Error opening {filename}: {e}")
        else:
            speak(f"File not found: {filename}.")
            display_chat(command, f"File not found: {filename}.")
            logging.error(f"File not found: {filename}")
    elif command.startswith('create folder'):
        folder_name = command.replace('create folder', '').strip()
        if not os.path.exists(folder_name):
            try:
                os.makedirs(folder_name)
                speak(f"Folder '{folder_name}' created.")
                display_chat(command, f"Folder '{folder_name}' created.")
            except Exception as e:
                speak(f"Could not create folder '{folder_name}': {e}")
                display_chat(command, f"Could not create folder '{folder_name}': {e}.")
                logging.error(f"Error creating folder '{folder_name}': {e}")
        else:
            speak(f"Folder '{folder_name}' already exists.")
            display_chat(command, f"Folder '{folder_name}' already exists.")
            logging.info(f"Folder '{folder_name}' already exists.")
    elif command.startswith('list files in'):
        folder_path = command.replace('list files in', '').strip()
        if os.path.exists(folder_path) and os.path.isdir(folder_path):
            try:
                files = os.listdir(folder_path)
                if files:
                    speak(f"Files in '{folder_path}': {', '.join(files)}")
                    display_chat(command, f"Files in '{folder_path}': {', '.join(files)}.")
                    logging.info(f"Files listed in '{folder_path}'.")
                else:
                    speak(f"No files found in '{folder_path}'.")
                    display_chat(command, f"No files found in '{folder_path}'.")
                    logging.info(f"No files found in '{folder_path}'.")
            except Exception as e:
                speak(f"Could not list files in '{folder_path}': {e}")
                display_chat(command, f"Could not list files in '{folder_path}': {e}.")
                logging.error(f"Error listing files in '{folder_path}': {e}")
        else:
            speak(f"Folder not found: '{folder_path}'.")
            display_chat(command, f"Folder not found: '{folder_path}'.")
            logging.info(f"Folder not found: '{folder_path}'.")

    # --- Offline Help ---
    elif 'open offline help' in command:
        try:
            offline_manual_content = """
            Available Voice Commands:

            General:
            - what time is it
            - open notepad
            - type (starts voice typing mode)
            - open [application name] (e.g., open word, open excel)
            - close [application name] (e.g., close notepad, close chrome)
            - exit
            - quit
            - refresh pc
            - shutdown
            - take a note
            - open notes
            - start journaling
            - set an alarm for [HH:MM]

            Web Browse:
            - open google
            - open youtube
            - open facebook
            - open twitter
            - open instagram
            - open moodle
            - open [website address] (e.g., open google.com)
            - go back
            - go forward
            - refresh page
            - zoom in
            - zoom out
            - find [keyword]
            - download [file URL]
            - search [website] for [topic] (e.g., search wikipedia for history of india)
            - search [query] (opens Google search results in browser)
            - image search for [subject]
            - news search for [topic]
            - open link [number/first/second/...] (opens the specified Google search result)
            - generate more (generates more Google search results for the last query)
            - minimize browser
            - maximize browser
            - close browser page
            - page up
            - page down
            - close browser
            - play video (tries to play/pause the current video in browser)
            - full screen (toggles fullscreen mode in browser)

            Information Retrieval:
            - what's the weather like in [city]?
            - what is the definition of [word]?
            - what is [number] plus [number]? (and similar basic math)

            YouTube:
            - play [video name] (plays the first result on YouTube)
            - search youtube for [search query] (searches YouTube and stores results)
            - play first video
            - play second video
            - ...
            - play tenth video
            - play [video name] on youtube

            Email:
            - send email (prompts for recipient, subject, and body)

            Reminders:
            - set a reminder (prompts for time in HH:MM format and the reminder message)

            Screen Reading:
            - read the screen (reads text from the screen using OCR)

            Assistant Control:
            - stop listening
            - open offline help

            New Features:
            - scroll up
            - scroll down
            - scroll left
            - scroll right
            - pause (media)
            - start video (starts playing the video in the web browser if present and focused)
            - forward (media)
            - backward (media)
            - press up
            - press down
            - press left
            - press right
            - press insert
            - press delete
            - press enter
            - press windows
            - increase volume
            - decrease volume
            - mute volume
            - unmute volume
            - set volume [0-100]
            - increase brightness
            - decrease brightness
            - caps lock on
            - caps lock off
            - type the text (alias for type)
            - open file [filename]
            - create folder [folder name]
            - list files in [folder name]

            Window Management:
            - move window to left
            - move window to right
            - move window to center
            - maximize this window
            - minimize this window
            - restore this window
            - switch to [application name] (e.g., switch to notepad)
            """
            help_window = Toplevel(window)
            help_window.title("Offline Manual")
            help_text_area = Text(help_window, wrap=tk.WORD, font=("Segoe UI", 12))
            help_text_area.insert(tk.END, offline_manual_content)
            help_text_area.config(state=tk.DISABLED)
            help_text_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
            center_window(help_window)
            speak("Opening the offline manual.")
            display_chat("open offline help", "Opening the offline manual.")
        except Exception as e:
            speak(f"Could not open offline manual: {e}")
            display_chat("open offline help", f"Could not open offline manual: {e}.")
            logging.error(f"Error opening offline manual: {e}")

    # --- Deeper Application and System Control ---
    elif 'move window to left' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                screen_width, screen_height = pyautogui.size()
                active_window.moveTo(0, active_window.top)
                active_window.resizeTo(screen_width // 2, screen_height)
                speak("Moved window to the left.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not move window: {e}")
            logging.error(f"Error moving window: {e}")
    elif 'move window to right' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                screen_width, screen_height = pyautogui.size()
                active_window.moveTo(screen_width // 2, active_window.top)
                active_window.resizeTo(screen_width // 2, screen_height)
                speak("Moved window to the right.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not move window: {e}")
            logging.error(f"Error moving window: {e}")
    elif 'move window to center' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                screen_width, screen_height = pyautogui.size()
                window_width = active_window.width
                window_height = active_window.height
                x = (screen_width - window_width) // 2
                y = (screen_height - window_height) // 2
                active_window.moveTo(x, y)
                speak("Moved window to the center.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not move window: {e}")
            logging.error(f"Error moving window: {e}")
    elif 'maximize this window' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                active_window.maximize()
                speak("Maximized the window.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not maximize window: {e}")
            logging.error(f"Error maximizing window: {e}")
    elif 'minimize this window' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                active_window.minimize()
                speak("Minimized the window.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not minimize window: {e}")
            logging.error(f"Error minimizing window: {e}")
    elif 'restore this window' in command:
        try:
            active_window = gw.getActiveWindow()
            if active_window:
                active_window.restore()
                speak("Restored the window.")
            else:
                speak("No active window found.")
        except Exception as e:
            speak(f"Could not restore window: {e}")
            logging.error(f"Error restoring window: {e}")
    elif 'switch to' in command:
        app_name_to_switch = command.replace('switch to', '').strip()
        try:
            windows = gw.getWindowsWithTitle(app_name_to_switch)
            if windows:
                windows[0].activate()
                speak(f"Switched to {app_name_to_switch}.")
            else:
                speak(f"No window found with the title '{app_name_to_switch}'.")
        except Exception as e:
            speak(f"Could not switch application: {e}")
            logging.error(f"Error switching application: {e}")

    else:
        speak("I am not sure how to help with that.")
        display_chat(command, "I am not sure how to help with that.")

# --- Extract Link Number from Command ---
def extract_link_number(command):
    try:
        words = command.split()
        if len(words) > 1:
            link_keyword = words[1].lower()
            if link_keyword.isdigit():
                return int(link_keyword)
            elif link_keyword in ["first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "ninth", "tenth"]:
                return ["first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "ninth", "tenth"].index(link_keyword) + 1
        return None
    except Exception as e:
        print(f"Oops! Something went wrong while extracting the link number. Please try again.")
        logging.error(f"Error extracting link number: {e}")
        return None


# --- Get Ordinal Suffix for Numbers ---
def ordinal(n):
    suffix = ["th", "st", "nd", "rd"] + ["th"] * 6
    return str(n) + suffix[n % 10] if not 10 <= n % 100 <= 20 else str(n) + "th"

# --- Search the Web using Google Custom Search API ---
def search_web(query):
    global search_results

    search_url = f"https://www.googleapis.com/customsearch/v1?q={query}&key={API_KEY}&cx={CSE_ID}"

    response = requests.get(search_url)
    if response.status_code == 200:
        data = response.json()

        new_results = []
        for item in data.get("items", []):
            title = item['title']
            link = item['link']
            new_results.append({"title": title, "url": link})

        if query.lower().startswith('generate more'):
            search_results.extend(new_results)
        else:
            search_results = new_results

        output_record.config(state=tk.NORMAL)
        output_record.delete(1.0, tk.END)

        if search_results:
            for idx, result in enumerate(search_results, start=1):
                title = result['title']
                link = result['url']
                output_record.insert(tk.END, f"{idx}. {title}: {link}\n")

            output_record.config(state=tk.DISABLED)

            speak(f"Found {len(search_results)} results for {query}")
            display_chat(query, f"Found {len(search_results)} results.")
            logging.info(f"Found {len(search_results)} results for query: {query}")

        else:
            speak("Sorry, no results found.")
            display_chat(query, "Sorry, no results found.")
            logging.info(f"No results found for query: {query}")
    else:
        speak("Sorry, there was an issue fetching the search results.")
        display_chat(query, "Error in fetching search results.")
        logging.error(f"Error fetching search results for query: {query}, status code: {response.status_code}")

# --- Search YouTube (Opens in Browser) ---
def perform_Youtube(query):
    global youtube_results
    if not query:
        logging.warning("perform_Youtube called with empty query")
        return

    search_url = f"https://www.youtube.com/results?search_query={requests.utils.quote(query)}" # Corrected Youtube URL
    webbrowser.open(search_url)
    speak(f"Opening YouTube and searching for {query}")
    logging.info(f"Opening YouTube and searching for: {query}")
    youtube_results = [] # The previous logic for scraping YouTube is unreliable and often breaks due to website changes. Opening the search results directly is more robust.

# --- Read Text from Screen using OCR ---
def read_screen():
    screenshot = pyautogui.screenshot()
    screenshot.save("screenshot.png")
    img = cv2.imread("screenshot.png")
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    text = pytesseract.image_to_string(gray)

    if text.strip():
        speak(f"Here is the text I found on the screen: {text}")
        display_chat("Read the screen", f"{text}")
        logging.info(f"Text read from screen: {text}")
    else:
        speak("Sorry, I couldn't read any text from the screen.")
        display_chat("Read the screen", "Sorry, I couldn't read any text from the screen.")
        logging.info("No text found on the screen.")

# --- Send Email using SMTP ---
def send_email(to, subject, body):
    from_email = "varunchoudhary162004@gmail.com"  # Replace with your email
    password = "&HjVarun16062004&"  # Replace with your password

    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as server:
            server.starttls()
            server.login(from_email, password)
            message = f"Subject: {subject}\n\n{body}"
            server.sendmail(from_email, to, message)
            speak("Email sent successfully.")
            logging.info(f"Email sent to {to} with subject '{subject}'.")
    except Exception as e:
        speak("Failed to send email.")
        logging.error(f"Failed to send email to {to}: {e}")

# --- Schedule Reminders ---
def schedule_reminder(reminder_time, message):
    try:
        schedule.every().day.at(reminder_time).do(lambda: speak(message))
        logging.info(f"Reminder scheduled for {reminder_time} with message: {message}")
    except Exception as e:
        logging.error(f"Error scheduling reminder for {reminder_time}: {e}")

# --- Start Listening for Commands ---
def start_listening():
    global stop_listening_flag
    while not stop_listening_flag:
        command = listen()
        if command:
            perform_task(command)
        time.sleep(1)

# --- Action on Listen Button Click ---
def on_listen_button_click():
    global stop_listening_flag
    speak("Hello, I am your AI assistant")
    speak("I'm listening...")
    listen_button.config(state=tk.DISABLED)
    stop_listening_flag = False
    listening_thread = threading.Thread(target=start_listening, daemon=True)
    listening_thread.start()

# --- Action on Stop Button Click ---
def on_stop_button_click():
    global stop_listening_flag
    speak("Stopping the assistant.")
    listen_button.config(state=tk.NORMAL)
    stop_listening_flag = True

# --- Clear Chat History ---
def clear_chat():
    output_record.config(state=tk.NORMAL)
    output_record.delete(1.0, tk.END)
    output_record.config(state=tk.DISABLED)

# --- Show About Information ---
def show_about():
    speak("This is a voice assistant built with Python and Tkinter.")
    display_chat("About: Voice Assistant - Built with Python and Tkinter", "")

# --- Center a Tkinter Window ---
def center_window(window):
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    window_width = window.winfo_width()
    window_height = window.winfo_height()
    x = int((screen_width / 2) - (window_width / 2))
    y = int((screen_height / 2) - (window_height / 2))
    window.geometry(f'+{x}+{y}')

# --- Create Offline Manual GUI ---
def create_manual_gui():
    manual_window = Toplevel(window)
    manual_window.title("Voice Assistant Manual")
    manual_text = """
    Available Voice Commands:

    General:
    - what time is it
    - open notepad
    - type (starts voice typing mode)
    - open [application name] (e.g., open word, open excel)
    - close [application name] (e.g., close notepad, close chrome)
    - exit
    - quit
    - refresh pc
    - shutdown
    - take a note
    - open notes
    - set an alarm for [HH:MM]

    Web Browse:
    - open google
    - open youtube
    - open facebook
    - open twitter
    - open instagram
    - open moodle
    - open [website address] (e.g., open google.com)
    - go back
    - go forward
    - refresh page
    - zoom in
    - zoom out
    - find [keyword]
    - download [file URL]
    - search [website] for [topic] (e.g., search wikipedia for history of india)
    - search [query] (opens Google search results in browser)
    - image search for [subject]
    - news search for [topic]
    - open link [number/first/second/...] (opens the specified Google search result)
    - generate more (generates more Google search results for the last query)
    - minimize browser
    - maximize browser
    - close browser page
    - page up
    - page down
    - close browser
    - play video (tries to play/pause the current video in browser)
    - full screen (toggles fullscreen mode in browser)

    Information Retrieval:
    - what's the weather like in [city]?
    - what is the definition of [word]?
    - what is [number] plus [number]? (and similar basic math)

    YouTube:
    - play [video name] (plays the first result on YouTube)
    - search youtube for [search query] (searches YouTube and stores results)


    Email:
    - send email (prompts for recipient, subject, and body)

    Reminders:
    - set a reminder (prompts for time in HH:MM format and the reminder message)

    Screen Reading:
    - read the screen (reads text from the screen using OCR)

    Assistant Control:
    - stop listening

    New Features:
    - scroll up
    - scroll down
    - scroll left
    - scroll right
    - pause (media)
    - start video (starts playing the video in the web browser if present and focused)
    - forward (media)
    - backward (media)
    - press up
    - press down
    - press left
    - press right
    - press insert
    - press delete
    - press enter
    - press windows
    - increase volume
    - decrease brightness
    - caps lock on
    - caps lock off
    - type the text (alias for type)
    - open file [filename]
    - create folder [folder name]
    - list files in [folder name]

    Window Management:
    - move window to left
    - move window to right
    - move window to center
    - maximize this window
    - minimize this window
    - restore this window
    - switch to [application name] (e.g., switch to notepad)
    """
    text_area = Text(manual_window, wrap=tk.WORD, font=("Segoe UI", 12))
    text_area.insert(tk.END, manual_text)
    text_area.config(state=tk.DISABLED)
    text_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    manual_window.update_idletasks()
    center_window(manual_window)

# --- Show Offline Manual ---
def show_manual():
    create_manual_gui()

# --- Create the Main GUI Window ---
def create_gui():
    global listen_button, output_record, volume_slider, rate_slider, window

    window = tk.Tk()
    window.title("Voice Assistant")
    window.geometry("1200x700")
    window.config(bg="#121212")

    label = tk.Label(window, text="Voice Assistant", font=("Segoe UI", 22, 'bold'), bg="#121212", fg="white")
    label.pack(pady=10)

    output_record_frame = tk.Frame(window, bg="#121212")
    output_record_frame.pack(pady=10)

    output_record = tk.Text(output_record_frame, width=100, height=12, wrap=tk.WORD, font=("Segoe UI", 12),
                             state=tk.DISABLED, bg="#1e1e1e", fg="white", insertbackground="white")
    output_record.pack()

    control_frame = tk.Frame(window, bg="#121212")
    control_frame.pack(pady=20)

    listen_button = tk.Button(control_frame, text="Listen", font=("Segoe UI", 14), bg="#4CAF50", fg="white",
                             command=on_listen_button_click, width=15, height=2)
    listen_button.grid(row=0, column=0, padx=10, pady=5)

    stop_button = tk.Button(control_frame, text="Stop Listen", font=("Segoe UI", 14),
                             command=on_stop_button_click, width=15, height=2)
    stop_button.grid(row=0, column=1, padx=10, pady=5)

    clear_button = tk.Button(control_frame, text="Clear Chat", font=("Segoe UI", 14), command=clear_chat, width=15,
                             height=2)
    clear_button.grid(row=0, column=2, padx=10, pady=5)

    manual_button = tk.Button(control_frame, text="Manual", font=("Segoe UI", 14), command=show_manual, width=15, height=2)
    manual_button.grid(row=1, column=0, padx=10, pady=5)

    about_button = tk.Button(control_frame, text="About", font=("Segoe UI", 14), command=show_about, width=15, height=2)
    about_button.grid(row=1, column=1, padx=10, pady=5)

    quit_button = tk.Button(control_frame, text="Quit", font=("Segoe UI", 14), command=window.quit, width=15, height=2)
    quit_button.grid(row=1, column=2, padx=10, pady=5)

    speech_control_frame = tk.Frame(window, bg="#121212")
    speech_control_frame.pack(pady=10)

    rate_label = tk.Label(speech_control_frame, text="Speech Rate", font=("Segoe UI", 14), bg="#121212", fg="white")
    rate_label.pack(side=tk.LEFT, padx=10)
    rate_slider = tk.Scale(speech_control_frame, from_=50, to=300, orient=tk.HORIZONTAL, font=("Segoe UI", 14),
                            bg="#1e1e1e", fg="white", width=15)
    rate_slider.set(200)
    rate_slider.pack(side=tk.LEFT, padx=10)

    volume_label = tk.Label(speech_control_frame, text="Volume", font=("Segoe UI", 14), bg="#121212", fg="white")
    volume_label.pack(side=tk.LEFT, padx=10)
    volume_slider = tk.Scale(speech_control_frame, from_=0, to=1, orient=tk.HORIZONTAL, resolution=0.1,
                            font=("Segoe UI", 14), bg="#1e1e1e", fg="white", width=15)
    volume_slider.set(1)
    volume_slider.pack(side=tk.LEFT, padx=10)

    window.update_idletasks()
    center_window(window)

    window.mainloop()

# --- Main Execution Block ---
if __name__ == "__main__":  # Corrected from _name to _name_
    run_as_admin()  # Run as admin at the start
    create_gui()
    while True:
        schedule.run_pending()
        time.sleep(1)