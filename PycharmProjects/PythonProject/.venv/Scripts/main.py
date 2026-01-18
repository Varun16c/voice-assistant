import os
import pyautogui
import datetime
import tkinter as tk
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

# Initialize the recognizer and the text-to-speech engine
recognizer = sr.Recognizer()
engine = pyttsx3.init()

# Set properties for the speech engine
engine.setProperty('rate', 200)
engine.setProperty('volume', 1)

# API keys for Google Custom Search
API_KEY = "AIzaSyC9BE3adg0ZU-q4w7iZEWNIuB5SZAY4Sng"
CSE_ID = "023ca187e0e8b4317"
search_results = []

# GUI components
window = None
listen_button = None
output_record = None
volume_slider = None
rate_slider = None


def voice_typing():
    speak("Please dictate the text you want to type. Say 'stop typing' when you are done.")

    # Mapping of spoken phrases to punctuation
    punctuation_mapping = {
        "comma": ",",
        "period": ".",
        "question mark": "?",
        "exclamation mark": "!",
        "colon": ":",
        "semicolon": ";",
        "dash": "-",
        "quote": "\"",
        "apostrophe": "'",
        "at sign": "@",
        "hashtag": "#",
        "dollar sign": "$",
        "percent": "%",
        "ampersand": "&",
        "star": "*",
        "plus": "+",
        "equals": "=",
        "slash": "/",
        "backslash": "\\",
        "left parenthesis": "(",
        "right r": ")",
        "left bracket": "[",
        "right bracket": "]",
        "left brace": "{",
        "right brace": "}",
        "space": " ",
        "negation": "~",
        "underscore": "_",
        "less than": "<",
        "greater than": ">"
    }

    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        while True:
            try:
                audio = recognizer.listen(source, timeout=5)  # Listen for 5 seconds
                text = recognizer.recognize_google(audio)

                # Check for stop command
                if "stop typing" in text.lower():
                    speak("Stopped typing.")
                    break

                # Replace spoken phrases with corresponding punctuation
                for phrase, symbol in punctuation_mapping.items():
                    text = text.replace(phrase, symbol)

                # Type the recognized text immediately
                pyautogui.typewrite(text + " ")
                speak(f"Typed: {text}")  # Optional: feedback for each word typed

            except sr.UnknownValueError:
                # Ignore unrecognized speech
                continue
            except sr.RequestError:
                speak("Could not connect to the speech recognition service.")
                break
            except Exception as e:
                speak(f"An error occurred: {str(e)}")
                break


# Initialize pyttsx3 engine once
engine = pyttsx3.init()

def speak(text):
    """Uses the pre-initialized engine to convert text to speech."""
    engine.say(text)
    engine.runAndWait()


def listen():
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source)
        speak("Listening...")
        try:
            audio = recognizer.listen(source, timeout=5)
            command = recognizer.recognize_google(audio)
            return command.lower()
        except sr.UnknownValueError:
            speak("Sorry, I couldn't understand that.")
            return None
        except sr.RequestError:
            speak("Could not connect to the speech recognition service.")
            return None
        except Exception as e:
            speak(f"An error occurred: {str(e)}")
            return None


def display_chat(user_text, assistant_text):
    output_record.config(state=tk.NORMAL)
    output_record.insert(tk.END, f"{user_text}\n{assistant_text}\n\n")
    output_record.yview(tk.END)
    output_record.config(state=tk.DISABLED)


def open_application(app_name):
    if app_name == "notepad":
        os.system("notepad")
        speak("Opening Notepad.")
    elif app_name == "powerpoint":
        os.system("start powerpnt")  # Use 'start' to open PowerPoint
        speak("Opening PowerPoint.")
    elif app_name == "excel":
        os.system("start excel")  # Use 'start' to open Excel
        speak("Opening Excel.")
    elif app_name == "word":
        os.system("start winword")  # Use 'start' to open Word
        speak("Opening Word.")
    elif app_name == "this pc":
        os.system("explorer shell:MyComputerFolder")  # Opens This PC
        speak("Opening This PC.")
    elif app_name == "linkedin":
        webbrowser.open("https://www.linkedin.com")  # Opens LinkedIn in the default web browser
        speak("Opening LinkedIn.")
    elif app_name == "microsoft edge":
        os.system("start msedge")  # Use 'start' to open Microsoft Edge
        speak("Opening Microsoft Edge.")
    elif app_name == "recycle bin":
        os.system("explorer shell:RecycleBinFolder")  # Opens Recycle Bin
        speak("Opening Recycle Bin.")
    elif app_name == "visual studio code" or app_name == "vs code":
        os.system("code")  # Assumes 'code' command is available in PATH for VS Code
        speak("Opening Visual Studio Code.")
    else:
        speak(f"Sorry, I cannot open {app_name}.")


def is_application_running(app_name):
    """Check if the application is running."""
    try:
        # Use tasklist to check for running processes
        output = subprocess.check_output("tasklist", shell=True, text=True)
        return app_name in output
    except Exception as e:
        speak(f"Could not check if {app_name} is running.")
        return False


def close_application(app_name):
    if app_name == "notepad":
        os.system("taskkill /im notepad.exe")
        speak("Closing Notepad.")
    elif app_name == "powerpoint":
        os.system("taskkill /im POWERPNT.EXE")
        speak("Closing PowerPoint.")
    elif app_name == "excel":
        os.system("taskkill /im EXCEL.EXE")
        speak("Closing Excel.")
    elif app_name == "word":
        os.system("taskkill /im WINWORD.EXE")
        speak("Closing Word.")
    elif app_name == "microsoft edge":
        os.system("taskkill /im msedge.exe")
        speak("Closing Microsoft Edge.")
    elif app_name == "recycle bin":
        # Recycle Bin is a special folder, so we can't close it like a regular application
        speak("You cannot close the Recycle Bin like a regular application.")
    elif app_name == "visual studio code" or app_name == "vs code":
        os.system("taskkill /im Code.exe")  # For VS Code
        speak("Closing Visual Studio Code.")
    elif app_name == "this pc":
        # This PC is also a special folder, so we can't close it like a regular application
        speak("You cannot close This PC like a regular application.")
    elif app_name == "linkedin":
        # LinkedIn is opened in a web browser, so we can't close it directly
        speak("You need to close the LinkedIn tab in your web browser.")
    else:
        speak(f"Sorry, I cannot close {app_name}.")


def perform_task(command):
    global search_results

    if not command:
        return

    # Open common websites
    if 'open google' in command:
        webbrowser.open("https://www.google.com")
        speak("Opening Google")
        display_chat(f":User   {command}", "Assistant: Opening Google")
    elif 'open youtube' in command:
        webbrowser.open("https://www.youtube.com")
        speak("Opening YouTube")
        display_chat(f":User   {command}", "Assistant: Opening YouTube")
    elif 'open facebook' in command:
        webbrowser.open("https://www.facebook.com")
        speak("Opening Facebook")
        display_chat(f":User   {command}", "Assistant: Opening Facebook")
    elif 'open twitter' in command:
        webbrowser.open("https://www.twitter.com")
        speak("Opening Twitter")
        display_chat(f":User   {command}", "Assistant: Opening Twitter")
    elif 'open instagram' in command:
        webbrowser.open("https://www.instagram.com")
        speak("Opening Instagram")
        display_chat(f":User   {command}", "Assistant: Opening Instagram")
    elif 'open moodle' in command:
        webbrowser.open("https://elearn.apsit.edu.in/moodle/?redirect=0")
        speak("Opening e-learning platform")
        display_chat(f":User   {command}", "Assistant: Opening e-learning platform")
    # Search functionality
    elif 'search' in command:
        search_query = command.replace("search", "").strip()
        if search_query:
            search_web(search_query)
        else:
            speak("Please specify what you want to search for.")
            display_chat(":User  " + command, "Assistant: Please specify what you want to search for.")

    # Open specific search result link dynamically
    elif 'open' in command and 'link' in command:
        link_number = extract_link_number(command)
        if link_number is not None:
            if 1 <= link_number <= len(search_results):
                webbrowser.open(search_results[link_number - 1]["url"])
                speak(f"Opening the {ordinal(link_number)} link: {search_results[link_number - 1]['title']}")
                display_chat(f":User  {command}",
                             f"Assistant: Opening the {ordinal(link_number)} link: {search_results[link_number - 1]['title']}")
            else:
                speak(
                    f"Sorry, the link number {link_number} is out of range. Please try a number between 1 and {len(search_results)}.")
                display_chat(f":User  {command}", f"Assistant: Sorry, the link number {link_number} is out of range.")
        else:
            speak("Sorry, I couldn't find a valid link number in your command.")
            display_chat(f":User  {command}", "Assistant: Sorry, I couldn't find a valid link number.")

    # Generate more search results
    elif 'generate more' in command:
        if search_results:
            speak("Fetching more results...")
            search_web(" ".join(command.split()[2:]))
        else:
            speak("No previous search results to generate more from.")
            display_chat(f":User  {command}", "Assistant: No previous search results to generate more from.")

    elif 'read the screen' in command:
        read_screen()

    elif 'minimize browser' in command:
        minimize_browser()

    elif 'maximize browser' in command:
        maximize_browser()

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

    elif "read file" in command:
        speak("Please provide the file path.")
        file_path = listen()
        read_text_file(file_path)

    elif "what time is it" in command:
        current_time = datetime.datetime.now().strftime("%H:%M")
        speak(f"The current time is {current_time}.")
        display_chat(f":User  {command}", f"Assistant: The current time is {current_time}.")

    elif "open notepad" in command:
        os.system("notepad")
        speak("Opening Notepad.")
        display_chat(f":User  {command}", "Assistant: Opening Notepad.")

    elif 'open calculator' in command:
        os.system("calc")
        speak("Opening Calculator.")
        display_chat(f":User    {command}", "Assistant: Opening Calculator.")

    elif 'type' in command:
        voice_typing()

    elif 'open' in command:
        app_name = command.replace("open", "").strip()
        open_application(app_name)

    elif 'close' in command:
        app_name = command.replace("close", "").strip()
        close_application(app_name)

    elif "exit" in command or "quit" in command:
        speak("Goodbye!")
        exit()
    else:
        speak("I am not sure how to help with that.")
        display_chat(":User  " + command, "Assistant: I am not sure how to help with that.")


def extract_link_number(command):
    try:
        words = command.split()
        if len(words) > 1:
            link_keyword = words[1].lower()
            if link_keyword.isdigit():
                return int(link_keyword)
            elif link_keyword in ["first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "nineth",
                                  "tenth"]:
                return ["first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "nineth",
                        "tenth"].index(link_keyword) + 1
        return None
    except Exception as e:
        speak(f"An error occurred while extracting the link number: {str(e)}")
        return None


def ordinal(n):
    suffix = ["th", "st", "nd", "rd"] + ["th"] * 6
    return str(n) + suffix[n % 10] if not 10 <= n % 100 <= 20 else str(n) + "th"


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
            display_chat(f":User  {query}", f"Assistant: Found {len(search_results)} results.")
        else:
            speak("Sorry, no results found.")
            display_chat(f":User  {query}", "Assistant: Sorry, no results found.")
    else:
        speak("Sorry, there was an issue fetching the search results.")
        display_chat(f":User  {query}", "Assistant: Error in fetching search results.")


def read_screen():
    screenshot = pyautogui.screenshot()
    screenshot.save("screenshot.png")

    text = pytesseract.image_to_string(screenshot)

    if text.strip():
        speak(f"Here is the text I found on the screen: {text}")
        display_chat(":User  Read the screen", f"Assistant: {text}")
    else:
        speak("Sorry, I couldn't read any text from the screen.")
        display_chat(":User  Read the screen", "Assistant: Sorry, I couldn't read any text from the screen.")


def minimize_browser():
    try:
        browser_window = gw.getWindowsWithTitle('Google Chrome')[0]
        browser_window.minimize()
        speak("Minimizing browser window.")
    except IndexError:
        speak("No browser window found to minimize.")


def maximize_browser():
    try:
        browser_window = gw.getWindowsWithTitle('Google Chrome')[0]
        browser_window.maximize()
        speak("Maximizing browser window.")
    except IndexError:
        speak("No browser window found to maximize.")


def send_email(to, subject, body):
    # Replace with your email and password
    from_email = "varunchoudhary162004@gmail.com"
    password = "&HjVarun16062004&"

    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as server:
            server.starttls()
            server.login(from_email, password)
            message = f"Subject: {subject}\n\n{body}"
            server.sendmail(from_email, to, message)
            speak("Email sent successfully.")
    except Exception as e:
        speak("Failed to send email.")
        print(e)


def schedule_reminder(reminder_time, message):
    schedule.every().day.at(reminder_time).do(lambda: speak(message))
    while True:
        schedule.run_pending()
        time.sleep(1)


def read_text_file(file_path):
    try:
        with open(file_path, 'r') as file:
            content = file.read()
            speak(content)
    except Exception as e:
        speak("Sorry, I could not read the file.")
        print(e)


def start_listening():
    while True:
        command = listen()
        if command:
            perform_task(command)
        time.sleep(1)


def on_listen_button_click():
    speak("Hello, I am your AI assistant")
    speak("I'm listening...")
    listen_button.config(state=tk.DISABLED)

    listening_thread = threading.Thread(target=start_listening, daemon=True)
    listening_thread.start()


def on_stop_button_click():
    speak("Stopping the assistant.")
    listen_button.config(state=tk.NORMAL)


def clear_chat():
    output_record.config(state=tk.NORMAL)
    output_record.delete(1.0, tk.END)
    output_record.config(state=tk.DISABLED)


def show_about():
    speak("This is a voice assistant built with Python and Tkinter.")
    display_chat("About: Voice Assistant - Built with Python and Tkinter", "")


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
    listen_button.grid(row=0, column=0, padx=10)

    stop_button = tk.Button(control_frame, text="Stop Listening", font=("Segoe UI", 14), command=on_stop_button_click,
                            width=15, height=2)
    stop_button.grid(row=0, column=1, padx=10)

    clear_button = tk.Button(control_frame, text="Clear Chat", font=("Segoe UI", 14), command=clear_chat, width=15,
                             height=2)
    clear_button.grid(row=1, column=0, padx=10, pady=10)

    quit_button = tk.Button(control_frame, text="Quit", font=("Segoe UI", 14), command=window.quit, width=15, height=2)
    quit_button.grid(row=1, column=1, padx=10, pady=10)

    rate_label = tk.Label(window, text="Speech Rate", font=("Segoe UI", 14), bg="#121212", fg="white")
    rate_label.pack(pady=5)
    rate_slider = tk.Scale(window, from_=50, to=300, orient=tk.HORIZONTAL, font=("Segoe UI", 14), bg="#1e1e1e",
                           fg="white")
    rate_slider.set(200)
    rate_slider.pack(pady=5)

    volume_label = tk.Label(window, text="Volume", font=("Segoe UI", 14), bg="#121212", fg="white")
    volume_label.pack(pady=5)
    volume_slider = tk.Scale(window, from_=0, to=1, orient=tk.HORIZONTAL, resolution=0.1, font=("Segoe UI", 14),
                             bg="#1e1e1e", fg="white")
    volume_slider.set(1)
    volume_slider.pack(pady=5)

    about_button = tk.Button(window, text="About", font=("Segoe UI", 14), command=show_about, width=15, height=2)
    about_button.pack(pady=10)

    window.mainloop()


create_gui()