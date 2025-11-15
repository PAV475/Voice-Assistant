import speech_recognition as sr
import datetime
import webbrowser
import pywhatkit
import win32com.client

# Initialize the voice engine
speaker = win32com.client.Dispatch("SAPI.SpVoice")

def talk(text):
    speaker.Speak(text)

def listen_command():
    listener = sr.Recognizer()
    command = ""
    try:
        with sr.Microphone() as source:
            talk("Listening...")
            listener.pause_threshold = 1
            audio = listener.listen(source)
            command = listener.recognize_google(audio).lower()
    except sr.UnknownValueError:
        talk("Sorry, I didn’t understand that. Please say again.")
    except sr.RequestError:
        talk("Network error. Please check your internet connection.")
    return command

def run_assistant():
    command = listen_command()

    if "hello" in command:
        talk("Hello! How can I help you today?")
    elif "time" in command:
        now = datetime.datetime.now().strftime('%I:%M %p')
        talk(f"The time is {now}")
    elif "date" in command:
        today = datetime.datetime.now().strftime('%B %d, %Y')
        talk(f"Today's date is {today}")
    elif "search" in command:
        talk("What do you want to search for?")
        query = listen_command()
        if query:
            webbrowser.open(f"https://www.google.com/search?q={query}")
            talk(f"Here are the search results for {query}")
        else:
            talk("Sorry, I didn't catch that.")
    elif "play" in command:
        song = command.replace("play", "").strip()
        if not song:
            talk("Which song do you want me to play?")
            song = listen_command()
        if song:
            talk(f"Playing {song} on YouTube")
            pywhatkit.playonyt(song)
        else:
            talk("I didn’t catch the song name.")
    elif "stop" in command or "exit" in command or "bye" in command:
        talk("Goodbye! Have a nice day!")
        exit()
    else:
        talk("Sorry, I didn't understand that command.")

# Run assistant
if __name__ == "__main__":
    talk("Voice Assistant activated. Say something.")
    while True:
        run_assistant()


