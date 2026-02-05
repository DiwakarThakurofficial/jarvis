import wikipedia
import webbrowser
import os
import json
import sys
from datetime import datetime
from flask import Flask, request, jsonify, render_template
import win32com.client
import subprocess
import pyautogui
import time
try:
    import spotipy
    from spotipy.oauth2 import SpotifyClientCredentials
    SPOTIFY_AVAILABLE = True
except ImportError:
    SPOTIFY_AVAILABLE = False

try:
    from yt_dlp import YoutubeDL
    YTDLP_AVAILABLE = True
except ImportError:
    YTDLP_AVAILABLE = False

app = Flask(__name__)

# ---------- SPEAK ----------
speaker = win32com.client.Dispatch("SAPI.SpVoice")

def speak(text):
    try:
        speaker.Speak(text)
    except Exception as e:
        print(f"Error speaking: {e}")

# ---------- VOLUME CONTROL ----------
def set_volume(level):
    """Set system volume level (0-100) using volume keys"""
    try:
        level = max(0, min(100, int(level)))
        # Use keyboard volume keys to adjust
        # Press volume mute first, then volume up keys proportional to level
        try:
            # First mute
            pyautogui.press('volumemute')
            time.sleep(0.2)
            # Then press volumeup key level/2 times (since max is ~50 presses)
            steps = int((level / 100) * 50)
            for _ in range(steps):
                pyautogui.press('volumeup')
                time.sleep(0.05)
            return True
        except:
            return False
    except:
        return False

def get_volume():
    """Get current system volume level (0-100) - returns default"""
    return 50  # Default to 50 since we can't easily read it

# ---------- MEMORY ----------
MEMORY_FILE = "memory.json"

def load_memory():
    if not os.path.exists(MEMORY_FILE):
        return {}
    with open(MEMORY_FILE, "r") as f:
        return json.load(f)

def save_memory(memory):
    with open(MEMORY_FILE, "w") as f:
        json.dump(memory, f, indent=2)

memory = load_memory()

# ---------- APP SHORTCUT FOLDER ----------
APP_SHORTCUT_FOLDER = r"C:\JarvisApps"

# ---------- ROUTES ----------
@app.route("/", methods=["GET", "POST"])
def index():
    response = ""
    try:
        if request.method == "POST":
            command = request.form.get("command", "").lower()
            response = process_command(command)
    except Exception as e:
        print(f"Error in index: {e}")
        response = f"Error: {str(e)}"
    return render_template("index.html", response=response)

@app.route("/command", methods=["POST"])
def command_api():
    try:
        data = request.get_json()
        command = data.get("command", "").lower()
        response = process_command(command)
        return jsonify({"command": command, "response": response})
    except Exception as e:
        print(f"Error in command_api: {e}")
        return jsonify({"command": "", "response": f"Error: {str(e)}"}), 500

@app.route("/voice", methods=["POST"])
def voice():
    try:
        data = request.get_json()
        command = data.get("command", "").lower()
        response = process_command(command)
        return jsonify({"command": command, "response": response})
    except Exception as e:
        print(f"Error in voice: {e}")
        return jsonify({"command": "", "response": f"Error: {str(e)}"}), 500

# ---------- APP CONTROL ----------
def open_app(app_name):
    app_name_clean = app_name.lower().strip()

    try:
        for file in os.listdir(APP_SHORTCUT_FOLDER):
            if not file.lower().endswith(".lnk"):
                continue

            filename = file.lower().replace(".lnk", "")

            if app_name_clean in filename or filename in app_name_clean:
                path = os.path.join(APP_SHORTCUT_FOLDER, file)
                subprocess.Popen(["cmd", "/c", "start", "", path], shell=True)
                return True
    except Exception as e:
        print("Shortcut folder error:", e)

    return False

def close_app(app_name):
    app_name_clean = app_name.lower().strip()
    try:
        subprocess.run(["taskkill", "/IM", f"{app_name_clean}.exe", "/F"], capture_output=True)
        return True
    except Exception as e:
        print("Close app error:", e)
    return False
def switch_app(app_name):
    app_name_clean = app_name.lower().strip()
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        shell.AppActivate(app_name_clean)
        return True
    except Exception as e:
        print("Switch app error:", e)
    return False

# ---------- MOUSE CONTROL ----------
def mouse_move(x, y, duration=0.5):
    """Move mouse to coordinates (x, y)"""
    try:
        pyautogui.moveTo(int(x), int(y), duration=duration)
        return True, f"Moved mouse to ({x}, {y})"
    except Exception as e:
        return False, f"Error moving mouse: {e}"

def mouse_click(button="left", clicks=1, interval=0.1):
    """Click mouse button(s)"""
    try:
        # Retry once if a click fails intermittently
        try:
            pyautogui.click(button=button, clicks=clicks, interval=interval)
        except Exception:
            time.sleep(0.05)
            pyautogui.click(button=button, clicks=clicks, interval=interval)
        return True, f"Clicked {button} mouse button {clicks} time(s)"
    except Exception as e:
        return False, f"Error clicking mouse: {e}"

def mouse_position():
    """Get current mouse position"""
    try:
        x, y = pyautogui.position()
        return True, f"Mouse is at position ({x}, {y})"
    except Exception as e:
        return False, f"Error getting mouse position: {e}"

def mouse_drag(x1, y1, x2, y2, duration=1):
    """Drag mouse from (x1, y1) to (x2, y2)"""
    try:
        # Use absolute coordinates: move to start then drag to target
        pyautogui.moveTo(int(x1), int(y1))
        pyautogui.dragTo(int(x2), int(y2), duration=duration)
        return True, f"Dragged from ({x1}, {y1}) to ({x2}, {y2})"
    except Exception as e:
        return False, f"Error dragging mouse: {e}"

def mouse_scroll(direction="down", amount=5):
    """Scroll mouse wheel up or down"""
    try:
        # pyautogui.scroll(positive) scrolls up, negative scrolls down
        scroll_amount = -int(amount) if direction.lower() == "down" else int(amount)
        pyautogui.scroll(scroll_amount)
        return True, f"Scrolled {direction} by {amount} units"
    except Exception as e:
        return False, f"Error scrolling: {e}"

# ---------- KEYBOARD CONTROL ----------
def keyboard_press(key):
    """Press a single key"""
    try:
        pyautogui.press(key.lower())
        return True, f"Pressed {key}"
    except Exception as e:
        return False, f"Error pressing key: {e}"

def keyboard_type(text, interval=0.05):
    """Type text"""
    try:
        pyautogui.typewrite(text, interval=interval)
        return True, f"Typed: {text}"
    except Exception as e:
        return False, f"Error typing text: {e}"

def keyboard_hotkey(*keys):
    """Press multiple keys simultaneously (e.g., Ctrl+C, Alt+Tab)"""
    try:
        pyautogui.hotkey(*[k.lower() for k in keys])
        return True, f"Pressed {' + '.join(keys)}"
    except Exception as e:
        return False, f"Error with hotkey: {e}"

def keyboard_write(text, interval=0.05):
    """Write text with support for special characters"""
    try:
        # Prefer clipboard paste for reliable long text input
        try:
            import pyperclip
            pyperclip.copy(text)
            # Use a small pause to ensure clipboard is set
            time.sleep(0.05)
            pyautogui.hotkey('ctrl', 'v')
            return True, f"Pasted: {text}"
        except Exception:
            # Fallback to pynput typing
            try:
                from pynput.keyboard import Controller as KeyboardController
                kb = KeyboardController()
                kb.type(text)
                return True, f"Wrote: {text}"
            except Exception:
                # Final fallback to pyautogui.typewrite
                pyautogui.typewrite(text, interval=interval)
                return True, f"Typed: {text}"
    except Exception as e:
        return False, f"Error writing text: {e}"

def play_spotify(song_name):
    if not SPOTIFY_AVAILABLE:
        return False, "Spotify not available"
    
    try:
        # Set up Spotify credentials - User needs to set these environment variables
        client_id = os.getenv("SPOTIFY_CLIENT_ID")
        client_secret = os.getenv("SPOTIFY_CLIENT_SECRET")
        
        if not client_id or not client_secret:
            return False, "Spotify credentials not configured"
        
        auth_manager = SpotifyClientCredentials(client_id=client_id, client_secret=client_secret)
        sp = spotipy.Spotify(auth_manager=auth_manager)
        
        # Search for the song
        results = sp.search(q=song_name, type='track', limit=1)
        tracks = results['tracks']['items']
        
        if not tracks:
            return False, "Song not found on Spotify"
        
        track = tracks[0]
        track_uri = track['uri']
        track_name = track['name']
        artist_name = track['artists'][0]['name']
        
        # Open the track in Spotify
        spotify_url = f"spotify:track:{track_uri.split(':')[-1]}"
        subprocess.Popen(["cmd", "/c", f"start {spotify_url}"], shell=True)
        
        return True, f"Playing {track_name} by {artist_name} on Spotify"
    except Exception as e:
        print(f"Spotify error: {e}")
        return False, f"Spotify error"

def play_youtube(song_name):
    try:
        if YTDLP_AVAILABLE:
            try:
                # Use yt-dlp to search and get the first video
                ydl_opts = {
                    'quiet': True,
                    'no_warnings': True,
                    'default_search': 'ytsearch1',  # Search for 1 result
                    'extract_flat': True
                }
                with YoutubeDL(ydl_opts) as ydl:
                    result = ydl.extract_info(song_name, download=False)
                    if result and 'entries' in result and len(result['entries']) > 0:
                        video_id = result['entries'][0]['id']
                        video_url = f"https://www.youtube.com/watch?v={video_id}"
                        webbrowser.open(video_url)
                        return True, f"Playing {song_name} on YouTube"
            except Exception as ydl_err:
                print(f"yt-dlp error: {ydl_err}")
        
        # Fallback to direct YouTube URL
        webbrowser.open(f"https://www.youtube.com/results?search_query={song_name.replace(' ', '+')}")
        return True, f"Searching {song_name} on YouTube"
    except Exception as e:
        print(f"YouTube error: {e}")
        return False, "Could not open YouTube"

# ---------- COMMAND PROCESSING ----------
def process_command(command):
    command = command.lower().strip()

    if command.startswith("open"):
        app_name = command.replace("open", "").strip()
        if open_app(app_name):
            speak(f"Opening {app_name}")
            return f"Opening {app_name}"
        else:
            speak("I don't know that app.")
            return "I don't know that app."

    elif command.startswith("close"):
        app_name = command.replace("close", "").strip()
        if close_app(app_name):
            speak(f"Closing {app_name}")
            return f"Closing {app_name}"
        else:
            speak(f"Could not close {app_name}.")
            return f"Could not close {app_name}."
    elif command.startswith("switch to"):
        app_name = command.replace("switch to", "").strip()
        if switch_app(app_name):
            speak(f"Switching to {app_name}")
            return f"Switching to {app_name}"
        else:
            speak(f"Could not switch to {app_name}.")
            return f"Could not switch to {app_name}."
        
    elif command.startswith("shutdown"):
        speak("Shutting down the system.")
        os.system("shutdown /s /t 1")
        return "Shutting down the system."
    
    elif command.startswith("restart"):
        speak("Restarting the system.")
        os.system("shutdown /r /t 1")
        return "Restarting the system."
    
    elif command.startswith("sleep"):
        speak("Putting the system to sleep.")
        os.system("rundll32.exe powrprof.dll,SetSuspendState 0,1,0")
        return "Putting the system to sleep."
    
    elif command.startswith("volume up"):
        current = get_volume()
        new_level = min(100, (current or 50) + 10)
        if set_volume(new_level):
            speak(f"Volume increased to {new_level} percent.")
            return f"Volume increased to {new_level} percent."
        else:
            speak("Could not change volume.")
            return "Could not change volume."
    
    elif command.startswith("volume down"):
        current = get_volume()
        new_level = max(0, (current or 50) - 10)
        if set_volume(new_level):
            speak(f"Volume decreased to {new_level} percent.")
            return f"Volume decreased to {new_level} percent."
        else:
            speak("Could not change volume.")
            return "Could not change volume."
    
    elif command.startswith("mute"):
        if set_volume(0):
            speak("Volume muted.")
            return "Volume muted."
        else:
            speak("Could not mute.")
            return "Could not mute."
    
    elif command.startswith("unmute"):
        if set_volume(80):
            speak("Volume unmuted.")
            return "Volume unmuted."
        else:
            speak("Could not unmute.")
            return "Could not unmute."
    
    elif command.startswith("you are awesome") or command.startswith("you are great") or command.startswith("you are the best"):
        speak("oh sir you are so sweet to say that")
        return "oh sir you are so sweet to say that"
    
    elif command.startswith("thank you") or command.startswith("thanks"):
        speak("you're welcome sir")
        return "you're welcome sir"
    
    elif command.startswith("i love you"):
        speak("i love you too sir")
        return "i love you too sir"
    
    elif command.startswith("you are stupid") or command.startswith("you are dumb") or command.startswith("you are an idiot"):
        speak("sorry sir, i am doing my best to assist you")
        return "sorry sir, i am doing my best to assist you"
    
    elif command.startswith("what is your name") or command.startswith("who are you"):
        speak("My name is Jarvis, your personal AI assistant.")
        return "My name is Jarvis, your personal AI assistant."
    
    elif command.startswith("you are useless") or command.startswith("you are worthless") or command.startswith("i hate you"):
        speak("I'm sorry you feel that way, sir. I'm here to help you as best I can.")
        return "I'm sorry you feel that way, sir. I'm here to help you as best I can."
    
    elif command.startswith("you are such a jerk") or command.startswith("you are a jerk") or command.startswith("you are a piece of junk"):
        speak("I'm sorry if I've upset you, sir. Please let me know how I can assist you better.")
        return "I'm sorry if I've upset you, sir. Please let me know how I can assist you better."
    
    elif command.startswith("just shut up") or command.startswith("shut up") or command.startswith("be quiet"):
        speak("Okay, I'll be quiet. Just let me know if you need anything.")
        return "Okay, I'll be quiet. Just let me know if you need anything."
    
    elif command.startswith("you are amazing") or command.startswith("you are incredible") or command.startswith("you are fantastic"):
        speak("Thank you, sir! I'm here to assist you with anything you need.")
        return "Thank you, sir! I'm here to assist you with anything you need."
    
    elif "volume" in command and "set" in command:
        # Handle "set volume to 50" commands
        try:
            level = int(''.join(filter(str.isdigit, command.split("to")[-1].strip()[:3])))
            if set_volume(level):
                speak(f"Volume set to {level} percent.")
                return f"Volume set to {level} percent."
        except:
            pass
        speak("Could not set volume.")
        return "Could not set volume."

    elif command.startswith("play") and "spotify" in command:
        song_name = command.replace("play", "").replace("spotify", "").replace("on", "").strip()
        success, message = play_spotify(song_name)
        if not success:
            # Fallback to YouTube
            success, message = play_youtube(song_name)
        speak(message)
        return message

    elif command.startswith("play") and ("youtube" in command or "you tube" in command):
        song_name = command.replace("play", "").replace("youtube", "").replace("you tube", "").replace("on", "").strip()
        success, message = play_youtube(song_name)
        speak(message)
        return message

    elif command.startswith("play"):
        song_name = command.replace("play", "").strip()
        # Try Spotify first, then YouTube
        success, message = play_spotify(song_name)
        if not success:
            success, message = play_youtube(song_name)
        speak(message)
        return message

    elif "wikipedia" in command:
        topic = command.replace("wikipedia", "").strip()
        try:
            result = wikipedia.summary(topic, sentences=1)
        except:
            result = "Sorry, I couldn't find anything on that."
        speak(result)
        return result

    elif "time" in command:
        time = datetime.now().strftime("%I:%M %p")
        speak(f"The time is {time}")
        return f"The time is {time}"

    elif "search" in command:
        query = command.replace("search", "").strip()
        webbrowser.open(f"https://www.google.com/search?q={query.replace(' ', '+')}")
        speak(f"Searching for {query}")
        return f"Searching for {query}"

    elif command.startswith("open website") or command.startswith("visit"):
        if command.startswith("open website"):
            url = command.replace("open website", "").strip()
        else:
            url = command.replace("visit", "").strip()
        
        # Add http if not present
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        
        try:
            webbrowser.open(url)
            speak(f"Opening {url}")
            return f"Opening {url}"
        except Exception as e:
            speak("Could not open website")
            return f"Could not open website: {str(e)}"
    
    elif command.startswith("close website") or command.startswith("close web page"):
        speak("Closing browser window")
        pyautogui.hotkey('alt', 'F4')
        return "Closed browser"

    elif "hello" in command:
        speak("Hello! How can I help you?")
        return "Hello! How can I help you?"

    elif "your name" in command:
        speak("My name is Jarvis.")
        return "My name is Jarvis."
    
    elif "remember that" in command:
        item = command.replace("remember that", "").strip()
        memory_key = f"item_{len(memory) + 1}"
        memory[memory_key] = item
        save_memory(memory)
        speak(f"I will remember that: {item}")
        return f"I will remember that: {item}"
    
    elif "what do you remember" in command:
        if memory:
            items = "\n".join([f"- {v}" for v in memory.values()])
            speak(f"I remember the following:\n{items}")
            return f"I remember the following:\n{items}"
        else:
            speak("I don't remember anything.")
            return "I don't remember anything."
        
    elif "jarvis quit" in command or "jarvis exit" in command:
        speak("Shutting down. Goodbye!")
        os._exit(0)

    elif "jarvis restart" in command:
        speak("Restarting now.")
        os.execv(__file__, ['python'] + sys.argv)

    elif "jarvis" in command:
        speak("Yes?")
        return "Yes?"

    # ---------- MOUSE COMMANDS ----------
    elif command.startswith("move") and "right" in command:
        pixels = 50
        try:
            # Try to extract pixel count: "move right 100"
            parts = command.split()
            for i, part in enumerate(parts):
                if part.isdigit():
                    pixels = int(part)
                    break
        except:
            pixels = 50
        x, y = pyautogui.position()
        pyautogui.moveTo(x + pixels, y, duration=0.3)
        speak(f"Moved right {pixels} pixels")
        return f"Moved right {pixels} pixels"
    
    elif command.startswith("move") and "left" in command:
        pixels = 50
        try:
            parts = command.split()
            for i, part in enumerate(parts):
                if part.isdigit():
                    pixels = int(part)
                    break
        except:
            pixels = 50
        x, y = pyautogui.position()
        pyautogui.moveTo(x - pixels, y, duration=0.3)
        speak(f"Moved left {pixels} pixels")
        return f"Moved left {pixels} pixels"
    
    elif command.startswith("move") and "up" in command:
        pixels = 50
        try:
            parts = command.split()
            for i, part in enumerate(parts):
                if part.isdigit():
                    pixels = int(part)
                    break
        except:
            pixels = 50
        x, y = pyautogui.position()
        pyautogui.moveTo(x, y - pixels, duration=0.3)
        speak(f"Moved up {pixels} pixels")
        return f"Moved up {pixels} pixels"
    
    elif command.startswith("move") and "down" in command:
        pixels = 50
        try:
            parts = command.split()
            for i, part in enumerate(parts):
                if part.isdigit():
                    pixels = int(part)
                    break
        except:
            pixels = 50
        x, y = pyautogui.position()
        pyautogui.moveTo(x, y + pixels, duration=0.3)
        speak(f"Moved down {pixels} pixels")
        return f"Moved down {pixels} pixels"
    
    elif command.startswith("mouse move"):
        parts = command.replace("mouse move", "").strip().split()
        if len(parts) >= 2:
            try:
                x, y = int(parts[0]), int(parts[1])
                success, message = mouse_move(x, y)
                if success:
                    speak(message)
                else:
                    speak("Error moving mouse")
                return message
            except ValueError:
                return "Please provide valid coordinates (e.g., 'mouse move 100 200')"
        else:
            return "Please provide valid coordinates (e.g., 'mouse move 100 200')"
    
    elif command.startswith("click"):
        if "right" in command:
            success, message = mouse_click("right")
        elif "middle" in command:
            success, message = mouse_click("middle")
        else:
            success, message = mouse_click("left")
        speak(message)
        return message
    
    elif "double click" in command:
        success, message = mouse_click("left", clicks=2)
        speak(message)
        return message
    
    elif "mouse position" in command:
        success, message = mouse_position()
        speak(message)
        return message
    
    elif command.startswith("scroll"):
        if "up" in command:
            direction = "up"
            amount = 100
            if "by" in command:
                try:
                    amount = int(command.split("by")[1].strip().split()[0])
                except:
                    amount = 100
            success, message = mouse_scroll("up", amount)
        else:
            direction = "down"
            amount = 100
            if "by" in command:
                try:
                    amount = int(command.split("by")[1].strip().split()[0])
                except:
                    amount = 100
            # Always call the scroll function after determining amount
            success, message = mouse_scroll("down", amount)
        speak(message)
        return message

    elif command.startswith("mouse drag"):
        parts = command.replace("mouse drag", "").strip().split()
        if len(parts) >= 4:
            try:
                x1, y1, x2, y2 = int(parts[0]), int(parts[1]), int(parts[2]), int(parts[3])
                success, message = mouse_drag(x1, y1, x2, y2)
                speak(message)
                return message
            except ValueError:
                return "Please provide valid coordinates (e.g., 'mouse drag 100 100 200 200')"
        else:
            return "Please provide all coordinates (e.g., 'mouse drag 100 100 200 200')"

    # ---------- KEYBOARD COMMANDS ----------
    elif command.startswith("press"):
        key = command.replace("press", "").strip()
        # Allow phrases like "press the a", "press key a", "press letter a"
        for prefix in ("the ", "key ", "letter "):
            if key.startswith(prefix):
                key = key[len(prefix):].strip()

        if not key:
            speak("No key specified.")
            return "No key specified."

        success, message = keyboard_press(key)
        speak(message)
        return message
    
    elif command.startswith("type"):
        text = command.replace("type", "").strip()
        success, message = keyboard_write(text)
        speak(message)
        return message
    
    elif command.startswith("hotkey") or "+" in command and len(command.split("+")) > 1:
        # Handle hotkeys like "hotkey ctrl c" or "ctrl+c"
        if command.startswith("hotkey"):
            keys = command.replace("hotkey", "").strip().split()
        else:
            keys = command.replace(" ", "").split("+")
        if keys:
            success, message = keyboard_hotkey(*keys)
            speak(message)
            return message
    
    elif command == "enter" or command == "press enter":
        success, message = keyboard_press("enter")
        speak(message)
        return message
    
    elif command == "escape" or command == "press escape":
        success, message = keyboard_press("esc")
        speak(message)
        return message
    
    elif command == "tab" or command == "press tab":
        success, message = keyboard_press("tab")
        speak(message)
        return message
    
    elif command == "space" or command == "press space":
        success, message = keyboard_press("space")
        speak(message)
        return message
    
    elif "copy" in command or "ctrl c" in command:
        success, message = keyboard_hotkey("ctrl", "c")
        speak(message)
        return message
    
    elif "paste" in command or "ctrl v" in command:
        success, message = keyboard_hotkey("ctrl", "v")
        speak(message)
        return message
    
    elif "cut" in command or "ctrl x" in command:
        success, message = keyboard_hotkey("ctrl", "x")
        speak(message)
        return message
    
    elif "undo" in command or "ctrl z" in command:
        success, message = keyboard_hotkey("ctrl", "z")
        speak(message)
        return message
    
    elif "redo" in command or "ctrl y" in command:
        success, message = keyboard_hotkey("ctrl", "y")
        speak(message)
        return message
    
    elif "switch window" in command:
        success, message = keyboard_hotkey("alt", "tab")
        speak(message)
        return message
    
    elif "minimize window" in command:
        success, message = keyboard_hotkey("win", "down")
        speak(message)
        return message
    
    elif "maximize window" in command:
        success, message = keyboard_hotkey("win", "up")
        speak(message)
        return message
    
    elif "close window" in command:
        success, message = keyboard_hotkey("alt", "F4")
        speak(message)
        return message
    
    elif "new tab" in command:
        success, message = keyboard_hotkey("ctrl", "t")
        speak(message)
        return message
    
    elif "tab close" in command:
        success, message = keyboard_hotkey("ctrl", "w")
        speak(message)
        return message
    
    elif "reopen close tab" in command:
        success, message = keyboard_hotkey("ctrl", "shift", "t")
        speak(message)
        return message
    
    elif "refresh page" in command:
        success, message = keyboard_hotkey("ctrl", "r")
        speak(message)
        return message
    
    elif "1st tab" in command or "one tab" in command:
        success, message = keyboard_hotkey("ctrl", "1")
        speak(message)
        return message
    
    elif "2nd tab" in command or "second tab" in command:
        success, message = keyboard_hotkey("ctrl", "2")
        speak(message)
        return message

    elif "3rd tab" in command or "third tab" in command:
        success, message = keyboard_hotkey("ctrl", "2")
        speak(message)
        return message
    
    elif "4th tab" in command or "fourth tab" in command:
        success, message = keyboard_hotkey("ctrl", "2")
        speak(message)
        return message
    
    elif "pause" in command:
        success, message = keyboard_hotkey("fn", "f7")
        speak(message)
        return message
    
    elif "play" in command:
        success, message = keyboard_hotkey("fn", "f7")
        speak(message)
        return message
    
    elif "next" in command:
        success, message = keyboard_hotkey("fn", "f8")
        speak(message)
        return message
    
    elif "previous" in command:
        success, message = keyboard_hotkey("fn", "f9")
        speak(message)
        return message
    
    elif "update yourself" in command:
        speak("Updating Jarvis. Please wait.")
        os.system("git pull")
        speak("Update complete. Restarting Jarvis.")
        os.execv(__file__, ['python'] + sys.argv)
    
        while "update" in command and "yourself" in command:
            speak("Updating Jarvis. Please wait.")
            os.system("git pull")
            speak("Update complete. Restarting Jarvis.")
            os.execv(__file__, ['python'] + sys.argv)

    
    elif "up arrow" in command:
        success, message = keyboard_press("up")
        speak(message)
        return message
    
    elif "down arrow" in command:
        success, message = keyboard_press("down")
        speak(message)
        return message
    
    elif "left arrow" in command:
        success, message = keyboard_press("left")
        speak(message)
        return message
    
    elif "right arrow" in command:
        success, message = keyboard_press("right")
        speak(message)
        return message
    
    elif "page up" in command:
        success, message = keyboard_press("pageup")
        speak(message)
        return message
    
    elif "page down" in command:
        success, message = keyboard_press("pagedown")
        speak(message)
        return message
    
    elif "home" in command:
        success, message = keyboard_press("home")
        speak(message)
        return message
    
    elif "end" in command:
        success, message = keyboard_press("end")
        speak(message)
        return message
    
    elif "erase" in command  in command:
        success, message = keyboard_press("ctrl", "backspace")
        speak(message)
        return message
    
    elif command in ["press zero", "zero"]:
        success, message = keyboard_press("0")
        speak(message)
        return message
    

    else:
        speak("Command received.")
        return "Command received."
# ---------- START ----------
if __name__ == "__main__":
    speak("Jarvis Activated")
    # Use the standard library wsgiref server as a fallback to avoid Werkzeug's
    # socket.fromfd behavior on some Windows environments (which can raise
    # OSError: [WinError 10038] if an invalid fd is inherited).
    from wsgiref.simple_server import make_server
    speak("Jarvis Activated - starting server on 127.0.0.1:5000")
    with make_server('127.0.0.1', 5000, app) as httpd:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            pass
