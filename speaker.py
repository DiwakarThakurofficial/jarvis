import pyttsx3
import sys

engine = pyttsx3.init('sapi5')
voices = engine.getProperty('voices')
engine.setProperty('voice', voices[0].id)
engine.setProperty('rate', 170)

while True:
    text = sys.stdin.readline().strip()
    if not text:
        continue
    engine.say(text)
    engine.runAndWait()
