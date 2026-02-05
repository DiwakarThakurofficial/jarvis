import os
import win32com.client
from pathlib import Path

# Get username
username = os.getenv('USERNAME')
startup_folder = f"C:\\Users\\{username}\\AppData\\Roaming\\Microsoft\\Windows\\Start Menu\\Programs\\Startup"
jarvis_bat = r"C:\Users\pc\OneDrive\Desktop\JarvisAI\run_jarvis.bat"

print("Setting up Jarvis Auto-Start...")
print()

try:
    startup_link = os.path.join(startup_folder, "Jarvis.lnk")
    # Create shortcut using Windows Script Host
    shell = win32com.client.Dispatch("WScript.Shell")
    shortcut = shell.CreateShortcut(startup_link)
    shortcut.TargetPath = jarvis_bat
    shortcut.WorkingDirectory = r"C:\Users\pc\OneDrive\Desktop\JarvisAI"
    shortcut.Description = "Start Jarvis AI Assistant"
    shortcut.WindowStyle = 7  # Minimized
    shortcut.save()
    print(f"✓ Shortcut created!")
    print(f"✓ Location: {startup_link}")
    print()
    print("✓ Jarvis will now start automatically when you restart your PC!")
    print()
    print("To disable auto-start:")
    print(f"  Delete the shortcut from: {startup_folder}")
except Exception as e:
    print(f"✗ Error: {e}")

