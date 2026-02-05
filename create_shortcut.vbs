Set oWS = WScript.CreateObject("WScript.Shell")
sLinkFile = oWS.SpecialFolders("Startup") & "\Jarvis.lnk"
Set oLink = oWS.CreateShortCut(sLinkFile)
oLink.TargetPath = "C:\Users\pc\OneDrive\Desktop\JarvisAI\run_jarvis.bat"
oLink.WorkingDirectory = "C:\Users\pc\OneDrive\Desktop\JarvisAI"
oLink.Description = "Start Jarvis AI Assistant"
oLink.WindowStyle = 7
oLink.Save
WScript.Echo "Jarvis shortcut created in Startup folder!"
