' Opens PhD Tracker. The app and your data are in Documents\PhD Tracker.
Set sh = CreateObject("WScript.Shell")
dir = sh.ExpandEnvironmentStrings("%USERPROFILE%") & "\Documents\PhD Tracker"
sh.Run "wscript.exe """ & dir & "\PhD Tracker.vbs""", 0, False
