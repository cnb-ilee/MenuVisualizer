' ============================================================================
' MenuVisualizer.vbs — Completely Silent Windows GUI Launcher
' ============================================================================
' Double-clicking this script launches MenuVisualizer with ZERO console windows.
' ============================================================================
Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
strDir = fso.GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = strDir

strCmd = """" & strDir & "\.venv\Scripts\pythonw.exe"" main.py"
WshShell.Run strCmd, 0, False
