' NearLock launcher — invokes PowerShell via WshShell.Run in hidden mode (show=0),
' avoiding the conhost flash that .bat / direct powershell.exe launches produce on Win11.
Set WshShell = CreateObject("WScript.Shell")
Set oFSO = CreateObject("Scripting.FileSystemObject")
sDir = oFSO.GetParentFolderName(WScript.ScriptFullName)
WshShell.Run "powershell.exe -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File """ & sDir & "\NearLock-Single.ps1""", 0, False
