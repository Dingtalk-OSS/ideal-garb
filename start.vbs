Set ws = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetFile(WScript.ScriptFullName).ParentFolder.Path
ws.Run "pyw """ & folder & "\WordMaster.pyw""", 0, False
