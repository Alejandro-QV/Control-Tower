Option Explicit

Dim fso, shell, carpeta, escritorio, acceso, accesoPath
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

If WScript.Arguments.Count > 0 Then
    carpeta = fso.GetAbsolutePathName(WScript.Arguments(0))
Else
    carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
End If

escritorio = shell.SpecialFolders("Desktop")
accesoPath = fso.BuildPath(escritorio, "CONTROL TOWER.lnk")
Set acceso = shell.CreateShortcut(accesoPath)
acceso.TargetPath = fso.BuildPath(carpeta, "ABRIR_CONTROL_TOWER.bat")
acceso.WorkingDirectory = carpeta
acceso.Description = "Abrir el panel Control Tower"
acceso.IconLocation = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\SHELL32.dll") & ", 21"
acceso.Save
