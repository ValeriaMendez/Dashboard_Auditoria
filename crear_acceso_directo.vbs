' crear_acceso_directo.vbs
' --------------------------
' Se corre UNA sola vez (doble clic) para crear un acceso directo en el
' Escritorio llamado "Actualizar Formulario Auditoria". Ese acceso directo
' es el que se usa despues, todas las veces que se quiera, para actualizar
' el dashboard a mano con un doble clic -- no hace falta volver a correr
' este archivo .vbs de nuevo.
Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

strScriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
strDesktop = WshShell.SpecialFolders("Desktop")
strAccesoDirecto = strDesktop & "\Actualizar Formulario Auditoria.lnk"

Set oShellLink = WshShell.CreateShortcut(strAccesoDirecto)
oShellLink.TargetPath = strScriptDir & "\actualizar_formulario_manual.bat"
oShellLink.WorkingDirectory = strScriptDir
oShellLink.WindowStyle = 1
oShellLink.IconLocation = "shell32.dll, 137"
oShellLink.Description = "Actualiza el dashboard con el Formulario de Auditoria mas reciente"
oShellLink.Save

MsgBox "Listo. Se creo el acceso directo ""Actualizar Formulario Auditoria"" en tu Escritorio." & vbCrLf & vbCrLf & "Ya puedes cerrar esta ventana y usar ese acceso directo (doble clic) cada vez que quieras actualizar el dashboard a mano.", vbInformation, "Acceso directo creado"
