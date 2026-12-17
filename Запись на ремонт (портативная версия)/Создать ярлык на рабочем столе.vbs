' Создаёт ярлык приложения на рабочем столе. Ничего не устанавливает.
Option Explicit

Dim fso, shell, appDir, exePath, shortcutPath, link

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

appDir = fso.GetParentFolderName(WScript.ScriptFullName)
exePath = fso.BuildPath(appDir, "Запись на ремонт.exe")

If Not fso.FileExists(exePath) Then
    MsgBox "Не найден файл «Запись на ремонт.exe». Положите этот скрипт в папку приложения.", _
           vbExclamation, "Запись на ремонт"
    WScript.Quit 1
End If

shortcutPath = fso.BuildPath(shell.SpecialFolders("Desktop"), "Запись на ремонт.lnk")

Set link = shell.CreateShortcut(shortcutPath)
link.TargetPath = exePath
link.WorkingDirectory = appDir
link.IconLocation = exePath & ",0"
link.Description = "Запись на ремонт — автосервис, 3 поста"
link.Save

MsgBox "Ярлык «Запись на ремонт» создан на рабочем столе.", vbInformation, "Запись на ремонт"
