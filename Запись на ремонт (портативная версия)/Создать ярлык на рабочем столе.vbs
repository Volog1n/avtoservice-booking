' Creates a desktop shortcut for the app. Pure ASCII source: WSH reads .vbs
' in the system ANSI codepage, so Cyrillic text is built via ChrW.
Option Explicit

Function U(codes)
    Dim parts, i, res
    parts = Split(codes, " ")
    res = ""
    For i = 0 To UBound(parts)
        res = res & ChrW(CLng("&H" & parts(i)))
    Next
    U = res
End Function

Dim fso, shell, appDir, exePath, shortcutPath, link, errNum, errDesc
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

appDir = fso.GetParentFolderName(WScript.ScriptFullName)
exePath = fso.BuildPath(appDir, U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442 002E 0065 0078 0065"))

If Not fso.FileExists(exePath) Then
    MsgBox U("041D 0435 0020 043D 0430 0439 0434 0435 043D 0020 0444 0430 0439 043B 0020 00AB 0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442 002E 0065 0078 0065 00BB 002E 0020 041F 043E 043B 043E 0436 0438 0442 0435 0020 044D 0442 043E 0442 0020 0441 043A 0440 0438 043F 0442 0020 0432 0020 043F 0430 043F 043A 0443 0020 043F 0440 0438 043B 043E 0436 0435 043D 0438 044F 002E"), _
           vbExclamation, U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442")
    WScript.Quit 1
End If

shortcutPath = fso.BuildPath(shell.SpecialFolders("Desktop"), U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442 002E 006C 006E 006B"))

On Error Resume Next
Set link = shell.CreateShortcut(shortcutPath)
link.TargetPath = exePath
link.WorkingDirectory = appDir
link.IconLocation = exePath & ",0"
link.Description = U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442 0020 2014 0020 0430 0432 0442 043E 0441 0435 0440 0432 0438 0441")
link.Save
If Err.Number <> 0 Then
    errNum = Err.Number
    errDesc = Err.Description
    On Error GoTo 0
    MsgBox U("041D 0435 0020 0443 0434 0430 043B 043E 0441 044C 0020 0441 043E 0437 0434 0430 0442 044C 0020 044F 0440 043B 044B 043A 003A 0020") & errDesc & " (" & errNum & ")", _
           vbCritical, U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442")
    WScript.Quit 1
End If
On Error GoTo 0

MsgBox U("042F 0440 043B 044B 043A 0020 00AB 0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442 00BB 0020 0441 043E 0437 0434 0430 043D 0020 043D 0430 0020 0440 0430 0431 043E 0447 0435 043C 0020 0441 0442 043E 043B 0435 002E"), vbInformation, U("0417 0430 043F 0438 0441 044C 0020 043D 0430 0020 0440 0435 043C 043E 043D 0442")
