Set fso = CreateObject("Scripting.FileSystemObject")
Set WshShell = CreateObject("WScript.Shell")

pasta = fso.GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = pasta

pyVenv = pasta & "\.venv\Scripts\python.exe"
exePortatil = pasta & "\ConciliadorBase\ConciliadorBase.exe"
exeRaiz = pasta & "\ConciliadorBase.exe"

If fso.FileExists(exeRaiz) Then
    WshShell.Run """" & exeRaiz & """", 0, False
ElseIf fso.FileExists(exePortatil) Then
    WshShell.Run """" & exePortatil & """", 0, False
ElseIf fso.FileExists(pyVenv) Then
    WshShell.Run """" & pyVenv & """ """ & pasta & "\launcher.py""", 0, False
Else
    ' Primeira execucao em PC sem .venv: cria ambiente, instala dependencias e abre o navegador
    setupCmd = "cmd /c title Configurando Conciliador de Base (primeira execucao)... && " & _
               "python -m venv .venv && " & _
               ".venv\Scripts\python.exe -m pip install --upgrade pip && " & _
               ".venv\Scripts\pip.exe install -r requirements.txt && " & _
               "start """" /b .venv\Scripts\pythonw.exe launcher.py"
    WshShell.Run setupCmd, 1, False
End If
