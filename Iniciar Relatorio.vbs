Dim fso, base, exePath, pythonw, script
Set fso = CreateObject("Scripting.FileSystemObject")
base = fso.GetParentFolderName(WScript.ScriptFullName)

' Primeiro tenta rodar o .exe empacotado
exePath = base & "\dist\RelatorioMovimentacao.exe"
If fso.FileExists(exePath) Then
    CreateObject("WScript.Shell").Run """" & exePath & """", 0, False
Else
    ' Fallback: roda pelo Python do venv
    pythonw = base & "\.venv\Scripts\pythonw.exe"
    script  = base & "\relatorio_app.py"
    CreateObject("WScript.Shell").Run """" & pythonw & """ """ & script & """", 0, False
End If
