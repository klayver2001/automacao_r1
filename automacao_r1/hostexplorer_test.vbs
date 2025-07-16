On Error Resume Next

Dim HE, Host, linha1, linha6

Set HE = CreateObject("HostExplorer")
If HE Is Nothing Then
    MsgBox "HostExplorer não encontrado ou não está instalado."
    WScript.Quit
End If

Set Host = HE.CurrentHost
If Host Is Nothing Then
    MsgBox "Nenhuma sessão ativa encontrada no HostExplorer."
    WScript.Quit
End If

' -------- Parte anterior: já estamos após o "cba" --------
WScript.Sleep 1000

' Digita "PARC"
Host.runcmd "tab"
WScript.Sleep 300
Host.Keys "PARC"
WScript.Sleep 500

' Verifica o tamanho (como na macro)
If Len("PARC") < 5 Then
    Host.runcmd "tab"
    WScript.Sleep 300
End If

' Envia UF e DP - exemplo fixo: RJ e MOV
Host.runcmd "tab"  ' Navega até UF
WScript.Sleep 200
Host.Keys "RJ"
Host.runcmd "tab"
WScript.Sleep 200
Host.Keys "MOV"

' Envia os números "1" e "1"
WScript.Sleep 300
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"
Host.runcmd "tab"

Host.Keys "1"
Host.Keys "1"
Host.runcmd "Enter"
WScript.Sleep 2000

' Verifica se a mensagem de erro aparece
linha1 = Host.Row(1)
If InStr(linha1, "NENHUM ITEM") > 0 Then
    MsgBox "Nenhum item encontrado com UF=RJ e DP=MOV"
Else
    MsgBox "Tela carregada com sucesso após entrada de RJ/MOV"
End If
