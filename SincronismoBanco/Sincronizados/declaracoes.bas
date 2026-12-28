Attribute VB_Name = "declaracoes"
Public uUsuarioAtivo As Usuario
Public cNomeBancoEditor As String
Public Const nIntervaloEntreVerificacaoDosAssinantes_seg As Integer = 10
Public dDao_Editor As New DAO_DinnamuS.DAO_Generico
Public clDAO_Assinantes As New ColecaoDAO
Public nUltimaTransacaoRecebida As Long
Public clArquivoConfiguracao_Editor As New Collection
Public Sub MensagemAoUsuario(cMensagem As String, Optional cTipo As String)
On Error GoTo skdjskj

If Len(Trim(cMensagem)) > 0 Then
   frmPrincipal.rtLog.Text = frmPrincipal.rtLog.Text & date & ":" & Time & " " & cMensagem & vbCrLf
   
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Public Sub InicializaBarra(nValorMaximo As Long)
On Error GoTo skdjskj

With frmPrincipal.pbBarraProgresso
    .Value = 1
    .Max = IIf(nValorMaximo = 1, 2, nValorMaximo)
    .Min = 1
End With


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Public Sub AtualizaBarra(nValor As Long)
On Error GoTo skdjskj

With frmPrincipal.pbBarraProgresso
    .Value = nValor
    frmPrincipal.lblStatus = "Processando " & nValor & "/" & .Max
End With


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Public Sub ResetaBarra()
On Error GoTo skdjskj

With frmPrincipal.pbBarraProgresso
    .Value = 1
    frmPrincipal.lblStatus = ""
End With


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub



Function LerArquivoConfiguracaoEditor(cChave As String) As String
On Error GoTo djfdjkf

Dim cConteudoArquivoConfiguracao As String
Dim cConteudoSecao As String
Dim vrLinha As Variant
cConteudoArquivoConfiguracao = LerArquivo("Editor.Config.txt")

vrLinha = Split(cConteudoArquivoConfiguracao, vbCrLf)


For i = 0 To UBound(vrLinha) - 1
    If vrLinha(i) Like cChave & "=*" Then
       LerArquivoConfiguracaoEditor = Mid(vrLinha(i), InStr(vrLinha(i), "=") + 1, Len(vrLinha(i)) - InStr(vrLinha(i), "="))
       Exit For
    End If
Next

Exit Function
djfdjkf:
MsgBox Err.Description
End Function



