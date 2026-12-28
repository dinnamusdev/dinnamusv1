Attribute VB_Name = "backup"
Public Function ExecutaBackup(tsNomeDoServidor As String, cDevice As String, cBanco As String, UsuarioAtivo As String, SenhaAtiva As String) As Boolean

Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
Dim rs As New ADODB.Recordset
Dim oBackup As SQLDMO.backup

Screen.MousePointer = vbHourglass

On Error GoTo Erro:
    Set oBackup = New SQLDMO.backup
    Set oBackupEvent = oBackup ' enable eventos
    
    'set configurações
    Set gSQLServer = Nothing
    oBackup.Database = cBanco
    
    oBackup.Devices = cDevice

    Screen.MousePointer = vbHourglass
    'faz con que informe  o andamento do backup em porcentagem
    oBackup.PercentCompleteNotification = 1
    
    'Configura o objeto gSQLServer (con a string de conecção)
    Set gSQLServer = New SQLDMO.SQLServer
    gSQLServer.LoginTimeout = 15
    gSQLServer.Connect tsNomeDoServidor, UsuarioAtivo, SenhaAtiva
   
    'Executa Backup
    DoEvents
    oBackup.SQLBackup gSQLServer

    Screen.MousePointer = vbDefault
   
    Set oBackupEvent = Nothing
    Set oBackup = Nothing

    Call gSQLServer.DisConnect
    Set gSQLServer = Nothing

    Screen.MousePointer = vbDefault
    ExecutaBackup = True

Exit Function
Erro:
Screen.MousePointer = vbDefault
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If gSQLServer.status = 1 Then
    Call gSQLServer.DisConnect
    Set gSQLServer = Nothing
End If
Screen.MousePointer = vbDefault
ExecutaBackup = False
End Function



Private Sub oBackupEvent_Complete(ByVal Message As String)
On Error GoTo Erro
    
    
    'MensagemAoUsuario Message & vbCrLf, "Alerta"

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub oBackupEvent_NextMedia(ByVal Message As String)
On Error GoTo Erro
    
    
    'MensagemAoUsuario Message & vbCrLf, "Alerta"

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub oBackupEvent_PercentComplete(ByVal Message As String, ByVal Percent As Long)
On Error GoTo Erro
    
    'DoEvents
    'If Percent = 100 Then
    '    txAndamento.Text = Left(txAndamento.Text, Len(txAndamento.Text) - 5)
    '    txAndamento.Text = txAndamento.Text & "." & Padl(CStr(Percent), 4, " ") & "%"
    '    txAndamento.Text = txAndamento.Text & vbCrLf & "Backup Concluído." & vbCrLf & "Delalhes:" & vbCrLf
    'ElseIf Percent > 1 Then
    '    txAndamento.Text = Left(txAndamento.Text, Len(txAndamento.Text) - 5)
    '    txAndamento.Text = txAndamento.Text & "." & Padl(CStr(Percent), 4, " ") & "%"
    'Else
    '    txAndamento.Text = txAndamento.Text & "Realizando Backup." & vbCrLf
    '    txAndamento.Text = txAndamento.Text & "." & Padl(CStr(Percent), 4, " ") & "%"
    'End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Public Function RestauraBackup_2(vLocalBackup As String, cBancoAtivo As String, cNomeArquivoDados As String, cNomeArquivoLog As String, cUsuario As String, cSenha As String, cNomeHost As String) As String
On Error GoTo ErrHandler:
Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String

cnConexao.Open "Provider=SQLOLEDB.1;Password=" & cSenha & _
                    ";Persist Security Info=True;User ID=" & cUsuario & _
                    ";Initial Catalog=master" & _
                    ";Data Source=" & cNomeHost

cStringSQL = "Restore FILELISTONLY FROM DISK = '" & vLocalBackup & "' " & _
           " RESTORE DATABASE " & cBancoAtivo & _
           " FROM DISK = '" & vLocalBackup & "' " & _
           " With Move 'principal_Data' TO '" & cNomeArquivoDados & "', " & _
           " Move 'principal_Log' TO '" & cNomeArquivoLog & "' "
executa:
cnConexao.Execute cStringSQL
   
RestauraBackup_2 = ""


Exit Function
ErrHandler:
If Err.Number = -2147217871 Then
    Dim cRet As String
    cRet = InputBox("O processo de inicialização do banco gerou tempo excedido. Aumente o tempo ou finalize com ESC", "Restaurar MultiFilial", cnConexao.CommandTimeout)
    If IsNumeric(cRet) Then
       cnConexao.CommandTimeout = CInt(cRet)
       GoTo executa
    End If
Else
    MsgBox "Error " & Err.Description
    RestauraBackup_2 = Err.Description
End If
End Function

