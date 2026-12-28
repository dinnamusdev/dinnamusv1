Attribute VB_Name = "Transmissor"
Public SMTP_OK As Boolean
Public CnxSmtpMail As New MailDinnamuS.smtp
Public Function SMTP_Erro() As String
On Error GoTo dskjdks

SMTP_Erro = CnxSmtpMail.MensagemErro

Exit Function
dskjdks:
MsgBox Err.Description


End Function
Public Function SMTP_LigarServidor(Servidor As String, Porta As String, Usuario As String, Senha As String, SSL As Boolean, Autenticar As Boolean, bTestar As Boolean) As Boolean
On Error GoTo dskjdks

If Not SMTP_OK Or Not bTestar Then
    If CnxSmtpMail.Configurar(Servidor, Porta, Autenticar, Usuario, Senha, SSL) Then
        If bTestar Then
            SMTP_LigarServidor = CnxSmtpMail.Enviar(Usuario, Usuario, "Integrador DinnamuS - Mensagem de Teste SMTP", "Mensagem Automatica de Teste do Servidor SMTP", , True, True, True)
        Else
            SMTP_LigarServidor = True
        End If
        
        SMTP_OK = SMTP_LigarServidor
    Else
        SMTP_OK = False
    End If
End If

Exit Function
dskjdks:
MsgBox Err.Description
End Function
Public Function SMTP_DesligarServidor() As Boolean
On Error GoTo dskjdks

CnxSmtpMail.Finalizar

SMTP_DesligarServidor = True

Exit Function
dskjdks:
MsgBox Err.Description
End Function

Function SMTP_TestarServidor(Servidor As String, Porta As String, Usuario As String, Senha As String, SSL As Boolean, Autenticar As Boolean, bTestarServidor As Boolean) As Boolean
On Error GoTo ksjdksjk

If SMTP_LigarServidor(Servidor, Porta, Usuario, Senha, SSL, Autenticar, bTestarServidor) Then
    SMTP_TestarServidor = True
End If

SMTP_DesligarServidor

Exit Function
ksjdksjk:
MsgBox Err.Description
End Function

Function TestarServidorPOP(Servidor As String, Porta As String, Usuario As String, Senha As String, SSL As Boolean) As Boolean
On Error GoTo ksjdksjk

TestarServidorPOP = CnxPopMail.PopMailDinnamuS.Conectar(Servidor, Porta, SSL, Usuario, Senha)

If Not TestarServidorPOP = True Then
    MsgBox CnxPopMail.PopMailDinnamuS.MensagemErro
End If

CnxPopMail.PopMailDinnamuS.Disconectar
Exit Function
ksjdksjk:
MsgBox Err.Description
Resume Next
End Function


Function Transmissor_EnviarArquivo(nIDArquivo As Long) As Boolean
On Error GoTo sdkjskjdk

If IIf(IsNull(rstCFG.Fields("smtp_ok").Value), False, rstCFG.Fields("smtp_ok").Value) Then
    'If getDao.ExecutaSQL("update Transmissor_Enviar_arquivos set status='ENVIANDO' where id=" & nIDArquivo) Then
        If Transmissor_EnviarArquivo_Acao(nIDArquivo) Then
           Transmissor_EnviarArquivo = True
           getDao.ExecutaSQL "update Transmissor_Enviar_arquivos set status='ENVIADO' where id=" & nIDArquivo
        Else
           getDao.ExecutaSQL "update Transmissor_Enviar_arquivos set status=NULL where id=" & nIDArquivo
        End If
    'End If
Else
    MsgBox "O serviço smtp não foi configurado", vbExclamation, "Enviar Arquivo"
End If

Transmissor_EnviarArquivo = True
Exit Function
sdkjskjdk:
MsgBox Err.Description
End Function
Private Function Transmissor_EnviarArquivo_Acao(nIDArquivo As Long) As Boolean
On Error GoTo sdkjskjdk


    Dim rstTmpArquivo As New ADODB.Recordset
    Dim rstTmpArquivo_Email As New ADODB.Recordset
    
    Set rstTmpArquivo = getDao.GerarResultSet("select * from Transmissor_Enviar_arquivos where id=" & nIDArquivo)
    Dim cRemetente As String
    Dim cDestinatario As String
    Dim cAssunto As String
    Dim cMensagem As String
    Dim cNomeArquivoTrx As String
    cRemetente = rstCFG.Fields("smtp_usuario").Value
    
    Set rstTmpArquivo_Email = getDao.GerarResultSet("select * from Transmissor_Enviar_Arquivos_Transmitir where idarquivo=" & nIDArquivo)
    
    cAssunto = "TRX_DTI_1.0" & _
              "|#|LJ.DEST:" & rstTmpArquivo_Email.Fields("LOJADESTINO").Value
    cAssunto = cAssunto & "|#|" & Base64Encode(cAssunto)
              
               '"|#|" & Base64Encode("LOJA DESTINO:  |#| TRANSMISSOR DINNAMUS 1.0: " & Date & " " & Time)
    
    
    With rstTmpArquivo_Email
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      cMensagem = "LJ.ORIG:" & rstCFG.Fields("LOJA").Value & vbCrLf
                      cMensagem = cMensagem & " |#|LJ:DEST:" & rstTmpArquivo_Email.Fields("LOJADESTINO").Value & vbCrLf
                      cMensagem = cMensagem & " |#|ID:" & rstTmpArquivo.Fields("idregistro").Value & vbCrLf
                      cMensagem = cMensagem & " |#|DT.ENV:" & rstTmpArquivo.Fields("DATA").Value & vbCrLf
                      cMensagem = cMensagem & " |#| " & Base64Encode(cMensagem)
                      
                      cDestinatario = rstTmpArquivo_Email.Fields("email").Value
                      cNomeArquivoTrx = Transmissor_GerarArquivoParaTransmissao(nIDArquivo, rstTmpArquivo.Fields("NomeArquivo").Value, rstTmpArquivo.Fields("arquivo"))
                      
                      If Len(Trim(cNomeArquivoTrx)) > 0 Then
                          Dim clAnexo As New Collection
                          clAnexo.Add cNomeArquivoTrx
                          
                          Transmissor_IniciarServidoresDeConectividade_SMTP False
                          
                          Debug.Print "Enviado : " & cAssunto & " - Para: " & cDestinatario
                          
                          Transmissor_EnviarArquivo_Acao = CnxSmtpMail.Enviar(cRemetente, cDestinatario, cAssunto, cMensagem, clAnexo, True, True, True)
                          
                          If Not Transmissor_EnviarArquivo_GravarLog(nIDArquivo, rstTmpArquivo_Email.Fields("id").Value, Transmissor_EnviarArquivo_Acao, CnxSmtpMail.MensagemErro) Then Exit Function
                          
                          If Not Transmissor_EnviarArquivo_Acao Then Exit Function
                          
                      End If
                        
                      .MoveNext
            Wend
         End If
    End With
    

'Transmissor_EnviarArquivo_Acao = True
Exit Function
sdkjskjdk:
MsgBox Err.Description
'Resume Next
End Function
Function Transmissor_EnviarArquivo_GravarLog(nIDArquivo As Long, nIDEnvio As Long, bEnviado As Boolean, cMensagem As String) As Boolean
On Error GoTo sdskdjk

Dim cSQL As String

cSQL = "INSERT INTO Transmissor_Enviar_Arquivos_Transmitir_Log" & _
                      "(id, id_Arquivo_transmitido, Enviado, DataHoraTransmissao, Mensagem)" & _
"VALUES     (" & getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao.ConnectionString, "Transmissor_Enviar_Arquivos_Transmitir_Log") & _
            "," & nIDEnvio & "," & IIf(bEnviado, "1", "0") & "," & _
              "'" & Format(Date & " " & Time, "mm/dd/yyyy hh:MM:ss") & "','" & cMensagem & "')"
            
            
If getDao.ExecutaSQL(cSQL) Then
    If Not bEnviado Then
        Dim nFimDaFila As Long
        
        nFimDaFila = getDao.GerarResultSet("select isnull(max(ordem),0)+1 ordem  from Transmissor_Enviar_Arquivos").Fields("Ordem").Value
        
        cSQL = "update Transmissor_Enviar_arquivos set ordem=" & nFimDaFila & " where id=" & nIDArquivo
        
        If Not getDao.ExecutaSQL(cSQL) Then
           Exit Function
        End If
    End If
    
    Transmissor_EnviarArquivo_GravarLog = True
    
End If

Exit Function
sdskdjk:
MsgBox Err.Description
Resume Next
End Function
Function Transmissor_GerarArquivoParaTransmissao(nIDArquivo As Long, cNomeArquivo As String, fldArquivo As ADODB.Field) As String
On Error GoTo sdkjskjdk
Dim cArquivoTransmissao As String
Dim cNomeArquivoGerado As String
If Dir(".\trx_tmp", vbDirectory) = "" Then
    MkDir ".\trx_tmp"
End If

If InStrRev(cNomeArquivo, "\") > 0 Then
    cNomeArquivoGerado = ".\trx_tmp\" & Mid(cNomeArquivo, InStrRev(cNomeArquivo, "\") + 1)
Else
    cNomeArquivoGerado = ".\trx_tmp\" & cNomeArquivo
End If

If Left(cNomeArquivoGerado, 1) = "." Then
    cNomeArquivoGerado = Replace(CurDir & Mid(cNomeArquivoGerado, 2), "\\", "\")
End If


If BlobToFile(fldArquivo, cNomeArquivoGerado) Then
    Transmissor_GerarArquivoParaTransmissao = cNomeArquivoGerado
End If

Exit Function
sdkjskjdk:
MsgBox Err.Description

End Function
'
'

Public Function Transmissor_CarregarCFG(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjsk

Set rstCFG = getDao.Gerar_ResultSet_Editaval("select * from Transmissor_Enviar_Arquivo_CFG where loja=" & nCodigoLoja, adOpenStatic, adLockBatchOptimistic)


Transmissor_CarregarCFG = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function Transmissor_IniciarServidoresDeConectividade() As Boolean

    If Transmissor_IniciarServidoresDeConectividade_SMTP(False) Then
        If Transmissor_IniciarServidoresDeConectividade_POP() Then
            Transmissor_IniciarServidoresDeConectividade = True
        End If
    End If
        
End Function


Function Transmissor_IniciarServidoresDeConectividade_SMTP(bTestarServidor As Boolean) As Boolean
On Error GoTo skdjskj
Dim bSmtp_OK As Boolean
Dim bPOP_OK As Boolean
If rstCFG.RecordCount > 0 Then
    If IIf(IsNull(rstCFG.Fields("smtp_ok").Value), False, rstCFG.Fields("smtp_ok").Value) Then
        bSmtp_OK = SMTP_LigarServidor(rstCFG.Fields("smtp_servidor").Value, _
                           rstCFG.Fields("smtp_porta").Value, _
                           rstCFG.Fields("smtp_usuario").Value, _
                           rstCFG.Fields("smtp_senha").Value, _
                           rstCFG.Fields("smtp_autenticar").Value, _
                           rstCFG.Fields("smtp_ssl").Value, bTestarServidor)
    Else
        If MsgBox("O servidor de Envio(SMTP) não foi configurado corretamente. Deseja configurar ?", vbYesNo + vbQuestion) = vbNo Then
           End
        End If
    End If
End If
 
Transmissor_IniciarServidoresDeConectividade_SMTP = bSmtp_OK
 
Exit Function
skdjskj:
MsgBox Err.Description

End Function


Function Transmissor_IniciarServidoresDeConectividade_POP(Optional bForcaReconexao As Boolean) As Boolean
On Error GoTo skdjskj
'Dim bSmtp_OK As Boolean
Dim bPOP_OK As Boolean
If rstCFG.RecordCount > 0 Then
    If IIf(IsNull(rstCFG.Fields("pop_ok").Value), False, rstCFG.Fields("pop_ok").Value) Then
        bPOP_OK = POP_LigarServidor(rstCFG.Fields("pop_servidor").Value, _
                           rstCFG.Fields("pop_porta").Value, _
                           rstCFG.Fields("pop_usuario").Value, _
                           rstCFG.Fields("pop_senha").Value, _
                           rstCFG.Fields("pop_ssl").Value, bForcaReconexao)
    Else
        If MsgBox("O servidor de Envio(POP) não foi configurado corretamente. Deseja configurar ?", vbYesNo + vbQuestion) = vbNo Then
           End
        
            
        End If
    End If
End If
 
Transmissor_IniciarServidoresDeConectividade_POP = bPOP_OK
 
 
 
Exit Function
skdjskj:
MsgBox Err.Description

End Function



