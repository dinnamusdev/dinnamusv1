Attribute VB_Name = "receptor"
Public bTransferenciaRecebida  As Boolean
Public rstArquivosRecebidos As New ADODB.Recordset
Public POP_Conectado As Boolean
Public CnxPopMail As New MailDinnamuS.Pop
Function Receptor_VerificarMensagens(nLojaAtual As Long) As Boolean
On Error GoTo sdkjskj
Dim cInfoMsgCompleta As String
Dim cInfoMsgDecodificada As String
 
Dim cCorpoMsg As String
Dim cNomeArquivo As String
Dim nPosIdMsgTransmissor As Integer
Dim vrDadosInfo As Variant
Dim nTotalMSG As Integer

Dim nIDregistro As Long
Dim cModulo As String
Dim nLojaOrigem As Integer
Dim nLojaDestino As Integer
Dim cDataEnvio As String
Dim cNomeArquivoSalvo As String

Transmissor_IniciarServidoresDeConectividade_POP True

nTotalMSG = CnxPopMail.PopMailDinnamuS.MensagensTotal()

' FERNANDOZOE@IG.COM.BR|FERNANDO_ZOE@YAHOO.COM.BR|TRANSFERENCIA | ID : 236|VFJBTlNNSVNTT1IgRElOTkFNVVMgMS4wOiAxNi8xMi8xMiAxODowOTo0Mw==
If nTotalMSG > 0 Then
    For i = 1 To nTotalMSG
        DoEvents
                
        cInfoMsgCompleta = CnxPopMail.PopMailDinnamuS.MensagemInformacao(i)
        
        If cInfoMsgCompleta Like "*DinnamuS*Teste SMTP*" Then
           CnxPopMail.PopMailDinnamuS.MensagemDeletar (i)
        Else
        nPosIdMsgTransmissor = InStr(cInfoMsgCompleta, "TRX_DTI_1.0")
        
        If nPosIdMsgTransmissor > 0 Then
            
            vrDadosInfo = Split(cInfoMsgCompleta, "|#|")
            
            If UBound(vrDadosInfo) > 0 Then
            
                cInfoMsgDecodificada = Base64Decode(vrDadosInfo(2))
                
                vrDadosInfo = Split(cInfoMsgDecodificada, "|#|")
                
                If vrDadosInfo(0) = "TRX_DTI_1.0" Then
                
                    cCorpoMsg = CnxPopMail.PopMailDinnamuS.MensagemCorpo(i)
                    
                    Debug.Print cCorpoMsg
                    Dim vrCorpoMSG As Variant
                    
                    vrCorpoMSG = Split(cCorpoMsg, "|#|")
                    'vrDadosInfo = Split(Mid(CnxPopMail.PopMailDinnamuS.MensagemInformacao(i), nPosIdMsgTransmissor), "|#|")
                    
                    'cCorpoMsg = CnxPopMail.PopMailDinnamuS.MensagemInformacao(i)
                    'Debug.Print CnxPopMail.PopMailDinnamuS.MensagemCorpo(i)
                                
                    If UBound(vrCorpoMSG) > 0 Then
                       
                       vrCorpoMSG = Split(Base64Decode(vrCorpoMSG(UBound(vrCorpoMSG))), "|#|")
                       'Dim cIDRegistro As String
                       
                       'Dim nLojaOrigemTRX As Integer
                       
                       nLojaDestino = CInt(Trim(Replace(vrCorpoMSG(1), "LJ:DEST:", "")))
                       'If nLojaDestino = nLojaAtual Then
                            nIDregistro = CDbl(Trim(Replace(vrCorpoMSG(2), "ID:", "")))
                            nLojaOrigem = CInt(Trim(Replace(vrCorpoMSG(0), "LJ.ORIG:", "")))
                            cDataEnvio = Replace(Trim(Replace(vrCorpoMSG(3), "DT.ENV:", "")), vbCrLf, "")
                            cNomeArquivo = CnxPopMail.PopMailDinnamuS.MensagemAnexos(i)
                            If Len(Trim(cNomeArquivo)) > 0 Then
                               If CnxPopMail.PopMailDinnamuS.MensagemAnexosSalvar(i, cNomeArquivo, CurDir) Then
                                   cNomeArquivoSalvo = Replace(CurDir & "\" & cNomeArquivo, "\\", "\")
                               End If
                            End If
                            If Receptor_ReceberArquivo(nIDregistro, "TRANSFERENCIA", CDate(cDataEnvio), Date & " " & Time, nLojaOrigem, nLojaDestino, cNomeArquivoSalvo) Then
                               CnxPopMail.PopMailDinnamuS.MensagemDeletar (i)
                            End If
                       'End If
                    End If
                End If
            End If
            
        End If
      End If
    Next
    
End If


CnxPopMail.PopMailDinnamuS.Disconectar
Receptor_VerificarMensagens = True
Exit Function
sdkjskj:
MsgBox Err.Description

End Function

Public Function Receptor_ReceberArquivo(nIDregistro As Long, cNomeModulo As String, dDataHoraEnvio As Date, dDataHoraChegada As Date, nLojaOrigem As Integer, nLojaDestino As Integer, cNomeArquivo As String) As Boolean
On Error GoTo skdjskdj

Dim cSQL As String
Dim nId As Long

If getDao.GerarResultSet("select 1 from Transmissor_Receber_Arquivos where idregistro='" & nIDregistro & "' and lojaorigem='" & nLojaDestino & "'").RecordCount = 0 Then

nId = getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao.ConnectionString, "Transmissor_Receber_Arquivos")

cSQL = "INSERT INTO Transmissor_Receber_Arquivos" & _
"(ID, NomeModulo, IDRegistro, DataHoraChegada, DataHoraEnvio, LojaOrigem, LojaDestino) values" & _
"(" & nId & ", '" & cNomeModulo & "', " & nIDregistro & ", '" & _
Format(dDataHoraChegada, "mm/dd/yy hh:MM:ss") & _
"','" & Format(dDataHoraEnvio, "mm/dd/yy hh:MM:ss") & _
"', " & nLojaOrigem & ", " & nLojaDestino & ")"


If getDao.ExecutaSQL(cSQL) Then
    If Len(Trim(cNomeArquivo)) > 0 And Dir(cNomeArquivo) <> "" Then
        
        Dim rstTmp As New ADODB.Recordset
        Set rstTmp = getDao.Gerar_ResultSet_Editaval("select id,arquivo from Transmissor_Receber_Arquivos where id=" & nId, adOpenStatic, adLockBatchOptimistic)
        With rstTmp
             If .RecordCount > 0 Then
                FileToBlob rstTmp.Fields("arquivo"), cNomeArquivo
                
                .UpdateBatch adAffectAllChapters
             End If
        End With
        
    End If
End If

End If

Receptor_ReceberArquivo = True
Exit Function
skdjskdj:
MsgBox Err.Description

End Function

Public Function POP_LigarServidor(Servidor As String, Porta As String, Usuario As String, Senha As String, SSL As Boolean, Optional bForcaReconexao As Boolean) As Boolean
On Error GoTo dskjdks

'CnxPopMail.PopMailDinnamuS.Conectado
If Not POP_Conectado Or bForcaReconexao Then
    If CnxPopMail.PopMailDinnamuS.Conectar(Servidor, Porta, SSL, Usuario, Senha) Then
        POP_Conectado = True
        POP_LigarServidor = True 'CnxSmtpMail.Enviar(Usuario, Usuario, "Integrador DinnamuS - Mensagem de Teste SMTP", "Mensagem Automatica de Teste do Servidor SMTP", , True)
    Else
        POP_Conectado = False
    End If
End If

Exit Function
dskjdks:
MsgBox Err.Description
End Function


Public Function POP_DesLigarServidor() As Boolean
On Error GoTo dskjdks


CnxPopMail.PopMailDinnamuS.Disconectar

POP_Conectado = False
POP_DesLigarServidor = True

Exit Function
dskjdks:
MsgBox Err.Description
End Function




Public Function Receptor_ListarArquivosRecebidos(nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo skjdskj

Dim cSQL As String

cSQL = "select tra.*, l2.nome NomeLojaOrigem from Transmissor_Receber_Arquivos tra inner join lojas l on l.codigo=tra.lojadestino inner join lojas l2 on l2.codigo=tra.lojaorigem where status is null and tra.lojadestino=" & nCodigoLoja & " order by tra.id"

Set Receptor_ListarArquivosRecebidos = getDao.GerarResultSet(cSQL)

Exit Function
skjdskj:
MsgBox Err.Description
End Function
