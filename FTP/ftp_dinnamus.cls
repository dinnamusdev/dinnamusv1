VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ftp_Dinnamus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public cComandoExecutado As String
Private Const nMaximoTentativasExcluirArquivoOcupado As Integer = 100
Private nTentativasExcluirArquivoOcupado As Integer
Private bArquivoOcupado As Boolean
Private bConexaoCancelada As Boolean
Private bStatusMonitor As Boolean
Private nIndice As Integer
Private clDadosArquivoTransferido As New Collection
Private cErroFTP As String
Private cMensagemProcedimento As String
Private cMensagemFTP As String
Private WithEvents Dinnamus_FTP  As InetCtlsObjects.Inet
Attribute Dinnamus_FTP.VB_VarHelpID = -1


Event ArquivoProcessado(nIndice As Integer, cStatus As String)
Event ArquivoEncontrado(clArquivos As Collection)
Event MensagemFTP(cStringMensagem As String)
 

Public Sub TimeoutRequisitando(nSegundos As Integer)
        nTimeoutRequisitando = nSegundos
End Sub
Public Function ConectarFTP(cUrl As String, cUsuario As String, cSenha As String) As Boolean
On Error GoTo kfjdkjfkd

Dinnamus_FTP.URL = cUrl
Dinnamus_FTP.Proxy = cUrl
Dinnamus_FTP.UserName = cUsuario
Dinnamus_FTP.Password = cSenha
bStatusMonitor = True
If Not ExecutarComandoFTP("dir") Then Exit Function

If Not Mensagem_Erro Then
   Exit Function
End If

ConectarFTP = True

Exit Function
kfjdkjfkd:
MsgBox Err.Description, App.EXEName
End Function
Private Function Mensagem_FTP() As String
On Error GoTo kjdfkj
   
Mensagem_FTP = cMensagemFTP


Exit Function
kjdfkj:
MsgBox Err.Description, App.EXEName
End Function

Public Function Mensagem_Erro() As Boolean
On Error GoTo kjdfkj
If Len(Trim(cErroFTP)) > 0 Then
   MsgBox cErroFTP, vbExclamation, "FTP Dinnamus"
Else
   Mensagem_Erro = True
End If

Exit Function
kjdfkj:
MsgBox Err.Description
End Function
Private Function ExecutarComandoFTP(cComando As String) As Boolean
On Error GoTo kdfkjdk

If Not Status_MonitordeArquivos Then
   Dinnamus_FTP.Cancel
   Exit Function
End If

cComandoExecutado = cComando
Debug.Print "Executando metodo ExecutarComandoFTP"
'RaiseEvent MensagemFTP(cComando)

Dinnamus_FTP.Execute , cComando

terminaComando

ExecutarComandoFTP = True

Exit Function
kdfkjdk:
'If Err.Number <> 35761 And Err.Number <> 35754 Then
'   MsgBox Err.Description & "- ExecutaComandoFTP"
'
'End If
MsgBox Err.Description
End Function
Public Function Upload_Arquivo(cCaminhoOrigem As String, clArquivos As Collection, cDestino As String) As Boolean
On Error GoTo skdjsk

For nIndice = 1 To clArquivos.Count
    cNomeArquivo = clArquivos(nIndice)
    ExecutarComandoFTP "SEND " & cCaminhoOrigem & clArquivos(nIndice) & " " & cDestino & clArquivos(nIndice)
    RaiseEvent ArquivoProcessado(nIndice, cMensagemProcedimento)
Next

Upload_Arquivo = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Public Function Delete_Arquivo(cCaminhoOrigem As String, clArquivos As Collection) As Boolean
On Error GoTo skdjsk

For nIndice = 1 To clArquivos.Count
        
    cNomeArquivo = clArquivos(nIndice)
    
'    ExecutarComandoFTP "QUIT"
          
    ExecutarComandoFTP "DELETE " & cCaminhoOrigem & clArquivos(nIndice)
    
    RaiseEvent ArquivoProcessado(nIndice, cMensagemProcedimento)
Next

ExecutarComandoFTP "QUIT"

Delete_Arquivo = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Public Function FecharFTP() As Boolean
On Error GoTo dkskjk

ExecutarComandoFTP "CLOSE"


Exit Function
dkskjk:
MsgBox Err.Description, App.EXEName
End Function
Private Sub Class_Initialize()
On Error GoTo kdjskj

TimeoutRequisitando 5
bStatusMonitor = True
Set Dinnamus_FTP = New InetCtlsObjects.Inet

Dinnamus_FTP.AccessType = icDirect
Dinnamus_FTP.RequestTimeout = 20
Dinnamus_FTP.Protocol = icFTP
Dinnamus_FTP.RemotePort = 21



Exit Sub
kdjskj:
MsgBox Err.Description
End Sub

Private Sub Class_Terminate()
    
    Set Dinnamus_FTP = Nothing
    Set clDadosArquivoTransferido = Nothing
    
End Sub

Private Sub terminaComando()
On Error GoTo kjdkjs
 
 
Do While Dinnamus_FTP.StillExecuting And Status_MonitordeArquivos
    
   If Not bStatusMonitor Then
      Dinnamus_FTP.Cancel
      Exit Sub
   End If
  ' RaiseEvent MensagemFTP("Executado comando--->" & cComandoExecutado)
   Debug.Print "terminacomando :" & cComandoExecutado
   DoEvents
    
   Loop
Exit Sub
 
kjdkjs:
MsgBox Err.Description
End Sub



Private Sub Dinnamus_FTP_StateChanged(ByVal State As Integer)
On Error GoTo dkjfkd
If State <> 5 Then
  cTempoInicioTimeouRequisitando = ""
  nVezesRequisitando = 0
End If

If Not bStatusMonitor Then Exit Sub

Select Case State

        Case icResolvingHost
            cMensagemProcedimento = "Resolvendo Host"
        Case icHostResolved
            cMensagemProcedimento = "Host Resolvido"
        Case icConnecting
            cMensagemProcedimento = "Conectando ..."
        Case icConnected
            cMensagemProcedimento = "Conectado"
        Case icRequesting
            cMensagemProcedimento = "Requesitando ..."
        Case icRequestSent
            cMensagemProcedimento = "Requesição enviada"
        Case icReceivingResponse
            cMensagemProcedimento = "Recebendo ..."
        Case icResponseReceived
            cMensagemProcedimento = "Resposta recebida"
        Case icDisconnecting
            cMensagemProcedimento = "Desconectando ..."
        Case icDisconnected
            cMensagemProcedimento = "Desconectado"
        Case icError
            'cMensagemProcedimento = Dinnamus_FTP.ResponseInfo
                        
            If Dinnamus_FTP.ResponseCode = 12031 Then   'Conexao finalizada
               bConexaoCancelada = True
               Parar_MonitordeArquivos
            ElseIf Dinnamus_FTP.ResponseCode = 12003 Then 'Arquivo ocupado por outro processo
                    bArquivoOcupado = True
            End If
            
        Case icResponseCompleted
            cMensagemProcedimento = "operacao Completa"
            
    End Select
    
    RaiseEvent MensagemFTP(cMensagemProcedimento & IIf(Dinnamus_FTP.ResponseCode <> 0, "    CodigoStatus:" & Dinnamus_FTP.ResponseCode & " - Descricao:" & Dinnamus_FTP.ResponseInfo, ""))
    

    
    Exit Sub
dkjfkd:
    MsgBox Err.Description
     
End Sub

Public Function Iniciar_MonitordeArquivos(cCaminho As String, cArquivos As String) As Integer
On Error GoTo sdkjskjdk
'Retorno
'0 - Falha no Metodo
'1 - Monitor Parado
'2 - Conexao encerrada
If Not bStatusMonitor Then Exit Function

Dim clListaArquivoEncontrados As New Collection

' ExecutarComandoFTP "CD " & cCaminho

'Set clListaArquivoEncontrados = VerificaDadosRetornados(cArquivos)
Dim i As Integer
Dim nSeg As Integer
Dim cMomentoInicial As String

While bStatusMonitor
         
         Set clListaArquivoEncontrados = VerificaDadosRetornados(cArquivos, cCaminho)
        
         If bStatusMonitor Then
            If clListaArquivoEncontrados.Count > 0 Then
               'RaiseEvent ArquivoEncontrado(clListaArquivoEncontrados)
            End If
         End If
      
      
Wend

Set clListaArquivoEncontrados = Nothing
If Not bConexaoCancelada Then
   Iniciar_MonitordeArquivos = 1
Else
   Iniciar_MonitordeArquivos = 2
End If

Exit Function
sdkjskjdk:
MsgBox Err.Description & " - status: " & bStatusMonitor, , "FTP Dinnamus 1.0"
 Resume Next
        
End Function

Public Function Status_MonitordeArquivos() As Boolean
         Status_MonitordeArquivos = bStatusMonitor
End Function
Public Function Parar_MonitordeArquivos() As Boolean
         bStatusMonitor = False
         
         
         
End Function

Private Function VerificaDadosRetornados(cArquivos As String, cCaminho As String) As Collection
On Error GoTo sdkjskjdk

Dim clDados As New Collection
Dim vrLista As Variant
Dim Data As String

If ExecutarComandoFTP("dir /" & cCaminho) Then
    
    Debug.Print "Executando metodo VerificaDadosRetornados"
    
    Data = Dinnamus_FTP.GetChunk(1024, icString)
    While LenB(Data) > 0
       vrLista = Split(Replace(Data, Chr(10), ""), Chr(13))
       For i = 0 To UBound(vrLista)
           If Len(Trim(vrLista(i))) > 0 Then
              If UCase(vrLista(i)) Like "*" & UCase(Right(cArquivos, 4)) Then
                 clDados.Add vrLista(i)
              End If
           End If
       Next
       Data = Dinnamus_FTP.GetChunk(1024, icString)
    Wend

End If

Set VerificaDadosRetornados = clDados

Exit Function

sdkjskjdk:
MsgBox Err.Description, App.EXEName


End Function

Public Function Download_Arquivo(cCaminhoOrigem As String, clArquivos As Collection, cDestino As String) As Boolean
On Error GoTo sdkjskjdk

For nIndice = 1 To clArquivos.Count
    cNomeArquivo = clArquivos(nIndice)
    
    'Download_Arquivo_2 CStr(clArquivos(nIndice)), CStr(cCaminhoOrigem)
    
    ExecutarComandoFTP "GET " & cCaminhoOrigem & clArquivos(nIndice) & " " & cDestino & clArquivos(nIndice)
   
    RaiseEvent ArquivoProcessado(nIndice, cMensagemProcedimento)
Next

Download_Arquivo = True

Exit Function
sdkjskjdk:
MsgBox Err.Description, App.EXEName
Resume Next

End Function

Function Download_Arquivo_2(cArquivo As String, cURL_FTP As String) As Boolean

On Error GoTo kjkdfjdk

 Dim cCaminhoArquivo As String
 
 Dim arquivo() As Byte
 
 cCaminhoArquivo = cURL_FTP & cArquivo
 
 Open cArquivo For Binary Access Write As #1

 arquivo() = Dinnamus_FTP.OpenURL(cCaminhoArquivo, icByteArray)
  
 Put #1, , arquivo()

 Close #1
 

Exit Function
kjkdfjdk:
MsgBox Err.Description



End Function
Private Function PararProcessamento(nSegundo As Integer) As Boolean
On Error GoTo sdskjk

Dim nMomentoInicial As String
nMomentoInicial = CStr(Time)

While DateDiff("s", nMomentoInicial, Time) <= nSegundo
        DoEvents
Wend


PararProcessamento = True

Exit Function
sdskjk:
MsgBox Err.Description
End Function




