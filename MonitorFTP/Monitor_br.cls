VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Monitor_br"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private Const nStatusIniciado As Integer = 1
Private Const nStatusParado As Integer = 2
Private Const nStatusExecutando As Integer = 3
Private nStatusMonitor As Integer

Private WithEvents dftFtpDinnamus As ftp_Dinnamus
Attribute dftFtpDinnamus.VB_VarHelpID = -1
Private mtMonitor As New Monitor_vo
Private logAtiv_VO As New LogAtividades_vo
Private logAtiv_BR As New LogAtividades_br
Event ArquivoEncontradoMonitorFTP(lgvologAtiv_VO As LogAtividades_vo)

Public Function Monitor_ConteudoArquivoLog() As ADODB.Recordset
        Set Monitor_ConteudoArquivoLog = logAtiv_BR.LogAtividades_ConteudoArquivoLOG
End Function

Public Function NomeServidorFTP() As String
                NomeServidorFTP = mtMonitor.cServidorFTP
End Function

Public Function NomePastaLocal() As String
                NomePastaLocal = mtMonitor.cPastaLocalArmazenamento
End Function

Private Function Monitor_BaixarArquivo(cNomeArquivo As String) As Boolean
On Error GoTo skdjsk

Dim clArquivos As New Collection

clArquivos.Add cNomeArquivo
 
Monitor_BaixarArquivo = dftFtpDinnamus.Download_Arquivo("/" & mtMonitor.cPastaArquivos_ServidorFTP, clArquivos, mtMonitor.cPastaLocalArmazenamento)


Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Function Monitor_DeletarArquivo(cNomeArquivo As String) As Boolean
On Error GoTo skdjsk

Dim clArquivos As New Collection

clArquivos.Add cNomeArquivo
 
Monitor_DeletarArquivo = dftFtpDinnamus.Delete_Arquivo("/" & mtMonitor.cPastaArquivos_ServidorFTP, clArquivos)


Exit Function
skdjsk:
MsgBox Err.Description
End Function


Public Function NomeArquivoLog() As String
                NomeArquivoLog = mtMonitor.cArquivoLOG
End Function

Public Function monitor_status() As Integer
        monitor_status = nStatusMonitor
End Function
Private Function InicializarVariaveisApp() As Boolean

On Error GoTo djskdjksa
With mtMonitor
    .cServidorFTP = "ftp.dinnamus.com.br"
    .cUsuarioFTP = "dinnamus.com.br"
    .cSenhaFTP = "AZABRITO"
    .cPastaArquivos_ServidorFTP = "DinnamuS/Empresa/PastaFTP/"
    .cTipoArquivosMonitorar = "*.bak"
    .cPastaLocalArmazenamento = "c:\ftp\"
    .cArquivoLOG = "c:\LogFTP.xml"
End With

InicializarVariaveisApp = True
Exit Function
djskdjksa:

MsgBox Err.Description

End Function

Public Function Monitor_get() As Monitor_vo
On Error GoTo skdjskdjs

         Set Monitor_get = mtMonitor
         
Exit Function
skdjskdjs:
MsgBox Err.Description
End Function

Public Function Monitor_Iniciar() As Integer
On Error GoTo kdjsk
Dim nStatusMonitorFTP As Integer
If nStatusMonitor = nStatusParado Then
    If ConectarServidor_FTP() Then
       
       nStatusMonitor = nStatusExecutando
    
       nStatusMonitorFTP = dftFtpDinnamus.Iniciar_MonitordeArquivos(mtMonitor.cPastaArquivos_ServidorFTP, mtMonitor.cTipoArquivosMonitorar)
       
       Debug.Print nStatusMonitorFTP
       
    Else
       nStatusMonitorFTP = 3 'Nao pode conectar
       
    End If
    
    Status_ServidorParado
        
    
Else
   nStatusMonitorFTP = 4 'Monitor Executando
     
End If
    
Monitor_Iniciar = nStatusMonitorFTP

Exit Function

kdjsk:
MsgBox Err.Description

End Function

Private Function ConectarServidor_FTP() As Boolean

On Error GoTo kjkfjks

If nStatusMonitor = nStatusParado Then

   If dftFtpDinnamus.ConectarFTP(mtMonitor.cServidorFTP, mtMonitor.cUsuarioFTP, mtMonitor.cSenhaFTP) Then
      
      ConectarServidor_FTP = True
      
   End If
   
End If

Exit Function
kjkfjks:
MsgBox Err.Description

End Function

Private Sub Class_Initialize()
On Error GoTo fjdfdj
            
Set dftFtpDinnamus = New ftp_Dinnamus

InicializarVariaveisApp

If Not logAtiv_BR.LogAtividades_Iniciar(mtMonitor.cArquivoLOG) Then Exit Sub

nStatusMonitor = nStatusParado



Exit Sub
fjdfdj:
MsgBox Err.Description
            
End Sub

Private Sub Class_Terminate()
On Error GoTo skdsjk

If nStatusMonitor <> nStatusParado Then
  dftFtpDinnamus.FecharFTP
End If

Set dftFtpDinnamus = Nothing

Set logAtiv_BR = Nothing

Exit Sub
skdsjk:
MsgBox Err.Description
End Sub



Private Sub dftFtpDinnamus_MensagemFTP(cStringMensagem As String)
            Debug.Print cStringMensagem
End Sub

Private Sub dftFtpDinnamus_ArquivoEncontrado(clArquivos As Collection)
On Error GoTo skjdskdjk

For i = 1 To clArquivos.Count
      If Not logAtiv_BR.LogAtividades_Procurar(clArquivos(i)) Then
         With logAtiv_VO
           .cArquivo = clArquivos(i)
           .dDataIdentificacao = Date
           .cHoraIdentificacao = Time
         End With
         If Not logAtiv_BR.LogAtividades_Inserir(logAtiv_VO) Then
            MsgBox "Não foi possível registrar no log o arquivo " & clArquivos(i), vbInformation
            Exit Sub
         End If
         RaiseEvent ArquivoEncontradoMonitorFTP(logAtiv_VO)
      End If
      
Next

Exit Sub
skjdskdjk:
MsgBox Err.Description

End Sub

Public Function Monitor_Parar() As Boolean
On Error GoTo kdjskj

Monitor_Parar = dftFtpDinnamus.Parar_MonitordeArquivos

nStatusMonitor = nStatusParado
 
Exit Function
kdjskj:
MsgBox Err.Description
End Function

Private Sub Status_ServidorParado()
        nStatusMonitor = nStatusParado
End Sub

Function Monitor_ProcessarArquivoRecebido(ByRef lgArquivoProcessado As LogAtividades_vo) As Boolean
On Error GoTo kjkjfsk
Debug.Print "BAIXANDO... " & lgArquivoProcessado.cArquivo
If UCase(Dir(mtMonitor.cPastaLocalArmazenamento & lgArquivoProcessado.cArquivo)) <> UCase(lgArquivoProcessado.cArquivo) Then
   If Not Monitor_BaixarArquivo(lgArquivoProcessado.cArquivo) Then Exit Function
End If

Debug.Print "BAIXADO"

lgArquivoProcessado.dDataRecebido = Date

lgArquivoProcessado.cHoraRecebido = CStr(Time)

Debug.Print "DELETANDO... " & lgArquivoProcessado.cArquivo

If Not Monitor_DeletarArquivo(lgArquivoProcessado.cArquivo) Then Exit Function

Debug.Print "DELETADO"

If Not logAtiv_BR.LogAtividades_Atualizar(lgArquivoProcessado) Then Exit Function

Monitor_ProcessarArquivoRecebido = True
    
Exit Function
kjkjfsk:
MsgBox Err.Description

End Function

