VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "smtp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True


Function Configurar(SMTP_Serv As String, SMTP_Port As String, SMTP_Autenticar As Boolean, SMTP_UserName As String, SMTP_Password As String, SMTP_SSL As Boolean) As Boolean
On Error GoTo kdjsdkjsk

Set Flds = iConf.Fields

' send one copy with Google SMTP server (with autentication)
schema = "http://schemas.microsoft.com/cdo/configuration/"
Flds.Item(schema & "sendusing") = 2
Flds.Item(schema & "smtpserver") = SMTP_Serv ' "smtp.ig.com.br"
Flds.Item(schema & "smtpserverport") = SMTP_Port  '465
Flds.Item(schema & "smtpauthenticate") = IIf(SMTP_Autenticar, 1, 0) ' 1
Flds.Item(schema & "sendusername") = SMTP_UserName  '"fernandozoe@ig.com.br"
Flds.Item(schema & "sendpassword") = SMTP_Password   '"dinnamus"
Flds.Item(schema & "smtpusessl") = IIf(SMTP_SSL, 1, 0) '1
Flds.Item(schema & "smtpconnectiontimeout") = 30
Flds.Update



Configurar = True

Exit Function
kdjsdkjsk:
MsgBox Err.Description

End Function
Function Finalizar() As Boolean

Finalizar = Finalizar_Acao()

End Function
Public Function Enviar(cRemetente As String, cDestinatario As String, cAssunto As String, cMsg As String, Optional clAnexo As Collection, Optional bEnvioAutomatico As Boolean, Optional bSemMensagemErro As Boolean, Optional bSemInterface As Boolean) As Boolean
On Error GoTo kdjsdkjsk
bEnviar = False

SMTP_MensagemErro = ""

SMTP_SemInterface = bSemInterface
    
SMTP_SemMensagemErro = bSemMensagemErro

With frmEnviarEmail
    .txtDE = cRemetente
    .txtPara = cDestinatario
    .txtAssunto = cAssunto
    .txtMensagem = cMsg
    frmEnviarEmail.bEnvioAutomatico = bEnvioAutomatico
    frmEnviarEmail.lsAnexos.Clear
    
    If Not clAnexo Is Nothing Then
       For i = 1 To clAnexo.Count
          'MsgBox clAnexo(i)
          frmEnviarEmail.lsAnexos.AddItem clAnexo(i)
       Next
    End If

    .Show 1
    
End With

Enviar = bEnviar

Finalizar_Acao

Exit Function
kdjsdkjsk:
MsgBox Err.Description

End Function

Public Function MensagemErro() As String
       MensagemErro = SMTP_MensagemErro
End Function



