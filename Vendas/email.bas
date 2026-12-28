Attribute VB_Name = "email"
Private email As New MailDinnamuS.smtp
Private Email_CFG As Boolean
Private Email_SMTP_Servidor As String
Private Email_SMTP_Porta As String
Private Email_SMTP_Usuario As String
Private Email_SMTP_Senha As String
Private Email_SMTP_Autenticar As Boolean
Private Email_SMTP_SSL As Boolean


Function Email_Enviar(cDestinatario As String, cAssunto As String, cMSG As String, clAnexos As Collection) As Boolean
On Error GoTo ksjdskjdk

    'If Not Email_CFG Then
    
    
    
    Email_SMTP_Servidor = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_Servidor").Value), "", Form1.lojaAtual.Recordset.Fields("SMTP_Servidor").Value)
    
    If Len(Trim(Email_SMTP_Servidor)) = 0 Then
        MsgBox "O servidor de email não foi configurado." & vbCrLf & vbCrLf & "Verificar o Cadastro de Lojas", vbExclamation
        Exit Function
    End If
    
    Email_SMTP_Usuario = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_UserName").Value), "", Form1.lojaAtual.Recordset.Fields("SMTP_UserName").Value)
    
    Email_SMTP_Senha = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_Password").Value), "", Form1.lojaAtual.Recordset.Fields("SMTP_Password").Value)
    
    Email_SMTP_Porta = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_Port").Value), "", Form1.lojaAtual.Recordset.Fields("SMTP_Port").Value)
    
    Email_SMTP_Autenticar = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_Autenticar").Value), False, Form1.lojaAtual.Recordset.Fields("SMTP_Autenticar").Value)
    
    Email_SMTP_SSL = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("SMTP_SSL").Value), False, Form1.lojaAtual.Recordset.Fields("SMTP_SSL").Value)
    
    If Not email.Configurar(Email_SMTP_Servidor, Email_SMTP_Porta, Email_SMTP_Autenticar, Email_SMTP_Usuario, Email_SMTP_Senha, Email_SMTP_SSL) Then
        Exit Function
    End If
'End If
    
Email_Enviar = email.Enviar(Email_SMTP_Usuario, cDestinatario, cAssunto, cMSG, clAnexos, False)
    


Exit Function
ksjdskjdk:
MsgBox Err.Description
End Function



