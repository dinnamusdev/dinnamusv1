Attribute VB_Name = "Module1"
Public SMTP_SemMensagemErro As Boolean
Public SMTP_SemInterface As Boolean
Public SMTP_MensagemErro As String
Public schema As String
Public iMsg As New CDO.Message
Public iConf As New CDO.Configuration


Public clArquivosAnexos As New Collection
Public bEnviar As Boolean


Function teste()
Dim eemail As New smtp

eemail.Configurar "smtp.ig.com.br", "465", True, "fernandozoe@ig.com.br", "dinnamus", True
Dim anexos As New Collection
anexos.Add "E:\DinnamuS\15150397524746000136550010000000101109901762.pdf"
anexos.Add "E:\DinnamuS\15150397524746000136550010000000141109901770-nfe.xml"
Debug.Print eemail.Enviar("fernandozoe@ig.com.br", "fernando_zoe@yahoo.com.br", "DinnamuS Componente(Email para o hotmail)", "DinnamuS Componente(Email para o hotmail)", anexos, False, False, False)

Debug.Print eemail.MensagemErro

eemail.Finalizar

End Function

Function TesteRec()

End Function




Public Function Enviar_Acao(cRemetente As String, cDestinatario As String, cAssunto As String, cMsg As String, Optional clAnexo As Collection) As Boolean
On Error GoTo kdjsdkjsk

 
With iMsg
    
    .From = cRemetente '"fernandozoe@ig.com.br"
    .To = cDestinatario       '"fernandozoe@ig.com.br"
    .Subject = cAssunto '"Mail from gmail"
    .HTMLBody = cMsg '"Test message using CDO in vb6 from Gmail smtp"
    
    .Attachments.DeleteAll
    If Not clAnexo Is Nothing Then
        For i = 1 To clAnexo.Count
             .AddAttachment (clAnexo(i))
        Next
    End If
    
    Set .Configuration = iConf

    .Send
    
End With

Enviar_Acao = True

bEnviar = True

Exit Function
kdjsdkjsk:
bEnviar = False
Dim cConf As String
For i = 0 To iConf.Fields.Count - 1
    If iConf.Fields(i).name <> "sendpassword" Then
        cConf = cConf & iConf.Fields(i).name & ":" & iConf.Fields(i).Value & vbCrLf
    End If
Next

If SMTP_SemMensagemErro Then
    SMTP_MensagemErro = Err.Description & "- Enviar_Acao(" & cConf & ")"
Else
    MsgBox Err.Description & "- Enviar_Acao(" & cConf & ")", vbExclamation
End If
End Function


Public Function ValidEMail(sEMail As String) As Boolean
On Error GoTo saskjskaj

Dim nCharacter As Integer
Dim Count As Integer
Dim sLetra As String
    'Verifica se o e-mail tem no MÍNIMO 5 caracteres (a@b.c)
    If Len(sEMail) < 5 Then
        'O e-mail é inválido, pois tem menos
        'de 5 caracteres
        ValidEMail = False
        Call MsgBox("O e-mail digitado tem menos de 5 caracteres!!!", vbCritical, "ATENÇÃO")
        Exit Function
    End If
    'Verificar a existencia de arrobas (@) no e-mail
    For nCharacter = 1 To Len(sEMail)
        If Mid(sEMail, nCharacter, 1) = "@" Then
            'OPA!!! Achou uma arroba!!!
            'Soma 1 ao contador
            Count = Count + 1
        End If
    Next
    'Verifica o número de arrobas.
    'TEM que ter """UMA""" arroba
    If Count <> 1 Then
        'O e-mail é inválido, pois tem 0 ou
        'mais de 1 arroba
        ValidEMail = False
        Call MsgBox("O nº de arrobas (@) do e-mail é inválido!!!", vbCritical, "ATENÇÃO")
        Exit Function
    Else
        'O e-mail tem 1 arroba.
        'Verificar a posição da arroba
        If InStr(sEMail, "@") = 1 Then
            'O e-mail é inválido, pois começa
            'com uma @
            ValidEMail = False
            Call MsgBox("O e-mail foi iniciado com uma arroba (@)!!!", vbCritical, "ATENÇÃO")
            Exit Function
        ElseIf InStr(sEMail, "@") = Len(sEMail) Then
            'O e-mail é inválido, pois termina
            'com uma @
            ValidEMail = False
            Call MsgBox("O e-mail termina com uma arroba (@)!!!", vbCritical, "ATENÇÃO")
            Exit Function
        End If
    End If
    nCharacter = 0
    Count = 0
    'Verificar a existencia de pontos (.) no e-mail
    For nCharacter = 1 To Len(sEMail)
        If Mid(sEMail, nCharacter, 1) = "." Then
            'OPA!!! Achou um ponto!!!
            'Soma 1 ao contador
            Count = Count + 1
        End If
    Next
    'Verifica o número de pontos.
    'TEM que ter PELO MENOS UM ponto.
    If Count < 1 Then
        'O e-mail é inválido, pois não tem pontos.
        ValidEMail = False
        Call MsgBox("O e-mail é inválido, pois não contém pontos (.)!!!", vbCritical, "ATENÇÃO")
        Exit Function
    Else
        'O e-mail tem pelo menos 1 ponto.
        'Verificar a posição do ponto:
        If InStr(sEMail, ".") = 1 Then
            'O e-mail é inválido, pois começa
            'com um ponto
            ValidEMail = False
            Call MsgBox("O e-mail foi iniciado com um ponto (.)!!!", vbCritical, "ATENÇÃO")
            Exit Function
        ElseIf InStr(sEMail, ".") = Len(sEMail) Then
            'O e-mail é inválido, pois termina
            'com um ponto.
            ValidEMail = False
            Call MsgBox("O e-mail termina com um ponto (.)!!!", vbCritical, "ATENÇÃO")
            Exit Function
        ElseIf InStr(InStr(sEMail, "@"), sEMail, ".") = 0 Then
            'O e-mail é inválido, pois termina
            'com um ponto.
            ValidEMail = False
            Call MsgBox("O e-mail não tem nenhum ponto (.) após a arroba (@)!!!", vbCritical, "ATENÇÃO")
            Exit Function
        End If
    End If
    nCharacter = 0
    Count = 0
    'Verifica se o e-mail não tem pontos
    'consecutivos (..) após a arroba (@).
    If InStr(sEMail, "..") > InStr(sEMail, "@") Then
        'O e-mail é inválido, tem pontos
        'consecutivos após o @.
        ValidEMail = False
        Call MsgBox("O e-mail contém pontos consecutivos (..) após o arroba (@)!!!", vbCritical, "ATENÇÃO")
        Exit Function
    End If
    'Verifica se o e-mail tem caracteres
    'inválidos
    For nCharacter = 1 To Len(sEMail)
        sLetra = Mid$(sEMail, nCharacter, 1)
        If Not (LCase(sLetra) Like "[a-z]" Or sLetra = "@" Or sLetra = "." Or sLetra = "-" Or sLetra = "_" Or IsNumeric(sLetra)) Then
            'O e-mail é inválido, pois tem
            'caracteres inválidos
            ValidEMail = False
            Call MsgBox("Foi digitado um caracter inválido no e-mail!!!", vbCritical, "ATENÇÃO")
            Exit Function
        End If
    Next
    nCharacter = 0
    'Bem, se a verificação chegou até aqui
    'é porque o e-mail é válido, então...
    ValidEMail = True
Exit Function
saskjskaj:
MsgBox Err.Description & " - ValidEMail"
End Function
 


Function Finalizar_Acao() As Boolean
On Error GoTo kdjsdkjsk

Set iMsg = Nothing
Set iConf = Nothing
Set Flds = Nothing

Finalizar_Acao = True


Exit Function
kdjsdkjsk:
MsgBox Err.Description


End Function

