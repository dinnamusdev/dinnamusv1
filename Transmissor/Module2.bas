Attribute VB_Name = "FuncoesDiversas"
Public Function SetarDataSourceCampos(frm_me As Form, rstTMp As ADODB.Recordset, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
    If TypeOf controle Is TextBox Then
        If controle.Name Like "txt*" Then
           'Debug.Print controle.Name
           Set controle.DataSource = rstTMp
        End If
    'ElseIf TypeOf controle Is DTPicker Then
     '      If controle.Name Like "dt*" Then
            'Debug.Print controle.Name
             
             'Set controle.DataSource = rstTmp
      '     End If
    'ElseIf TypeOf controle Is MaskEdBox Then
    '        If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
    '            Set controle.DataSource = rstTmp
    '        End If
    'ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
    '       If controle.Name Like "cb*" Then
    '          Set controle.DataSource = rstTmp
    '       End If
    ElseIf TypeOf controle Is CheckBox Then
           If controle.Name Like "chk*" Then
              Set controle.DataSource = rstTMp
           End If
    ElseIf TypeOf controle Is Image Then
           If controle.Name Like "img*" Then
              Set controle.DataSource = rstTMp
           End If
    End If
    End If
Next

SetarDataSourceCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function






Public Function AtualizarCampos(frm_me As Form, rstTMp As ADODB.Recordset, cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
        If TypeOf controle Is TextBox Then
            If controle.Name Like "txt*" Then
               If Len(Trim(controle.DataField)) > 0 Then
                  rstTMp.Fields(controle.DataField).Value = controle.Text
               End If
            End If
        'ElseIf TypeOf controle Is MaskEdBox Then
        '        If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
        '            If Len(Trim(controle.DataField)) > 0 Then
        '                rstTmp.Fields(controle.DataField).Value = controle
        '            End If
        '        End If
        'ElseIf TypeOf controle Is DataCombo Then
        '       If controle.Name Like "cb*" Then
        '          If Len(Trim(controle.DataField)) > 0 And Len(controle.BoundText) > 0 Then
        '             rstTmp.Fields(controle.DataField).Value = controle.BoundText
        '          End If
        '       End If
        ElseIf TypeOf controle Is ComboBox Then
               If controle.Name Like "cb*" Then
                  If Len(Trim(controle.DataField)) > 0 Then
                     rstTMp.Fields(controle.DataField).Value = controle
                  End If
               End If
        ElseIf TypeOf controle Is Image Then
               If controle.Name Like "img*" Then
                  'Set controle.DataSource = rstTmp
               End If
        ElseIf TypeOf controle Is CheckBox Then
               If controle.Name Like "chk*" Then
                  rstTMp.Fields(controle.DataField).Value = controle.Value
               End If
               
        End If
        
    End If
Next

AtualizarCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description
Resume Next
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


Function Base64Encode(inData)
  'rfc1521
  '2001 Antonin Foller, PSTRUH Software, http://pstruh.cz
  Const Base64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
  Dim cOut, sOut, i
  
  'For each group of 3 bytes
  For i = 1 To Len(inData) Step 3
    Dim nGroup, pOut, sGroup
    
    'Create one long from this 3 bytes.
    nGroup = &H10000 * Asc(Mid(inData, i, 1)) + _
      &H100 * MyASC(Mid(inData, i + 1, 1)) + MyASC(Mid(inData, i + 2, 1))
    
    'Oct splits the long to 8 groups with 3 bits
    nGroup = Oct(nGroup)
    
    'Add leading zeros
    nGroup = String(8 - Len(nGroup), "0") & nGroup
    
    'Convert to base64
    pOut = Mid(Base64, CLng("&o" & Mid(nGroup, 1, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 3, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 5, 2)) + 1, 1) + _
      Mid(Base64, CLng("&o" & Mid(nGroup, 7, 2)) + 1, 1)
    
    'Add the part to output string
    sOut = sOut + pOut
    
    'Add a new line for each 76 chars in dest (76*3/4 = 57)
    If (i + 2) Mod 57 = 0 Then sOut = sOut + vbCrLf
  Next
  Select Case Len(inData) Mod 3
    Case 1: '8 bit final
      sOut = Left(sOut, Len(sOut) - 2) + "=="
    Case 2: '16 bit final
      sOut = Left(sOut, Len(sOut) - 1) + "="
  End Select
  Base64Encode = sOut
End Function

Function MyASC(OneChar)
  If OneChar = "" Then MyASC = 0 Else MyASC = Asc(OneChar)
End Function

Function Base64Decode(ByVal base64String)
On Error GoTo Erro
  'rfc1521
  '1999 Antonin Foller, PSTRUH Software, http://pstruh.cz
  DoEvents
  Const Base64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
  Dim dataLength, sOut, groupBegin
  
  'remove white spaces, if any
  base64String = Replace(base64String, vbCrLf, "")
  base64String = Replace(base64String, vbCr, "")
  base64String = Replace(base64String, vbLf, "")
  base64String = Replace(base64String, vbTab, "")
  base64String = Replace(base64String, " ", "")
  
  'The source must consists from groups with len of 4 chars
  dataLength = Len(base64String)
  If dataLength Mod 4 <> 0 Then
   ' Err.Raise 1, "Base64Decode", "Bad Base64 string."
    Base64Decode = Null
    Exit Function
  End If

  
  ' Now decode each group:
  For groupBegin = 1 To dataLength Step 4
    Dim numDataBytes, CharCounter, thisChar, thisData, nGroup, pOut
    ' Each data group encodes up To 3 actual bytes.
    numDataBytes = 3
    nGroup = 0

    For CharCounter = 0 To 3
      ' Convert each character into 6 bits of data, And add it To
      ' an integer For temporary storage.  If a character is a '=', there
      ' is one fewer data byte.  (There can only be a maximum of 2 '=' In
      ' the whole string.)

      thisChar = Mid(base64String, groupBegin + CharCounter, 1)
      If thisChar = "=" Then
        numDataBytes = numDataBytes - 1
        thisData = 0
      Else
        thisData = InStr(Base64, thisChar) - 1
      End If
      If thisData = -1 Then
        Err.Raise 2, "Base64Decode", "Bad character In Base64 string."
        Exit Function
      End If

      nGroup = 64 * nGroup + thisData
    Next
    
    'Hex splits the long to 6 groups with 4 bits
    nGroup = Hex(nGroup)
    
    'Add leading zeros
    nGroup = String(6 - Len(nGroup), "0") & nGroup
    
    'Convert the 3 byte hex integer (6 chars) to 3 characters
    pOut = Chr(CByte("&H" & Mid(nGroup, 1, 2))) + _
      Chr(CByte("&H" & Mid(nGroup, 3, 2))) + _
      Chr(CByte("&H" & Mid(nGroup, 5, 2)))
    
    'add numDataBytes characters to out string
    sOut = sOut & Left(pOut, numDataBytes)
  Next

  Base64Decode = sOut

Exit Function
Erro:
MsgBox "Ocorreu um erro durante a ativação. Entre em contato com DTI Informatica", vbInformation
Resume Next
End Function


Function BlobToFile(fld As ADODB.Field, filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskj
    Dim fnum As Integer, bytesLeft As Long, Bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    If (fld.Attributes And adFldLong) = 0 Then
        Err.Raise 1001, , "Field doesn't support the GetChunk method."
    End If
    ' Open the file;, delete it firstoverwrite it if necessary.' Delete the
    ' file if it exists already, then create a new one.
    If Dir$(filename) <> "" Then Kill filename
    
    fnum = FreeFile
    Open filename For Binary As fnum
    ' Read the field's contents, and write it the data to the file.
    bytesLeft = fld.ActualSize
    
    Do While bytesLeft
        Bytes = bytesLeft
        If Bytes > ChunkSize Then Bytes = ChunkSize
        tmp = fld.GetChunk(Bytes)
        Put #fnum, , tmp
        bytesLeft = bytesLeft - Bytes
    Loop
    
    Close #fnum
    
    BlobToFile = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function


Sub FileToBlob(fld As ADODB.Field, filename As String, _
    Optional ChunkSize As Long = 8192)
    On Error GoTo skjdskjdk
    
    Dim fnum As Integer, bytesLeft As Long, Bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    If (fld.Attributes And adFldLong) = 0 Then
        Err.Raise 1001, , "Field doesn't support the GetChunk method."
    End If
    ' Open the file; raise an error if the file doesn't exist.
    If Dir$(filename) = "" Then Err.Raise 53, , "File not found"
    
    fnum = FreeFile
    Open filename For Binary As fnum
    ' Read the file in chunks, and append data to the field.
    bytesLeft = LOF(fnum)
    Do While bytesLeft
        Bytes = bytesLeft
        If Bytes > ChunkSize Then Bytes = ChunkSize
        ReDim tmp(1 To Bytes) As Byte
        Get #1, , tmp
        fld.AppendChunk tmp
        bytesLeft = bytesLeft - Bytes
    Loop
    
    Close #fnum
Exit Sub
skjdskjdk:
MsgBox Err.Description
End Sub


