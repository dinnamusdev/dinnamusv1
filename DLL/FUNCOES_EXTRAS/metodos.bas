Attribute VB_Name = "metodos"
Public bBuscaInicial As Boolean

Public Function BR_IdentificarUsuario(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj



Set BR_IdentificarUsuario = IdentificarUsuario_SQL(uUsuario)



Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function

Private Function IdentificarUsuario_SQL(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("select codigo,nome from usuario where sigla='" & uUsuario.sigla & "' " & IIf(Len(Trim(uUsuario.senha)) > 0, " and senha='" & uUsuario.senha & "'", ""))

With rstTmp
     If .RecordCount = 1 Then
        uUsuario.Codigo = !Codigo
        uUsuario.Nome = !Nome
     Else
        uUsuario.Codigo = 0
     End If
End With

Set IdentificarUsuario_SQL = uUsuario

Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function

Public Function BR_IdentificarVendedor(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj



Set BR_IdentificarVendedor = IdentificarVendedor_SQL(uUsuario)



Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function

Private Function IdentificarVendedor_SQL(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("select codigo,nome from vendedor where codigo=" & uUsuario.Codigo & IIf(Len(Trim(uUsuario.senha)) > 0, " and senha='" & uUsuario.senha & "'", ""))

With rstTmp
     If .RecordCount = 1 Then
        uUsuario.Codigo = !Codigo
        uUsuario.Nome = !Nome
     Else
        uUsuario.Codigo = 0
     End If
End With

Set IdentificarVendedor_SQL = uUsuario

Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function


Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
        cRetorno = cRetorno & cLetra
        Next
        Repli = cRetorno
End Function

Function BlobToFile(fld As ADODB.Field, filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskj
    Dim fnum As Integer, bytesLeft As Long, Bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    ''If (fld.Attributes And adFlddouble) = 0 Then
    '    Err.Raise 1001, , "Field doesn't support the GetChunk method."
    'End If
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
    'If (fld.Attributes And adFlddouble) = 0 Then
    '    Err.Raise 1001, , "Field doesn't support the GetChunk method."
    'End If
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


