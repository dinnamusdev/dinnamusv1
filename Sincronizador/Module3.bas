Attribute VB_Name = "Module3"
'Private fsoArquivo As New Scripting.FileSystemObject
Private fFile As New FileSystemObject

Function GravaArquivoComConteudo(cNomeArquivo As String, cConteudo As String) As Boolean
On Error GoTo sdkjskdjk


nHdlArquivo = FreeFile

cNomeArquivo = Replace(cNomeArquivo, "\\", "\")

Open cNomeArquivo For Binary As #nHdlArquivo
Put #nHdlArquivo, , cConteudo
Close #nHdlArquivo

GravaArquivoComConteudo = True


Exit Function
sdkjskdjk:
Close #nHdlArquivo
MsgBox Err.Description
GravaArquivo = False

End Function


Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form) As String
On Error GoTo SDKJDFKJ

    nArquivoLivre = FreeFile
    
    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Open cNomeDoArquivo For Binary Shared As #nArquivoLivre
     
    cLetra = " "
    nTamanhoArquivo = FileLen(cNomeDoArquivo)
    nTotalLido = 0
    aNomeArquivoSemCaminho = Split(cNomeDoArquivo, "\")
    While Not EOF(nArquivoLivre)
            DoEvents
            
            Line Input #nArquivoLivre, cLetra
            If Not EOF(nArquivoLivre) Then
                nTotalLido = nTotalLido + Len(cLetra)
                If Not frmForm Is Nothing Then
                  frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
                End If
                cConteudoDoArquivo = cConteudoDoArquivo & cLetra & Chr(10) & Chr(13)
            End If
            
    Wend
    If Not frmForm Is Nothing Then
       frmForm.status_leitura = ""
    End If
    Close #nArquivoLivre
     
    LerArquivo = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
If Err.Number = 62 Then Resume Next
LerArquivo = Err.Number
 
End Function
Function CollectionSort(ByRef oCollection As Collection, Optional bSortAscending As Boolean = True) As Long
    Dim lSort1 As Long, lSort2 As Long
    Dim vTempItem1 As Variant, vTempItem2 As Variant, bSwap As Boolean
    
    On Error GoTo ErrFailed
    For lSort1 = 1 To oCollection.Count - 1
        For lSort2 = lSort1 + 1 To oCollection.Count
            If bSortAscending Then
                If oCollection(lSort1) > oCollection(lSort2) Then
                    bSwap = True
                Else
                    bSwap = False
                End If
            Else
                If oCollection(lSort1) < oCollection(lSort2) Then
                    bSwap = True
                Else
                    bSwap = False
                End If
            End If
            If bSwap Then
                'Store the items
                If VarType(oCollection(lSort1)) = vbObject Then
                    Set vTempItem1 = oCollection(lSort1)
                Else
                    vTempItem1 = oCollection(lSort1)
                End If
                
                If VarType(oCollection(lSort2)) = vbObject Then
                    Set vTempItem2 = oCollection(lSort2)
                Else
                    vTempItem2 = oCollection(lSort2)
                End If
                
                'Swap the items over
                oCollection.Add vTempItem1, , lSort2
                oCollection.Add vTempItem2, , lSort1
                'Delete the original items
                oCollection.Remove lSort1 + 1
                oCollection.Remove lSort2 + 1
            End If
        Next
    Next
    Exit Function

ErrFailed:
    Debug.Print "Error with CollectionSort: " & Err.Description
    CollectionSort = Err.Number
    On Error GoTo 0
End Function

Function MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String

cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To rstOrigemDosDados.fields.Count - 1
     
     If TrataExcessaoCampo(rstOrigemDosDados.fields(i), cNomeTabelaInsert) Then
           cStringInsert2 = cStringInsert2 & rstOrigemDosDados.fields(i).name
           
           If rstOrigemDosDados.fields(i).Type = adVarChar Or _
              rstOrigemDosDados.fields(i).Type = adChar Or _
              rstOrigemDosDados.fields(i).Type = adVarWChar Or _
              rstOrigemDosDados.fields(i).Type = adDate Or _
              rstOrigemDosDados.fields(i).Type = adDBDate Or _
              rstOrigemDosDados.fields(i).Type = adDBTime Or _
              rstOrigemDosDados.fields(i).Type = adLongVarChar Or _
              rstOrigemDosDados.fields(i).Type = adDBTime Or _
              rstOrigemDosDados.fields(i).Type = 135 Then  '135 data
              If rstOrigemDosDados.fields(i).Type = 135 Then
                 If Len(Trim(rstOrigemDosDados.fields(i).Value)) <= 10 Then
                    If InStr(rstOrigemDosDados.fields(i).Value, ":") > 0 Then
                       cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "hh:mm:ss") & "'"
                    Else
                       cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "mm/dd/yy") & "'"
                    End If
                 Else
                    cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "mm/dd/yyyy hh:mm:ss") & "'"
                 End If
              Else
                 If Not IsNull(rstOrigemDosDados.fields(i).Value) Then
                    cCampo = "'" & Replace(rstOrigemDosDados.fields(i).Value, "'", "") & "'"
                 Else
                    cCampo = "'" & rstOrigemDosDados.fields(i).Value & "'"
                 End If
              End If
           Else
             ' If UCase(rstOrigemDosDados.Fields(i).Name) = "LOJA" Or UCase(rstOrigemDosDados.Fields(i).Name) = "CODIGOLOJA" Then
              '   cCampo = nLojaRecepcao
             ' Else
                 If IsNull(rstOrigemDosDados.fields(i).Value) Then
                    cCampo = "Null"
                 Else
                    If rstOrigemDosDados.fields(i).Type = adBoolean Then
                       cCampo = IIf(rstOrigemDosDados.fields(i).Value = True, 1, 0)
                    Else
                       If rstOrigemDosDados.fields(i).Type = adCurrency Or rstOrigemDosDados.fields(i).Type = adDouble Or rstOrigemDosDados.fields(i).Type = adDecimal Then  'troca a (,) pelo (.)
                          cCampo = Replace(rstOrigemDosDados.fields(i).Value, ",", ".")
                       Else
                          cCampo = rstOrigemDosDados.fields(i).Value
                       End If
                    End If
                 End If
              'End If
           End If
           
           cStringInsert3 = cStringInsert3 & cCampo
           If i < rstOrigemDosDados.fields.Count - 1 Then ' colocar o separadores
               cStringInsert2 = cStringInsert2 & ","
               cStringInsert3 = cStringInsert3 & ","
           End If
     End If
                     
           

Next

If Right(Trim(cStringInsert2), 1) = "," Then
  cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
End If
If Right(Trim(cStringInsert3), 1) = "," Then
  cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
End If

MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

Exit Function

dsdskds:
MsgBox Err.Description & " - MontaStringInsert"


End Function
Function MontaStringUpdate(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, Optional cNomeChaveUnica As String, Optional nValorChaveUnica As Double) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim cCampo As String

'If cNomeTabelaInsert = "Filial" Then MsgBox "pare"

For i = 0 To rstOrigemDosDados.fields.Count - 1
   If TrataExcessaoCampo(rstOrigemDosDados.fields(i), cNomeTabelaInsert) And rstOrigemDosDados.fields(i).name <> cNomeChaveUnica Then
        cStringInsert2 = rstOrigemDosDados.fields(i).name
        If rstOrigemDosDados.fields(i).Properties(5).Value = True Then  ' Campo auto-incrementavel
            
           cNomeChaveUnica = rstOrigemDosDados.fields(i).name
           nValorChaveUnica = rstOrigemDosDados.fields(i).Value
        Else
          'If UCase(rstOrigemDosDados.Fields(i).Name) <> "LOJA" And UCase(rstOrigemDosDados.Fields(i).Name) <> "CODIGOLOJA" And UCase(rstOrigemDosDados.Fields(i).Name) <> "CODIGOFILIAL" Then
               If rstOrigemDosDados.fields(i).Type = adVarChar Or _
                  rstOrigemDosDados.fields(i).Type = adChar Or _
                  rstOrigemDosDados.fields(i).Type = adVarWChar Or _
                  rstOrigemDosDados.fields(i).Type = adDate Or _
                  rstOrigemDosDados.fields(i).Type = adDBDate Or _
                  rstOrigemDosDados.fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.fields(i).Type = adLongVarChar Or _
                  rstOrigemDosDados.fields(i).Type = adDouble Or _
                  rstOrigemDosDados.fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.fields(i).Type = 135 Then  '135 data
                  If rstOrigemDosDados.fields(i).Type = 135 Then
                     If Len(Trim(rstOrigemDosDados.fields(i).Value)) <= 10 Then
                        If InStr(rstOrigemDosDados.fields(i).Value, ":") > 0 Then
                            cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "hh:mm:ss") & "'"
                        Else
                            cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "mm/dd/yy") & "'"
                        End If
                     Else
                        cCampo = "'" & Format(rstOrigemDosDados.fields(i).Value, "mm/dd/yyyy hh:mm:ss") & "'"
                     End If
                  Else
                     If Not IsNull(rstOrigemDosDados.fields(i).Value) Then
                        cCampo = "'" & Replace(rstOrigemDosDados.fields(i).Value, "'", "") & "'"
                     Else
                        cCampo = "'" & rstOrigemDosDados.fields(i).Value & "'"
                     End If
                  End If
               Else
                 
                       If IsNull(rstOrigemDosDados.fields(i).Value) Then
                          cCampo = "Null"
                       Else
                          If rstOrigemDosDados.fields(i).Type = adBoolean Then
                             cCampo = IIf(rstOrigemDosDados.fields(i).Value = True, 1, 0)
                          ElseIf rstOrigemDosDados.fields(i).Type = adCurrency Or rstOrigemDosDados.fields(i).Type = adDouble Then
                                cCampo = Replace(rstOrigemDosDados.fields(i).Value, ",", ".")
                          Else
                              cCampo = rstOrigemDosDados.fields(i).Value
                          End If
                       End If
                
               End If
                           
               'cStringInsert3 = cStringInsert3 & cCampo
                cStringInsert1 = cStringInsert1 & cStringInsert2 & "=" & cCampo & IIf(i <> rstOrigemDosDados.fields.Count - 1, ",", "") ' colocar o separadores
         'End If
       End If
   End If
           

Next

If Right(Trim(cStringInsert1), 1) = "," Then
  cStringInsert1 = Left(cStringInsert1, Len(cStringInsert1) - 1)
End If


MontaStringUpdate = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "=" & nValorChaveUnica

Exit Function

dsdskds:
MsgBox Err.Description & " - MontaStringUpdate"
 

End Function




Function TrataExcessaoCampo(fldCampo As ADODB.Field, cNomeTabelaCampo As String) As Boolean
On Error GoTo sdhsj


If fldCampo.Type = adGUID Or _
   fldCampo.Type = 205 Or _
   UCase(fldCampo.Properties(1).Value) <> UCase(cNomeTabelaCampo) Then
   TrataExcessaoCampo = False
   Exit Function
End If
   

 

TrataExcessaoCampo = True
Exit Function
sdhsj:
MsgBox Err.Description

End Function

Function Arquivo_Criar(cNomeArquivo As String) As Integer
On Error GoTo sdkjskdjk

Dim nHdlArquivo As Integer
nHdlArquivo = FreeFile

cNomeArquivo = Replace(cNomeArquivo, "\\", "\")

Open cNomeArquivo For Binary Shared As #nHdlArquivo

Arquivo_Criar = nHdlArquivo

Exit Function
sdkjskdjk:
Close #nHdlArquivo
MsgBox Err.Description


End Function


Function Arquivo_GravarLinha(nHdlArquivo As Integer, cInfo As String) As Boolean
On Error GoTo sdkjskdjk

Put #nHdlArquivo, , cInfo

Arquivo_GravarLinha = True

Exit Function
sdkjskdjk:
MsgBox Err.Description


End Function


Function Arquivo_Fechar(nHdlArquivo As Integer) As Boolean
On Error GoTo sdkjskdjk

Close #nHdlArquivo

Arquivo_Fechar = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function

Public Function FileToBlob(fld As ADODB.Field, filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskjk
    Dim fnum As Integer, bytesLeft As Long, bytes As Long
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
        bytes = bytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        ReDim tmp(1 To bytes) As Byte
        Get #fnum, , tmp
        fld.AppendChunk tmp
        bytesLeft = bytesLeft - bytes
    Loop
    
    Close #fnum
    
    FileToBlob = True
    
Exit Function
skdjskjk:
MsgBox Err.Description

End Function
Function BlobToFile(fld As ADODB.Field, filename As String, Optional ChunkSize As Long = 8192) As Boolean
On Error GoTo skdjskj
    Dim fnum As Integer, bytesLeft As Long, bytes As Long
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
        bytes = bytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        tmp = fld.GetChunk(bytes)
        Put #fnum, , tmp
        bytesLeft = bytesLeft - bytes
    Loop
    
    Close #fnum
    
    BlobToFile = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function


Public Function LerArquivo2(cNomeArquivo As String, Optional frmForm As Form) As String
On Error GoTo kdjsjdk
'Dim aNomeArquivoSemCaminho As Variant
Dim cConteudoArquivo As String
'Dim nTamanhoArquivo  As Long
Dim ObjFSO As New FileSystemObject
Dim FsoLinha As TextStream
'Dim nlinha As Long
'Dim nTotalLido As Long

'nTotalLido = 0
'aNomeArquivoSemCaminho = Split(cNomeArquivo, "\")

Set FsoLinha = ObjFSO.OpenTextFile(cNomeArquivo, ForReading, False, TristateUseDefault)

'nTamanhoArquivo = FileLen(cNomeArquivo)

LerArquivo2 = FsoLinha.ReadAll

'Exit Function
'While Not FsoLinha.AtEndOfStream
'      linha = FsoLinha.ReadLine
'      nTotalLido = nTotalLido + Len(linha)
'      'cConteudoArquivo = cConteudoArquivo & linha & vbCrLf
'      DoEvents
'      If Not frmForm Is Nothing Then
'          frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
'      End If
'      nlinha = 1 + nlinha
'Wend'


        
Exit Function
kdjsjdk:
MsgBox Err.Description
End Function


