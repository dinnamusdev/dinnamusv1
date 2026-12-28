Attribute VB_Name = "modulo_gerarpacote"

Function GerarPacoteAtualizacao(CodigoAtualizacao As Long, LocalPacote As String) As String
On Error GoTo sdksjdkj
Dim cRetorno As String
Dim LocalFinalPacote As String

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Atualizacao_Listar(CodigoAtualizacao)

Dim cNomeAtualizacao As String

cNomeAtualizacao = rstTmp.Fields("nome")

LocalFinalPacote = LocalPacote & "\" & cNomeAtualizacao

If Trim(Dir(LocalFinalPacote, vbDirectory)) = "" Then
   MkDir LocalFinalPacote
End If

If Not GerarPacoteAtualizacao_GerarDocumentacao(CodigoAtualizacao, LocalFinalPacote) Then Exit Function

If Not GerarPacoteAtualizacao_GerarArquivoINI(CodigoAtualizacao, LocalFinalPacote) Then Exit Function

If Not GerarPacoteAtualizacao_GerarArquivoOBG(LocalFinalPacote) Then Exit Function

If Not GerarPacoteAtualizacao_GerarArquivos(CodigoAtualizacao, LocalFinalPacote) Then Exit Function

If Not GerarPacoteAtualizacao_GerarArquivos_OBG(LocalFinalPacote) Then Exit Function

FileCopy CurDir & "\dinnamusupdate1.exe", LocalFinalPacote & "\DinnamuSUpdate.exe"

GerarPacoteAtualizacao = LocalFinalPacote

Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao"
End Function


Function GerarPacoteAtualizacao_GerarDocumentacao(CodigoAtualizacao As Long, LocalPacote As String) As Boolean
On Error GoTo sdksjdkj
Dim bRetorno As Boolean

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Atualizacao_Listar(CodigoAtualizacao)


bRetorno = BlobToFile(rstTmp.Fields("descritivo"), LocalPacote & "\blv.txt")


GerarPacoteAtualizacao_GerarDocumentacao = bRetorno

Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao_GerarDocumentacao"
End Function


Function GerarPacoteAtualizacao_GerarArquivoINI(CodigoAtualizacao As Long, LocalPacote As String) As Boolean
On Error GoTo sdksjdkj
Dim bRetorno As Boolean
Dim cNomeArquivoIni As String
Dim ConteudoArquivoIni As String
Dim rstTmpAtualizacao As New ADODB.Recordset
Dim rstTmpAtualizacao_Pastas As New ADODB.Recordset
Dim rstTmpAtualizacao_Arq As New ADODB.Recordset
cNomeArquivoIni = LocalPacote & "\ATUALIZACAO.INI"
Dim TotalLinhas As Integer
If Trim(Dir(cNomeArquivoIni, vbArchive)) <> "" Then
   Kill cNomeArquivoIni
End If
   

Set rstTmpAtualizacao = Atualizacao_Listar(CodigoAtualizacao)

Set rstTmpAtualizacao_Pastas = Atualizacoes_Pasta_Listar(CodigoAtualizacao, 0)

Set rstTmpAtualizacao_Arq = Atualizacoes_Arquivo_Listar(CodigoAtualizacao, "")


ConteudoArquivoIni = "ID |=| " & rstTmpAtualizacao.Fields("nome").Value & vbCrLf
ConteudoArquivoIni = ConteudoArquivoIni & "VERSAO |=| " & rstTmpAtualizacao.Fields("versao").Value & vbCrLf

TotalLinhas = TotalLinhas + 2

While Not rstTmpAtualizacao_Pastas.EOF
        TotalLinhas = TotalLinhas + 1
        ConteudoArquivoIni = ConteudoArquivoIni & "P |=| " & Replace(rstTmpAtualizacao_Pastas.Fields("raiz").Value & "\" & rstTmpAtualizacao_Pastas.Fields("pasta").Value, "\\", "\") & vbCrLf
        
        rstTmpAtualizacao_Pastas.MoveNext
Wend
Dim cNomeArquivo As String
While Not rstTmpAtualizacao_Arq.EOF
        TotalLinhas = TotalLinhas + 1
         cNomeArquivo = Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3)
        ConteudoArquivoIni = ConteudoArquivoIni & "A |=| " & cNomeArquivo & " |=| " & rstTmpAtualizacao_Arq.Fields("crc").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("proc_atualizar").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("proc_atualizar_pasta").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("acao_pos_proc").Value & " |=| " & IIf(rstTmpAtualizacao_Arq.Fields("servidor").Value, "", "!") & "SERVIDOR" & " |=| " & IIf(rstTmpAtualizacao_Arq.Fields("ESTACAO").Value, "", "!") & "ESTACAO" & vbCrLf
        
        rstTmpAtualizacao_Arq.MoveNext
Wend

ConteudoArquivoIni = ConteudoArquivoIni & "TOTAL |=| " & TotalLinhas + 1

Dim streamArquivoINI As TextStream

Set streamArquivoINI = AbrirArquivo_FSO(cNomeArquivoIni)
streamArquivoINI.Write ConteudoArquivoIni
streamArquivoINI.Close


GerarPacoteAtualizacao_GerarArquivoINI = True

Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao_GerarArquivoINI"
End Function
Function GerarPacoteAtualizacao_GerarArquivoOBG(LocalPacote As String) As Boolean
On Error GoTo sdksjdkj
Dim bRetorno As Boolean
Dim cNomeArquivoIni As String
Dim ConteudoArquivoIni As String
Dim rstTmpAtualizacao As New ADODB.Recordset
Dim rstTmpAtualizacao_Pastas As New ADODB.Recordset
Dim rstTmpAtualizacao_Arq As New ADODB.Recordset
cNomeArquivoIni = LocalPacote & "\OBRIGATORIO.INI"
Dim TotalLinhas As Integer
If Trim(Dir(cNomeArquivoIni, vbArchive)) <> "" Then
   Kill cNomeArquivoIni
End If
   

'Set rstTmpAtualizacao = Atualizacao_Listar(CodigoAtualizacao)

Set rstTmpAtualizacao_Pastas = CFG_Pasta_Listar(0)

Set rstTmpAtualizacao_Arq = CFG_Arquivo_Listar(0)


'ConteudoArquivoIni = "ID |=| " & rstTmpAtualizacao.Fields("nome").Value & vbCrLf
'ConteudoArquivoIni = ConteudoArquivoIni & "VERSAO |=| " & rstTmpAtualizacao.Fields("versao").Value & vbCrLf

'TotalLinhas = TotalLinhas + 2

While Not rstTmpAtualizacao_Pastas.EOF
        TotalLinhas = TotalLinhas + 1
        ConteudoArquivoIni = ConteudoArquivoIni & "P |=| " & Replace(rstTmpAtualizacao_Pastas.Fields("raiz").Value & "\" & rstTmpAtualizacao_Pastas.Fields("pasta").Value, "\\", "\") & vbCrLf
        
        rstTmpAtualizacao_Pastas.MoveNext
Wend
Dim cNomeArquivo As String
While Not rstTmpAtualizacao_Arq.EOF
        TotalLinhas = TotalLinhas + 1
         cNomeArquivo = Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3)
        ConteudoArquivoIni = ConteudoArquivoIni & "A |=| " & cNomeArquivo & " |=| " & rstTmpAtualizacao_Arq.Fields("crc").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("proc_atualizar").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("proc_atualizar_pasta").Value & " |=| " & rstTmpAtualizacao_Arq.Fields("acao_pos_proc").Value & " |=| " & IIf(rstTmpAtualizacao_Arq.Fields("servidor").Value, "", "!") & "SERVIDOR" & " |=| " & IIf(rstTmpAtualizacao_Arq.Fields("ESTACAO").Value, "", "!") & "ESTACAO" & vbCrLf
        
        rstTmpAtualizacao_Arq.MoveNext
Wend

If Len(Trim(ConteudoArquivoIni)) > 0 Then
    ConteudoArquivoIni = ConteudoArquivoIni & "TOTAL |=| " & TotalLinhas + 1
    Dim streamArquivoINI As TextStream
    Set streamArquivoINI = AbrirArquivo_FSO(cNomeArquivoIni)
    streamArquivoINI.Write ConteudoArquivoIni
    streamArquivoINI.Close
End If


GerarPacoteAtualizacao_GerarArquivoOBG = True

Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao_GerarArquivoOBG"

End Function


Function GerarPacoteAtualizacao_GerarArquivos(CodigoAtualizacao As Long, LocalPacote As String) As Boolean
On Error GoTo sdksjdkj
Dim bRetorno As Boolean


Dim rstTmpAtualizacao_Arq As New ADODB.Recordset

Dim clCaminhos As New Collection
Set rstTmpAtualizacao_Arq = Atualizacoes_Arquivo_Listar(CodigoAtualizacao, "")
Dim cNomeArquivo As String
Dim cCaminhoArquivo As String
While Not rstTmpAtualizacao_Arq.EOF

        cNomeArquivo = Replace(LocalPacote & Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), "\\", "\")
       
        posultimabarra = InStrRev(Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), "\")
                
        cCaminhoArquivo = Left(Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), posultimabarra - 1)
        
        If CriarDiretorios(LocalPacote & cCaminhoArquivo) Then
            Dim cNomeArquivoZip As String
            cNomeArquivoZip = Left(cNomeArquivo, Len(cNomeArquivo) - 3) & "zip"
            
            If Not BlobToFile(rstTmpAtualizacao_Arq.Fields("arquivo"), cNomeArquivoZip) Then Exit Function
            
            If Not ExtractZipArquivo(cNomeArquivoZip, LocalPacote & "\" & cCaminhoArquivo) Then Exit Function
            
            Kill cNomeArquivoZip
        Else
            Exit Function
        End If
                
        rstTmpAtualizacao_Arq.MoveNext
Wend

GerarPacoteAtualizacao_GerarArquivos = True


Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao_GerarArquivos"
End Function
Function GerarPacoteAtualizacao_GerarArquivos_OBG(LocalPacote As String) As Boolean
On Error GoTo sdksjdkj
Dim bRetorno As Boolean


Dim rstTmpAtualizacao_Arq As New ADODB.Recordset

Dim clCaminhos As New Collection
Set rstTmpAtualizacao_Arq = CFG_Arquivo_Listar(0)
Dim cNomeArquivo As String
Dim cCaminhoArquivo As String
While Not rstTmpAtualizacao_Arq.EOF

        cNomeArquivo = Replace(LocalPacote & Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), "\\", "\")
       
        posultimabarra = InStrRev(Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), "\")
                
        cCaminhoArquivo = Left(Mid(rstTmpAtualizacao_Arq.Fields("nomearquivo").Value, 3), posultimabarra - 1)
        
        If CriarDiretorios(LocalPacote & cCaminhoArquivo) Then
            Dim cNomeArquivoZip As String
            cNomeArquivoZip = Left(cNomeArquivo, Len(cNomeArquivo) - 3) & "zip"
            
            If Not BlobToFile(rstTmpAtualizacao_Arq.Fields("arquivo"), cNomeArquivoZip) Then Exit Function
            
            If Not ExtractZipArquivo(cNomeArquivoZip, LocalPacote & "\" & cCaminhoArquivo) Then Exit Function
            
            Kill cNomeArquivoZip
        Else
            Exit Function
        End If
                
        rstTmpAtualizacao_Arq.MoveNext
Wend

GerarPacoteAtualizacao_GerarArquivos_OBG = True


Exit Function
sdksjdkj:
MsgBox Err.Description, vbExclamation, "GerarPacoteAtualizacao_GerarArquivos_OBG"
End Function


Function CriarDiretorios(Caminho As String) As Boolean
On Error GoTo fkjdfkj

Dim vrCaminho As Variant
Dim cCaminhoTotal As String
'cCaminhoTotal = LocalPacote

vrCaminho = Split(Caminho, "\")
For i = 0 To UBound(vrCaminho)
    If Len(Trim(vrCaminho(i))) > 0 Then
        cCaminhoTotal = cCaminhoTotal & vrCaminho(i) & "\"
        If Trim(Dir(cCaminhoTotal, vbDirectory)) = "" Then
            MkDir cCaminhoTotal
            'Debug.Print cCaminhoTotal
        End If
    End If
Next
CriarDiretorios = True
Exit Function
fkjdfkj:
MsgBox Err.Description, vbExclamation, "CriarDiretorios"
End Function
