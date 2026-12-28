Attribute VB_Name = "Module6"

Private clIdArq As New Collection
Private nIdArqLog As Integer
Private Function CriarArquivoLog(cTipo As String) As String
On Error GoTo skdjskj
Dim cNomeArquivoLog As String

cNomeArquivoLog = "sincronismo_log_" & cTipo & "_" & Format(date, "ddmmyy") & "_" & Format(Time, "hhmmss") & ".log"

nIdArqLog = Arquivo_Criar(cNomeArquivoLog)

clIdArq.Add nIdArqLog & "#;#" & cNomeArquivoLog, cTipo

CriarArquivoLog = cNomeArquivoLog

Exit Function
skdjskj:
MsgBox Err.Description

End Function


Public Function Log_Iniciar(cTipo As String) As String
On Error GoTo skdjskj
Dim cNomeArquivoLog As String

cNomeArquivoLog = CriarArquivoLog(cTipo)

Log_Iniciar = cNomeArquivoLog

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function Log_GravarInfo(cInfo As String, cTipo As String) As String
On Error GoTo skdjskj
Dim nIdLog As Integer

nIdLog = Log_VerSeArquivoEstaAberto(cTipo)

If nIdLog = 0 Then
   Log_Iniciar cTipo
End If

Log_GravarInfo = Arquivo_GravarLinha(Log_ExtrairDados(clIdArq(cTipo))("Id"), cInfo)

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function Log_Fechar(cTipo As String) As Boolean
On Error GoTo skdjskj

Log_Fechar = Arquivo_Fechar(Log_ExtrairDados(clIdArq(cTipo))("Id"))

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Log_ListarLogs(cTipo As String, dData As Date) As Collection
On Error GoTo skdjskjk
Dim clArqLog As New Collection

Dim cNomeArquivosDeLog As String

cNomeArquivosDeLog = Dir("sincronismo_log_" & cTipo & "_" & Format(dData, "ddmmyy") & "*.log")

While Len(Trim(cNomeArquivosDeLog)) > 0
    If Len(Trim(cNomeArquivosDeLog)) > 0 Then
       clArqLog.Add cNomeArquivosDeLog
    End If
    cNomeArquivosDeLog = Dir
Wend

Set Log_ListarLogs = clArqLog

Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Private Function Log_VerSeArquivoEstaAberto(cTipo As String) As Integer
On Error GoTo skdjskjk
Dim vrDados As Variant
vrDados = Split(clIdArq(cTipo), "#;#")
If UBound(vrDados) > 0 Then
    Log_VerSeArquivoEstaAberto = vrDados(0)
End If

Exit Function
skdjskjk:
End Function
Public Function Log_NomeArquivo(cTipo As String) As String
On Error GoTo skdjskjk
If clIdArq.Count > 0 Then
   Log_NomeArquivo = Log_ExtrairDados(clIdArq(cTipo))("Arquivo")
End If
Exit Function
skdjskjk:
MsgBox Err.Description


End Function

Private Function Log_ExtrairDados(cString As String) As Collection
On Error GoTo skdjskjk
Dim clDados As New Collection
Dim vrDados As Variant

vrDados = Split(cString, "#;#")

clDados.Add vrDados(0), "Id"
clDados.Add vrDados(1), "Arquivo"
   
Set Log_ExtrairDados = clDados

Exit Function
skdjskjk:
MsgBox Err.Description

End Function
