Attribute VB_Name = "LOG"
Private cNomeArquivoLog As String
Public Log_Arquivo As TextStream


Function Log_Iniciar(dData As Date) As Boolean
On Error GoTo skdjsk


cNomeArquivoLog = "Transmissor_Log_" & Format(dData, "mmddyyyy") & ".txt"

Set Log_Arquivo = AbrirArquivo_FSO(cNomeArquivoLog)

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function Log_Gravar(cTexto As String) As Boolean
On Error GoTo sdjskjk

Log_Arquivo.WriteLine Format(Date & " " & Time, "dd/mm/yyyy hh:MM:ss") & " " & cTexto


Log_Gravar = True
Exit Function
sdjskjk:
MsgBox Err.Description

End Function

Function Log_Ler(dData As Date) As String
On Error GoTo sdjskjk

Dim cNomeArquivo  As String

cNomeArquivo = "Transmissor_Log_" & Format(dData, "mmddyyyy") & ".txt"

Log_Ler = LerArquivo_FSO(cNomeArquivo)

Exit Function
sdjskjk:
MsgBox Err.Description

End Function

