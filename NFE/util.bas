Attribute VB_Name = "Module4"
Function ColecaoItemExiste(clColecao As Collection, cItem As String) As Boolean
On Error GoTo skdjskd

Dim bRetorno As Boolean

clColecao cItem

ColecaoItemExiste = True

Exit Function
skdjskd:

End Function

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

Public Function DeixarSomenteNumero(cTexto As String) As String
On Error GoTo skdjskjd

Dim cRetorno As String

For i = 1 To Len(cTexto)
    If Mid(cTexto, i, 1) Like "[1234567890]" Then
        cRetorno = cRetorno & Mid(cTexto, i, 1)
    End If
Next

DeixarSomenteNumero = cRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function


Public Function DeixarSomenteAlfaNumerico(cTexto As String) As String
On Error GoTo skdjskjd

Dim cRetorno As String
Dim cLetra As String
For i = 1 To Len(cTexto)
    cLetra = Mid(cTexto, i, 1)
    If cLetra Like "[1234567890]" Or UCase(cLetra) Like "[A-Z]" Or cLetra = " " Or cLetra = """" Or cLetra Like "[,.<>=/?-]" Or cLetra = ":" Then
        cRetorno = cRetorno & Mid(cTexto, i, 1)
    End If
Next

DeixarSomenteAlfaNumerico = cRetorno

Exit Function
skdjskjd:
MsgBox Err.Description

End Function




Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form) As String
On Error GoTo SDKJDFKJ

    nArquivoLivre = FreeFile
    
    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Open cNomeDoArquivo For Input As #nArquivoLivre
     
    cLetra = " "
    nTamanhoArquivo = FileLen(cNomeDoArquivo)
    nTotalLido = 0
    aNomeArquivoSemCaminho = Split(cNomeDoArquivo, "\")
    While Not EOF(nArquivoLivre)
            DoEvents
            Line Input #nArquivoLivre, cLetra
            nTotalLido = nTotalLido + Len(cLetra)
            If Not frmForm Is Nothing Then
              frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
            End If
     
            cConteudoDoArquivo = cConteudoDoArquivo & cLetra & Chr(10) & Chr(13)
            
            
    Wend
    If Not frmForm Is Nothing Then
       frmForm.status_leitura = ""
    End If
    Close #nArquivoLivre
     
    LerArquivo = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
LerArquivo = Err.Number
Exit Function
End Function




'debug.Print  GravaArquivoComConteudo("H:\DTI\NFe\NFe_Util_v1.6\v1.6\Exemplos de XML\nfe2.xml",DeixarSomenteNumero(LerArquivo("H:\DTI\NFe\NFe_Util_v1.6\v1.6\Exemplos de XML")))
