Attribute VB_Name = "Html"
Function IniciaDocumentoHTml(cTitulo As String, NomeDoArquivo As String) As Integer

On Error GoTo dskjdksj


Dim cDocumentoHTML As String
If Len(UCase(Dir(NomeDoArquivo))) > 0 Then
   Kill NomeDoArquivo
End If


nArquivoLivre = FreeFile
Open NomeDoArquivo For Output As #nArquivoLivre



                 cDocumentoHTML = "<html>"
cDocumentoHTML = cDocumentoHTML + "<head>"
cDocumentoHTML = cDocumentoHTML + "<title>" & cTitulo & "</title>"
cDocumentoHTML = cDocumentoHTML + "</head>"

Print #nArquivoLivre, cDocumentoHTML

IniciaDocumentoHTml = nArquivoLivre


Exit Function
dskjdksj:
MsgBox Err.Description & " - IniciaDocumentoHTml"
Resume Next

End Function


Function FechaDocumentoHTml(nArquivo) As String

On Error GoTo dskjdksj

Dim cDocumentoHTML As String

                 cDocumentoHTML = "</body>"
cDocumentoHTML = cDocumentoHTML + "</html>"



Print #nArquivo, cDocumentoHTML
Close nArquivo
 


Exit Function
dskjdksj:
MsgBox Err.Description & " - FechaDocumentoHTml"
Resume Next

     End Function

Function EscreveCabecalho(cTexto, nNivel, nArquivo)
On Error GoTo skdjskdj

Dim cDocumentoHTML As String

cDocumentoHTML = "<H" & nNivel & ">" & cTexto & "</H" & nNivel & ">"

Print #nArquivo, cDocumentoHTML

EscreveCabecalho = cDocumentoHTML





Exit Function
skdjskdj:
MsgBox Err.Description & " -ExcreveCabecalho"
Resume Next

End Function



Function LinhaHorizontal(nArquivo, cAlinhamento, nTamanho, nEspaco)
On Error GoTo skdjskdj

Dim cDocumentoHTML As String

cDocumentoHTML = "<HR SIZE=" & nTamanho & " WIDTH=" & nEspaco & "% ALIGN=" & cAlinhamento & ">"


Print #nArquivo, cDocumentoHTML

 





Exit Function
skdjskdj:
MsgBox Err.Description & " -ExcreveCabecalho"
Resume Next

End Function



Function TextoComum(nArquivo, cTexto, Tamanho)
On Error GoTo skdjskdj

Dim cDocumentoHTML As String

cDocumentoHTML = "<FONT SIZE=" & Tamanho & ">" & cTexto & "</FoNT>"

Print #nArquivo, cDocumentoHTML

 





Exit Function
skdjskdj:
MsgBox Err.Description & " -TextoComum"
Resume Next

End Function




Function MontaTabela(ByVal nArquivo As Integer, nDados As ADODB.Recordset, nBorda As Integer, Optional cTitulo As String)
On Error GoTo SKDJSKDJKJ
        
        
        Dim cDocumentoHTML As String

        cDocumentoHTML = "<TABLE BORDER=" & nBorda & ">"
        If Len(Trim(cTitulo)) > 0 Then
            cDocumentoHTML = cDocumentoHTML + "<CAPTION>" & cTitulo & "</CAPTION>"
        End If
        'MONTA CABEÇALHO DA TABELA
        
        cDocumentoHTML = cDocumentoHTML + "<TR>"
        For i = 0 To nDados.Fields.Count - 1
            cDocumentoHTML = cDocumentoHTML + "<TH> " + nDados.Fields(i).Name + "</TH>"
          
        Next
        cDocumentoHTML = cDocumentoHTML + "</TR>"
        'MONTA O CORPO DA TABELA
        
        nDados.MoveFirst
        nContador = 1
        While Not nDados.EOF
              cDocumentoHTML = cDocumentoHTML + "<TR>"
              For j = 0 To nDados.Fields.Count - 1
                                  
                cAlinhamento = ""
                cTexto = nDados.Fields(j).Value
                If nDados.Fields(j).Type = 6 Then
                    cAlinhamento = "ALIGN=RIGHT"
                    If nDados.Fields(j).Type = 6 Then
                       cTexto = Format(nDados.Fields(j).Value, "R$ ###,##0.00")
                    End If
                ElseIf nDados.Fields(j).Type = 3 Then
                       cAlinhamento = "ALIGN=CENTER"
                End If
                                  
                 cDocumentoHTML = cDocumentoHTML & "<TD " & cAlinhamento & ">  " & cTexto & "</TD>"
              Next
              cDocumentoHTML = cDocumentoHTML + "</TR>"
              nDados.MoveNext
              nContador = nContador + 1
              
              
        Wend
         
        
        
        cDocumentoHTML = cDocumentoHTML + "</TABLE>"
        
        
        
        Print #nArquivo, cDocumentoHTML
        
        
        
Exit Function
SKDJSKDJKJ:
MsgBox Err.Description & " MontaTabela"
Resume Next
        
End Function

