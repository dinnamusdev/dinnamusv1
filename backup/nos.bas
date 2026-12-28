Attribute VB_Name = "Module4"
Private i As Integer

Private TreeView1_Tmp As TreeView

Function TesteNos()
    Dim cString As String
    cString = "1A-OPCAO 1 {11A-OPCAO 1.1 ; 12A-OPCAO 1.2 ; 13A-OPCAO 1.3} ; 2A-OPCAO 2 ; 3A-OPCAO 3"
    
    'GerarNos cString'
    
End Function
Function GerarNos(cLista As String, NosRetorno As TreeView) As TreeView

NosRetorno.Nodes.Clear
indice = 1
i = 0
Set GerarNos = GerarNos_Acao(cLista, NosRetorno)

End Function

Function GerarNos_Acao(cLista As String, NosRetorno As TreeView, Optional NoPai As Node) As TreeView
On Error GoTo skdjskj
Dim No As Node
Dim cLetra As String
'Dim NosRetorno As Nodes
Dim cPalavra As String
Dim texto As String
Dim id As String
Dim vrDados As Variant
Dim IDImagem As Integer
'If NoPai Is Nothing Then
'    NosRetorno.Nodes.Clear
'End If

Dim indice As Integer
If i = 0 Then
    indice = 1
Else
    indice = i
End If


For i = indice To Len(cLista)

    cLetra = Mid(cLista, i, 1)
    
    If cLetra = "{" Or cLetra = "}" Or cLetra = ";" Or i = Len(cLista) Then
       If i = Len(cLista) And cLetra <> "{" And cLetra = "}" And cLetra = ";" Then
          cPalavra = cPalavra & cLetra
       End If
       If Len(Trim(cPalavra)) > 0 Then
          vrDados = Split(Left(cPalavra, Len(cPalavra)), "-")
          texto = Trim(vrDados(1))
          id = Trim(vrDados(0))
          
          cPalavra = ""
       Else
          cLetra = ""
       End If
    Else
       cPalavra = cPalavra & cLetra
    End If
    If cLetra = "{" Then
       If NoPai Is Nothing Then
          'If UCase(texto) Like "*[1-9]*" Then
          'End If
          Set No = NosRetorno.Nodes.Add(, , id, texto)
       Else
          Set No = NosRetorno.Nodes.Add(NoPai, tvwChild, id, texto)
          'No.Selected = True
       End If
        No.Expanded = True
       
       'indice = i
       
       GerarNos_Acao cLista, NosRetorno, No
       
       'i = indice
       
       
       Debug.Print "aqui"
       'i = Rat(Mid(cLista, i + 1), "}") + 1
       
       'Exit Function
    ElseIf cLetra = ";" Or cLetra = "}" Or i = Len(cLista) Then
           'If InStr(texto, "[1]") > 0 Or InStr(texto, "[0]") > 0 Then
              IDImagem = -1
              If InStr(UCase(texto), "[VERDADEIRO]") > 0 Or InStr(UCase(texto), "[TRUE]") > 0 Then
                  IDImagem = 1
              End If
              If InStr(UCase(texto), "[FALSO]") > 0 Or InStr(UCase(texto), "[FALSE]") > 0 Then
                  IDImagem = 2
              End If
              texto = Replace(Replace(texto, "[Falso]", ""), "[Verdadeiro]", "")
              texto = Replace(Replace(texto, "[False]", ""), "[True]", "")
           'End If
           If NoPai Is Nothing Then
              If IDImagem >= 0 Then
                Set No = NosRetorno.Nodes.Add(, , id, texto, IDImagem)
              Else
                Set No = NosRetorno.Nodes.Add(, , id, texto)
              End If
              No.Expanded = True
           Else
               If IDImagem >= 0 Then
               
                  Set No = NosRetorno.Nodes.Add(NoPai, tvwChild, id, texto, IDImagem)
                  
               Else
                  Set No = NosRetorno.Nodes.Add(NoPai, tvwChild, id, texto)
               End If
               No.Expanded = True
           End If
           If cLetra = "}" Then
              'GerarNos_Acao cLista, NosRetorno , , indice
              indice = i
              Exit Function
           End If
    End If
Next

Set GerarNos_Acao = NosRetorno

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function
