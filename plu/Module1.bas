Attribute VB_Name = "Module1"
Function FormatarNumero(ByVal cNumero As Currency) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = Format(cNumero, "0.00")
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", String(nFaltaDecimal, "0"))
    
    FormatarNumero = cNumeroNovo

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function
Public Function Rat(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
 Dim i As Integer, RetVal As Integer, _
     j As Integer, p As String                    'dimensiona
 RetVal = False                                   'prepara retorno falso
 j = Len(Pesq$)                                   'pega tamanho da string a pesquisar
 For i = Len(vgAlvo$) To 1 Step -1                'corre de trás para a frente
  p$ = Mid$(vgAlvo$, i, j)                        'para comparar...
  If p$ = Pesq$ Then                              'se achou,
   RetVal = i                                     'prepara para retornar posição
   Exit For                                       'sai do for...
  End If
 Next
 Rat = RetVal                                     'retorna posição
End Function


Function Padr(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padr = cTexto + Repli(cCar, nTam - Len(cTexto))

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Function PadC(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

PadC = Repli(cCar, nTam - Len(cTexto) / 2) + cTexto + Repli(cCar, nTam - Len(cTexto) / 2)

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function
Function Padl(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padl = Repli(cCar, nTam - Len(cTexto)) + cTexto

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function


Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
        cRetorno = cRetorno & cLetra
        Next
        Repli = cRetorno
End Function

Function CriarArquivo(NomeDoArquivo As String) As Integer
On Error GoTo dfkjdfkj

nArquivoLivre = FreeFile

Open NomeDoArquivo For Binary As #nArquivoLivre
CriarArquivo = nArquivoLivre

Exit Function
dfkjdfkj:
MsgBox Err.Description & "-CriaArquivo", vbInformation, "TEF DinnamuS"
CriarArquivo = 0
Exit Function
End Function


Function GravaLinhaNoArquivo(ByVal nArquivo As Integer, ByVal cLinha As String) As Integer
On Error GoTo dkjfdkj

Put #nArquivo, , cLinha

GravaLinhaNoArquivo = 1

Exit Function
dkjfdkj:
MsgBox Err.Description & " - GravaLinhaNoArquivo"

GravaLinhaNoArquivo = 0
Exit Function
End Function

