Attribute VB_Name = "funcoesbi"
Function TratarNulo(cValor, cValorPadrao As String) As String
On Error GoTo kdfjdkjk

If IsNull(cValor) Then
   TratarNulo = cValorPadrao
Else
   TratarNulo = cValor
End If

Exit Function
kdfjdkjk:
MsgBox Err.Description

End Function

Function MultiFilial_VerSeLojaEFilial(dDaoCNX As DAO_DinnamuS.Conexao) As Integer
On Error GoTo aksjdaksjdak
Dim nCodigoFilial As Integer
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoCNX.GerarResultSet("select isnull(DadosDaFilial,'') DadosDaFilial from Sincronismo_DadosFilial")
With rstTmp
     If .RecordCount > 0 Then
        Dim cDados As String
        cDados = .Fields("DadosDaFilial").Value
        If Len(Trim(cDados)) > 0 Then
            Dim clDados As New Collection
            Set clDados = TratarCodigoFilial(cDados)
            nCodigoFilial = clDados("CodigoLoja")
        Else
            nCodigoFilial = 0
        End If
        
     End If
End With


MultiFilial_VerSeLojaEFilial = nCodigoFilial

Exit Function
aksjdaksjdak:
MsgBox Err.Description

End Function



Function TratarCodigoFilial(cStringCodificada As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrDadosFilial  As Variant
Dim vrDadosCampo  As Variant
Dim cString As String
cString = Replace(Replace(cStringCodificada, vbCr, ""), vbLf, "")
vrDadosFilial = Split(Base64Decode(cString), ";")

vrDadosCampo = Split(vrDadosFilial(0), ":")

nCodigoLoja = CInt(vrDadosCampo(1))
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoLoja"

vrDadosCampo = Split(vrDadosFilial(1), ":")
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoFilial"

Set TratarCodigoFilial = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function


Function UsuarioPermissaoDeAcesso(dDaoIdUsuario As DAO_DinnamuS.Conexao, nIdusuario As Integer, cNomeModulo As String, nLoja As Integer) As Integer
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoIdUsuario.GerarResultSet("select * from acessousuario where codusuario=" & nIdusuario & " and nomeopcao='" & Trim(cNomeModulo) & "' and acesso='S' and nivel like '" & nLoja & "%'")
If rstTmp.RecordCount > 0 Then
    UsuarioPermissaoDeAcesso = nIdusuario
End If

Exit Function
skdjskj:
MsgBox Err.Description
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

Function FormatarNumeroPadraoRegional(cTextoDados As String) As String
On Error GoTo skdjskk
Dim cNumeroCorrido As String

cNumeroCorrido = Replace(Replace(FormatarNumero2(cTextoDados), Get_DigitoDinheiro, ""), Get_AgrupamentoDinheiro, "")

FormatarNumeroPadraoRegional = Mid(cNumeroCorrido, 1, Len(cNumeroCorrido) - 2) & Get_DigitoDinheiro & Right(cNumeroCorrido, 2)

Exit Function
skdjskk:
MsgBox Err.Description
End Function

Function FormatarNumero(ByVal cNumero) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = cNumero
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", Repli("0", nFaltaDecimal))
    
    FormatarNumero = cNumeroNovo

Exit Function
DKFJDKJ:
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


Function FormatarNumero2(ByVal cNumero) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = cNumero
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", Repli("0", nFaltaDecimal))
    
    FormatarNumero2 = Replace(cNumeroNovo, ".", ",")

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


Public Function Rat_2(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
 Dim i As Integer, RetVal As Integer, _
     j As Integer, p As String                    'dimensiona
 RetVal = False                                   'prepara retorno falso
 j = Len(Pesq$)                                   'pega tamanho da string a pesquisar
 For i = Len(vgAlvo$) To 1 Step -1                'corre de trás para a frente
  p$ = Mid$(vgAlvo$, i, j)                        'para comparar...
  If p$ Like Pesq$ Then                              'se achou,
   RetVal = i                                     'prepara para retornar posição
   Exit For                                       'sai do for...
  End If
 Next
 Rat_2 = RetVal                                     'retorna posição
End Function


Function TirarEspacosDesnecessario(cTexto As String) As String
On Error GoTo sdkjsk

Dim cRet As String
Dim bEspaco As Boolean
cRet = ""

cTexto = Replace(cTexto, vbTab, " ")

For i = 1 To Len(cTexto)

    'Debug.Print Asc(Mid(cTexto, i, 1))
    If Mid(cTexto, i, 1) = " " Then
       If Not bEspaco Then
          cRet = cRet & Mid(cTexto, i, 1)
          bEspaco = True
       End If
    Else
        cRet = cRet & Mid(cTexto, i, 1)
        bEspaco = False
    End If
Next

TirarEspacosDesnecessario = cRet

Exit Function
sdkjsk:
MsgBox Err.Description
End Function


Public Function LocalizarTexto_RegEx(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
On Error GoTo skdjsk
Dim nRet As Integer

Dim lRegEx As New RegExp
Dim lMatch As Match
Dim clMath As MatchCollection
lRegEx.Pattern = Pesq
lRegEx.IgnoreCase = True
lRegEx.Global = True
If lRegEx.Test(vgAlvo) Then
    Set clMath = lRegEx.Execute(vgAlvo)
    If clMath.Count > 0 Then
       Set lMatch = clMath(0)
      nRet = lMatch.FirstIndex
    End If
End If

LocalizarTexto_RegEx = nRet
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function LocalizarTexto_RegEx_S(ByVal vgAlvo As String, ByVal Pesq As String) As String
On Error GoTo skdjsk
Dim nRet As String

Dim lRegEx As New RegExp
Dim lMatch As Match
Dim clMath As MatchCollection
lRegEx.Pattern = Pesq
lRegEx.IgnoreCase = True
lRegEx.Global = True
If lRegEx.Test(vgAlvo) Then
    Set clMath = lRegEx.Execute(vgAlvo)
    If clMath.Count > 0 Then
       Set lMatch = clMath(0)
      nRet = Trim(lMatch.Value)
    End If
End If

LocalizarTexto_RegEx_S = nRet
Exit Function
skdjsk:
MsgBox Err.Description
End Function

