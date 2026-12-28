Attribute VB_Name = "BI_Dinnamus"
Private BI_DAO As New DAO_DinnamuS.conexao
Function BI_SumarizarQuery(cCampoGroupBy As String, cQuery As String, cCampoExcluidos As String, cCamposSumarizados As String) As String
On Error GoTo skdjskj
 
Dim clCamposFrom As New Collection

Set clCamposFrom = BI_PegarCamposClausulaSelect(cQuery)
If clCamposFrom.Count > 0 Then
   Dim clCampoExcluidos As New Collection
   Set clCampoExcluidos = BI_TransformarListaEmColecao(cCampoExcluidos, ",")
   For i = 1 To clCampoExcluidos.Count
     If BI_ColecaoItemExiste(clCamposFrom, clCampoExcluidos(i)) Then
        clCamposFrom.Remove (clCampoExcluidos(i))
     End If
   Next
   Dim clCamposGroupBy As New Collection
   Set clCamposGroupBy = BI_TransformarListaEmColecao(cCampoGroupBy, ",")
   For i = 1 To clCamposGroupBy.Count
        If BI_ColecaoItemExiste(clCamposFrom, clCamposGroupBy(i)) Then
            clCamposFrom.Remove (clCamposGroupBy(i))
        End If
   Next
   
   Dim clCamposSumarizados As New Collection
   Set clCamposSumarizados = BI_TransformarListaEmColecao(cCamposSumarizados, ",")
       For i = 1 To clCamposSumarizados.Count
        If BI_ColecaoItemExiste(clCamposFrom, clCamposSumarizados(i)) Then
            clCamposFrom.Remove (clCamposSumarizados(i))
        End If
   Next
   
   BI_SumarizarQuery = BI_PrepararQuery(cQuery, clCamposFrom, clCampoExcluidos, clCamposGroupBy, clCamposSumarizados)
         
End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function BI_PrepararQuery(cQuery As String, clCamposFrom As Collection, clCampoExcluidos As Collection, clCamposGroupBy As Collection, clCamposSumarizados As Collection) As String
On Error GoTo skdjskj

Dim cQuerySum As String
Dim cQueryTotais As String
' Remover as clausula select
Dim nPosFrom As String

nPosFrom = InStr(UCase(cQuery), "FROM")
If nPosFrom > 0 Then
   cQuerySum = Mid(cQuery, nPosFrom, Len(cQuery) - nPosFrom - 1)
End If
'  Reconstroi a clausula FROM
Dim cNovaClausulaFrom As String
For i = 1 To clCamposGroupBy.Count
     cNovaClausulaFrom = cNovaClausulaFrom & clCamposGroupBy(i) & IIf(i < clCamposGroupBy.Count, ",", "")
Next
Dim cCampoSumarizados As String
Dim vrDadosNomeCampo As Variant
Dim cNomeCampoQuery As String
Dim cNomeCampoQuery_Alias As String
For i = 1 To clCamposSumarizados.Count
    vrDadosNomeCampo = Split(clCamposSumarizados(i), " ")
    cNomeCampoQuery = vrDadosNomeCampo(0)
    If UBound(vrDadosNomeCampo) > 0 Then
       cNomeCampoQuery_Alias = vrDadosNomeCampo(1)
    End If
    cCampoSumarizados = cCampoSumarizados & "sum(" & cNomeCampoQuery & ")" & IIf(Len(Trim(cNomeCampoQuery_Alias)) > 0, " As " & cNomeCampoQuery_Alias & " ", "") & IIf(i < clCamposSumarizados.Count, ",", "")
Next

'  Reconstroi a GroupBY
Dim cNovaClausulaGroupBY As String
Dim cCampoGroupBy As String
For i = 1 To clCamposGroupBy.Count
     If InStr(clCamposGroupBy(i), " ") > 0 Then
        cCampoGroupBy = Mid(clCamposGroupBy(i), 1, InStr(clCamposGroupBy(i), " ") - 1)
     Else
        cCampoGroupBy = clCamposGroupBy(i)
     End If
     cNovaClausulaGroupBY = cNovaClausulaGroupBY & cCampoGroupBy & IIf(i < clCamposGroupBy.Count, ",", "")
Next


cQueryTotais = "select " & cCampoSumarizados & vbCrLf & cQuerySum

cQuerySum = "select " & cNovaClausulaFrom & " , " & cCampoSumarizados & vbCrLf & cQuerySum & vbCrLf & "group by " & cNovaClausulaGroupBY & vbCrLf & "ORDER by " & cNovaClausulaGroupBY

BI_PrepararQuery = cQuerySum & "!#!" & cQueryTotais

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next

End Function
Function BI_TransformarListaEmColecao(cLista As String, cSeparador As String, Optional bIgnorarNomeCompleto As Boolean) As Collection
On Error GoTo sjdksjk

Dim vrCampos As Variant
Dim clColecao As New Collection

vrCampos = Split(cLista, cSeparador)
For i = 0 To UBound(vrCampos)

    vrCampos(i) = Replace(Replace(vrCampos(i), vbCr, ""), vbLf, "")
    If vrCampos(i) <> "" And Not vrCampos(i) Like "*(*%)*" Then
        If bIgnorarNomeCompleto Then
           If InStr(vrCampos(i), " ") > 0 Then
               vrCampos(i) = Mid(vrCampos(i), 1, InStr(vrCampos(i), " ") - 1)
           End If
        End If
        clColecao.Add LTrim(RTrim(vrCampos(i))) ',  LTrim(RTrim(vrCampos(i)))
    End If
Next
Set BI_TransformarListaEmColecao = clColecao

Exit Function
sjdksjk:
MsgBox Err.Description
 
End Function

Function BI_PegarCamposClausulaSelect(cQuery As String) As Collection
On Error GoTo skdjskj

Dim nPosSelect As Integer
Dim nPosFrom As Integer
Dim cCamposQuery As String
Dim clColecao As New Collection
nPosSelect = InStr(UCase(cQuery), "SELECT")

nPosFrom = InStr(UCase(cQuery), "FROM")

cCamposQuery = LTrim(RTrim(Mid(cQuery, 7, nPosFrom - 8)))

Set clColecao = BI_TransformarListaEmColecao(cCamposQuery, ",")

Set BI_PegarCamposClausulaSelect = clColecao


Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function BI_ColecaoItemExiste(clColecao As Collection, cItem As String) As Boolean
On Error GoTo skdjskd

Dim bRetorno As Boolean

clColecao cItem

BI_ColecaoItemExiste = True

Exit Function
skdjskd:

End Function


Function BI_AlterarQueryPrincipal(cQuery As String, cQueryFiltro As String) As String
On Error GoTo kfjsdkj

Dim cQueryRetorno As String

cQueryRetorno = Replace(UCase(cQuery), "WHERE", "WHERE " & cQueryFiltro)

BI_AlterarQueryPrincipal = cQueryRetorno

Exit Function
kfjsdkj:
MsgBox Err.Description
End Function


Function BI_PrepararCampoGroupBy(cTexto As String) As String
On Error GoTo skdjsdkj
Dim cRetorno As String
Dim vrCamposMarcados As Variant
Dim cNomeCampoMarcado As String
Dim nPos As Integer

vrCamposMarcados = Split(cTexto, ",")

For i = 0 To UBound(vrCamposMarcados)

     cNomeCampoMarcado = RTrim(LTrim(vrCamposMarcados(i)))
     
     nPos = InStr(cNomeCampoMarcado, " ")
     
     If nPos > 0 Then
        cNomeCampoMarcado = Mid(cNomeCampoMarcado, nPos + 1, Len(cNomeCampoMarcado) - nPos)
     End If
     
     cRetorno = cRetorno & IIf(Len(cRetorno) > 0, ",", "") & cNomeCampoMarcado
Next

BI_PrepararCampoGroupBy = cRetorno

Exit Function
skdjsdkj:
MsgBox Err.Description
End Function

Function BI_PrepararCampoFiltro(cTexto As String) As String
On Error GoTo skdjsdkj
Dim cRetorno As String
Dim vrCamposMarcados As Variant
Dim cNomeCampoMarcado As String
Dim nPos As Integer

vrCamposMarcados = Split(cTexto, ",")

For i = 0 To UBound(vrCamposMarcados)

     cNomeCampoMarcado = RTrim(LTrim(vrCamposMarcados(i)))
     
     nPos = InStr(cNomeCampoMarcado, " ")
     
     If nPos > 0 Then
        cNomeCampoMarcado = Mid(cNomeCampoMarcado, nPos + 1, Len(cNomeCampoMarcado) - nPos)
     End If
     
     cRetorno = cRetorno & IIf(Len(cRetorno) > 0, ",", "") & cNomeCampoMarcado
Next

BI_PrepararCampoFiltro = cRetorno

Exit Function
skdjsdkj:
MsgBox Err.Description
End Function


Function BI_PegarNomeCompletoCampo(cQuery As String, cNomeCampo As String) As String
On Error GoTo skdjskj
Dim cNomeCampoCompleto As String
Dim clCampoFrom As Collection

Set clCampoFrom = BI_PegarCamposClausulaSelect(cQuery)

For i = 1 To clCampoFrom.Count
    If InStr(clCampoFrom(i), " " & cNomeCampo) > 0 Then
       cNomeCampoCompleto = clCampoFrom(i)
    End If
Next

BI_PegarNomeCompletoCampo = cNomeCampoCompleto

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function BI_ValorPadrao(cTipoCampo As String) As String
On Error GoTo akaskjk

Dim cRetorno As String

If cTipoCampo = "DI" Then
   cRetorno = "01/" & Month(date) & "/" & Year(date)
ElseIf cTipoCampo = "DF" Then
       cRetorno = Day(CDate("01/" & IIf(Month(date) = 12, 1, Month(date) + 1) & "/" & Year(date)) - 1) & "/" & Month(date) & "/" & Year(date)
End If

BI_ValorPadrao = cRetorno

Exit Function
akaskjk:
MsgBox Err.Description
End Function

Function BI_PreencherClausulaWHERE_ValoresPadrao(cTexto As String, clValoresPadroesFiltros As Collection) As Collection
On Error GoTo skdjskj
Dim clValoresPadroes As New Collection
Dim cValorPadrao As String
Dim cStringSQL As String
Dim cStringUsuario As String
Dim cFormatoCampo As String
Dim clStringRetorno As New Collection
Dim clValores As New Collection
Dim vrValoresCampo As Variant
Dim cValorCampo As String
Dim cValorCampo_UI  As String
Dim clNomeCamposValoresPadrao As New Collection
Set clValores = BI_TransformarListaEmColecao(cTexto, "?")
nIndice = 0

For i = 1 To clValores.Count
    If UCase(LTrim(RTrim(clValores(i)))) Like "{*}" Then
       
       vrValoresCampo = Split(Replace(Replace(clValores(i), "{", ""), "}", ""), ";")
       'cValorCampo = clRetorno(nIndice)
       If UBound(vrValoresCampo) > 0 Then
           If UCase(LTrim(RTrim(vrValoresCampo(2)))) = "D" Then
              clNomeCamposValoresPadrao.Add vrValoresCampo(1)
              cValorPadrao = LTrim(RTrim(vrValoresCampo(4)))
              cFormatoCampo = LTrim(RTrim(vrValoresCampo(3)))
              If clValoresPadroesFiltros Is Nothing Then
                 cValorCampo = Format(BI_ValorPadrao(cValorPadrao), cFormatoCampo)
              Else
                 nIndice = nIndice + 1
                 cValorCampo = Format(clValoresPadroesFiltros(nIndice), cFormatoCampo)
              End If
              clValoresPadroes.Add BI_ValorPadrao(cValorPadrao)
              cValorCampo_UI = BI_ValorPadrao(cValorPadrao)
           End If
       End If
       cStringSQL = cStringSQL & cValorCampo
       cStringUsuario = cStringUsuario & cValorCampo_UI
    Else
       cStringSQL = cStringSQL & clValores(i)
       cStringUsuario = cStringUsuario & clValores(i)
    End If
Next

clStringRetorno.Add cStringSQL

clStringRetorno.Add cStringUsuario

clStringRetorno.Add clValoresPadroes

clStringRetorno.Add clNomeCamposValoresPadrao

Set BI_PreencherClausulaWHERE_ValoresPadrao = clStringRetorno

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next

End Function


Function BI_ListarTemplate(nCodigoTemplate As Integer) As ADODB.Recordset
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getd


Exit Function
skdjskj:
MsgBox Err.Description

End Function


Function BI_AbrirCNX() As Boolean
On Error GoTo skdjskj

BI_AbrirCNX = BI_DAO.AbrirConexaoUniversal(True)

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function BI_getDAO() As DAO_DinnamuS.conexao

Set BI_getDAO = BI_DAO

End Function
