Attribute VB_Name = "BI"
Public clNomeCamposQuery As New Collection
Public cCampos As String

Public bDataIniciadas As Boolean
Public dDataInicial_Padrao As Date
Public dDataFinal_Padrao As Date
Private BI_DAO As New DAO_DinnamuS.Conexao
Function BI_SumarizarQuery(cCampoGroupBy As String, cQuery As String, cCampoExcluidos As String, cCamposSumarizados As String, bSumarizaAutomaticamente As Boolean, Optional cQueryTotalizadoraOpcional As String, Optional rstFiltrosAdicionais As ADODB.Recordset, Optional nOrdem As Integer) As String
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
   
   BI_SumarizarQuery = BI_PrepararQuery(cQuery, clCamposFrom, clCampoExcluidos, clCamposGroupBy, clCamposSumarizados, bSumarizaAutomaticamente, cQueryTotalizadoraOpcional, rstFiltrosAdicionais, nOrdem)
         
End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function BI_PrepararQuery(cQuery As String, clCamposFrom As Collection, clCampoExcluidos As Collection, clCamposGroupBy As Collection, clCamposSumarizados As Collection, bSumarizarAutomaticante As Boolean, Optional cQueryTotalizadoraOpcional As String, Optional rstFiltrosAdicionais As ADODB.Recordset, Optional nOrdem As Integer) As String
On Error GoTo skdjskj

Dim cQuerySum As String
Dim cQueryTotais As String
' Remover as clausula select
Dim nPosFrom As String

nPosFrom = InStr(UCase(cQuery), "FROM")
If nPosFrom > 0 Then
   cQuerySum = Mid(cQuery, nPosFrom, Len(cQuery) - nPosFrom + 1)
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
    If bSumarizarAutomaticante Then
       vrDadosNomeCampo = Split(clCamposSumarizados(i), " ")
    Else
       vrDadosNomeCampo = Split(clCamposSumarizados(i), "#")
    End If
    cNomeCampoQuery = vrDadosNomeCampo(0)
    If UBound(vrDadosNomeCampo) > 0 Then
       cNomeCampoQuery_Alias = vrDadosNomeCampo(1)
    End If
    If bSumarizarAutomaticante Then
        cCampoSumarizados = cCampoSumarizados & "sum(" & cNomeCampoQuery & ")" & IIf(Len(Trim(cNomeCampoQuery_Alias)) > 0, " As " & cNomeCampoQuery_Alias & " ", "") & IIf(i < clCamposSumarizados.Count, ",", "")
    Else
        cCampoSumarizados = cCampoSumarizados & cNomeCampoQuery & IIf(Len(Trim(cNomeCampoQuery_Alias)) > 0, " As " & cNomeCampoQuery_Alias & " ", "") & IIf(i < clCamposSumarizados.Count, ",", "")
    End If
Next

'  Reconstroi a GroupBY
Dim cNovaClausulaGroupBY As String
Dim cCampoGroupBy As String
For i = 1 To clCamposGroupBy.Count
     If InStr(clCamposGroupBy(i), "#") > 0 Then
        cCampoGroupBy = Mid(clCamposGroupBy(i), 1, InStr(clCamposGroupBy(i), "#") - 1)
     ElseIf InStr(UCase(clCamposGroupBy(i)), " AS ") > 0 Then
        Dim nPosAS As Integer
        nPosAS = InStr(UCase(clCamposGroupBy(i)), " AS ")
        
        cCampoGroupBy = Mid(clCamposGroupBy(i), 1, nPosAS - 1)
     ElseIf InStr(clCamposGroupBy(i), " ") > 0 Then
        cCampoGroupBy = Mid(clCamposGroupBy(i), 1, InStr(clCamposGroupBy(i), " ") - 1)
     Else
        cCampoGroupBy = clCamposGroupBy(i)
     End If
     cNovaClausulaGroupBY = cNovaClausulaGroupBY & cCampoGroupBy & IIf(i < clCamposGroupBy.Count, ",", "")
Next
If Len(Trim(cQueryTotalizadoraOpcional)) = 0 Then
    Dim nPosGroupBy As Integer
    nPosGroupBy = InStr(LCase(cQuerySum), "group by")
    If nPosGroupBy = 0 Then
        cQueryTotais = "select " & cCampoSumarizados & vbCrLf & cQuerySum
    Else
        'cQuerySum = Mid(cQuerySum, 1, nPosGroupBy - 1)
        cQueryTotais = "select " & cCampoSumarizados & vbCrLf & Mid(cQuerySum, 1, nPosGroupBy - 1)
    End If
Else
    cQueryTotais = cQueryTotalizadoraOpcional
End If

If Len(Trim(cNovaClausulaGroupBY)) > 0 Then
    'Dim nPosGroupBy As Integer
    nPosGroupBy = InStr(cQuerySum, "group by")
    If nPosGroupBy > 0 Then
       cQuerySum = Mid(cQuerySum, 1, nPosGroupBy - 1)
    End If
End If
Dim cClausulasWhereFiltrosAdicionais As String

cClausulasWhereFiltrosAdicionais = BI_MontarClausulasFiltroAdicionais(cQuery, rstFiltrosAdicionais)

If nOrdem = 2 Then
    cNovaClausulaGroupBY = 2
End If

cQuerySum = "select " & Replace(cNovaClausulaFrom, "#", " ") & " , " & cCampoSumarizados & vbCrLf & cQuerySum & vbCrLf & IIf(Not bSumarizarAutomaticante, "group by " & cNovaClausulaGroupBY, "") & vbCrLf & "ORDER by " & cNovaClausulaGroupBY

If Trim(cClausulasWhereFiltrosAdicionais) <> "" Then
    cQuerySum = Replace(UCase(cQuerySum), "WHERE", "WHERE " & UCase(cClausulasWhereFiltrosAdicionais) & " AND ")
    cQueryTotais = Replace(UCase(cQueryTotais), "WHERE", "WHERE " & UCase(cClausulasWhereFiltrosAdicionais) & " AND ")
End If

BI_PrepararQuery = cQuerySum & "!#!" & cQueryTotais

Exit Function
skdjskj:
MsgBox Err.Description
 
'Resume Next
End Function
Function BI_MontarClausulasFiltroAdicionais(cQueryPrincipal As String, rstFiltrosAdicionais As ADODB.Recordset) As String
On Error GoTo sjdksjk
Dim cQuery As String
Dim cCampo As String
Dim cCampoCompleto As String
Dim cValores As String
Dim clCampos As New Collection
Dim clColecaoCamposIgualdade As New Collection
Dim clColecaoCamposNegacao As New Collection
 Dim cConteudoAtual As String
'where alias.campo1 in (v1,v2,vn) and not alias.campo1 in (v1,v2,vn)

If rstFiltrosAdicionais.RecordCount > 0 Then
   rstFiltrosAdicionais.MoveFirst
   While Not rstFiltrosAdicionais.EOF
         For i = 0 To rstFiltrosAdicionais.Fields.Count - 1
            If Not rstFiltrosAdicionais.Fields(i).Name Like "*_Op*" Then
                If Len(Trim(rstFiltrosAdicionais.Fields(i).Value)) > 0 Then
                    cCampo = rstFiltrosAdicionais.Fields(i).Name
                    
                    If Not BI_LocalizarNaColecao(clCampos, cCampo) Then
                       clCampos.Add cCampo
                    End If
                    cValores = Replace(rstFiltrosAdicionais.Fields(i).Value, "'", "")
                    If rstFiltrosAdicionais.Fields(i - 1).Value = "=" Then
                        If Not BI_ColecaoItemExiste(clColecaoCamposIgualdade, cCampo) Then
                           clColecaoCamposIgualdade.Add "'" & cValores & "'", cCampo
                        Else
                           cConteudoAtual = clColecaoCamposIgualdade(cCampo)
                           clColecaoCamposIgualdade.Remove (cCampo)
                           clColecaoCamposIgualdade.Add cConteudoAtual & ",'" & cValores & "'", cCampo
                        End If
                    Else
                        If Not BI_ColecaoItemExiste(clColecaoCamposNegacao, cCampo) Then
                           clColecaoCamposNegacao.Add "'" & cValores & "'", cCampo
                        Else
                           cConteudoAtual = clColecaoCamposNegacao(cCampo)
                           clColecaoCamposNegacao.Remove (cCampo)
                           clColecaoCamposNegacao.Add cConteudoAtual & ",'" & cValores & "'", cCampo
                        End If
                    End If
                End If
            End If
         Next
         rstFiltrosAdicionais.MoveNext
   Wend
   'Dim vrCampo As Variant
   For i = 1 To clColecaoCamposIgualdade.Count
        cCampo = Trim(BI_PegarNomeCompletoCampo(cQueryPrincipal, clCampos(i)))
        
        If InStr(cCampo, " ") > 0 Then
           cCampo = Mid(cCampo, 1, InStr(cCampo, " ") - 1)
        End If
        
        cQuery = cQuery & IIf(Trim(cQuery) <> "", " and ", "") & cCampo & " in (" & clColecaoCamposIgualdade(clCampos(i)) & ")"
   Next
   
   For i = 1 To clColecaoCamposNegacao.Count
        cCampo = BI_PegarNomeCompletoCampo(cQueryPrincipal, clCampos(i))
        
        If InStr(cCampo, " ") > 0 Then
           cCampo = Mid(cCampo, 1, InStr(cCampo, " ") - 1)
        End If
        
        cQuery = cQuery & IIf(Trim(cQuery) <> "", " and ", "") & " not " & cCampo & " in (" & clColecaoCamposNegacao(clCampos(i)) & ")"
   Next
   
   
End If

BI_MontarClausulasFiltroAdicionais = cQuery

Exit Function
sjdksjk:
MsgBox Err.Description
 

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

clColecao.Item (cItem)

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
     
     nPos = InStr(cNomeCampoMarcado, " AS ")
     If nPos = 0 Then
        nPos = InStr(cNomeCampoMarcado, " ")
     Else
        nPos = nPos + 3
     End If
     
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
Dim vrCampos As Variant

vrCampos = Split(cNomeCampo, ",")

Set clCampoFrom = BI_PegarCamposClausulaSelect(cQuery)


For i = 1 To clCampoFrom.Count
    For j = 0 To UBound(vrCampos)
        If InStr(UCase(clCampoFrom(i)), " " & UCase(vrCampos(j))) > 0 Then
           cNomeCampoCompleto = cNomeCampoCompleto & IIf(Len(Trim(cNomeCampoCompleto)) > 0, ",", "") & clCampoFrom(i)
        End If
    Next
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
   cRetorno = "01/" & Month(Date) & "/" & Year(Date)
ElseIf cTipoCampo = "DF" Then
       cRetorno = Day(CDate("01/" & IIf(Month(Date) = 12, 1, Month(Date) + 1) & "/" & Year(Date)) - 1) & "/" & Month(Date) & "/" & Year(Date)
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

Set rstTmp = BI_DAO.GerarResultSet("select * from BI_Template where id=" & nCodigoTemplate)

Set BI_ListarTemplate = rstTmp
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

Function BI_getDAO() As DAO_DinnamuS.Conexao

Set BI_getDAO = BI_DAO

End Function

Function BI_Filtros_Adicionais(idTemplate As Integer, idTemplateSalvo As Integer) As ADODB.Recordset
On Error GoTo sdkjsk

Set BI_Filtros_Adicionais = BI_DAO.GerarResultSet("select tsf.* from BI_Template_Salvos ts inner join BI_Template_Salvos_Filtros tsf on ts.id=tsf.id_template_salvo where  ts.id=" & idTemplateSalvo)

'BI_Filtros_Adicionais = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function
Function IniciarDataInicialFinalPadrao() As Boolean
On Error GoTo sdkjskdj






sdkjskdj:
MsgBox Err.Description
Exit Function
End Function


Function BI_SalvarFiltros_Adicionais(idTemplate As Integer, rstFiltros As ADODB.Recordset, idTemplateSalvo As Integer) As Boolean
On Error GoTo sdkjskdj

If rstFiltros.RecordCount > 0 Then
   rstFiltros.MoveFirst
   Dim cSQL As String
   Dim Campo_OP As String, Campo_Nome As String, Campo_Valor As String, Campo_Linha As String
   If BI_DAO.ExecutaSQL("delete from BI_Template_Salvos_Filtros where id_template_salvo=" & idTemplateSalvo) Then
        While Not rstFiltros.EOF
                  For i = 0 To rstFiltros.Fields.Count - 1
                      If (i + 1) Mod 2 = 0 Then
                         If Len(Trim(rstFiltros.Fields(i).Value)) > 0 Then
                            Campo_Nome = rstFiltros.Fields(i).Name
                            Campo_Valor = rstFiltros.Fields(i).Value
                            cSQL = "INSERT INTO BI_Template_Salvos_Filtros(id, id_template_salvo, Campo_OP, Campo_Nome, Campo_Valor, Campo_Linha) VALUES " & _
                            "(" & BI_DAO.GerarNovoCodigoTabela(BI_DAO.GetObjetoConexao.ConnectionString, "BI_Template_Salvos_Filtros") & ", " & _
                            idTemplateSalvo & ", '" & Campo_OP & "', '" & Campo_Nome & "', '" & Campo_Valor & "', " & rstFiltros.AbsolutePosition & ")"
                        
                            If Not BI_getDAO.ExecutaSQL(cSQL) Then Exit Function
                        End If
                      Else
                         Campo_OP = rstFiltros.Fields(i).Value
                      End If
                  Next
                  rstFiltros.MoveNext
        Wend
   End If
End If


BI_SalvarFiltros_Adicionais = True

Exit Function

sdkjskdj:
MsgBox Err.Description

End Function
Function BI_AlterarNomeTemplate(idTemplateSalvo As Integer, nomeTemplateSalvo As String) As Boolean
On Error GoTo dkfjdk
Dim cSQL As String

cSQL = "update BI_Template_Salvos set nome='" & nomeTemplateSalvo & "' where ID=" & idTemplateSalvo

If Not BI_getDAO.ExecutaSQL(cSQL) Then Exit Function

BI_AlterarNomeTemplate = True


Exit Function

dkfjdk:
MsgBox Err.Description


End Function
Function BI_ExcluirTemplate(idTemplateSalvo As Integer) As Boolean
On Error GoTo dkfjdk
Dim cSQL As String

cSQL = "delete BI_Template_Salvos where ID=" & idTemplateSalvo

If Not BI_getDAO.ExecutaSQL(cSQL) Then Exit Function

BI_ExcluirTemplate = True


Exit Function

dkfjdk:
MsgBox Err.Description


End Function


Function BI_GravarTemplate(rstTemplate As ADODB.Recordset, cCampo As String, rstFiltro As ADODB.Recordset, idTemplateSalvo As Integer, nomeTemplateSalvo As String) As Boolean
On Error GoTo dkfjdk

If BI_getDAO.IniciarTransaction Then
    If BI_GravarTemplate_Acao(rstTemplate, cCampo, rstFiltro, idTemplateSalvo, nomeTemplateSalvo) Then
        BI_GravarTemplate = BI_getDAO.GravarTransacao
    Else
        BI_getDAO.DefazerTransacao
    End If
End If

Exit Function
dkfjdk:
MsgBox Err.Description

End Function


Function BI_GravarTemplate_Acao(rstTemplate As ADODB.Recordset, cCampo As String, rstFiltro As ADODB.Recordset, idTemplateSalvo As Integer, nomeTemplateSalvo As String) As Boolean
On Error GoTo dkfjdk
Dim cDimensoes As String
Dim cSQL As String

cDimensoes = BI_PegarNomeCompletoCampo(rstTemplate.Fields("queryprincipal").Value, cCampo)

If BI_TemplatesSalvos(idTemplateSalvo).RecordCount = 0 Then
   
   idTemplateSalvo = BI_getDAO.GerarNovoCodigoTabela(BI_getDAO.GetObjetoConexao.ConnectionString, "BI_Template_Salvos")
   
   cSQL = "INSERT INTO BI_Template_Salvos (ID, ID_Template, Nome, Dimensoes) VALUES " & _
            "(" & idTemplateSalvo & _
            "," & rstTemplate.Fields("id").Value & ",'" & nomeTemplateSalvo & "','" & cDimensoes & "')"
Else
  cSQL = "update BI_Template_Salvos set nome='" & nomeTemplateSalvo & "',dimensoes='" & cDimensoes & "' where ID=" & idTemplateSalvo
End If

If Not BI_getDAO.ExecutaSQL(cSQL) Then Exit Function

'rstTemplate.Fields("CamposGroupBy").Value = BI_PegarNomeCompletoCampo(rstTemplate.Fields("queryprincipal").Value, cCampo)

If Not BI_SalvarFiltros_Adicionais(rstTemplate.Fields("id").Value, rstFiltro, idTemplateSalvo) Then Exit Function

'rstTemplate.UpdateBatch adAffectAllChapters

BI_GravarTemplate_Acao = True

Exit Function
dkfjdk:
MsgBox Err.Description
Resume Next
'BI_getDAO.DefazerTransacao

End Function




Function BI_CarregarFiltros_Salvos(rstFiltros As ADODB.Recordset, rstFiltrosSalvos As ADODB.Recordset) As Boolean
On Error GoTo dkfjdk

If rstFiltrosSalvos.RecordCount > 0 Then
   rstFiltrosSalvos.MoveFirst
   Dim cCampo_Op As String
   Dim cCampo_Nome As String
   Dim cCampo_Valor As String
   Dim nCampo_Linha As Integer
   nCampo_Linha = 0
   While Not rstFiltrosSalvos.EOF
         cCampo_Op = rstFiltrosSalvos.Fields("Campo_op").Value
         cCampo_Nome = rstFiltrosSalvos.Fields("Campo_Nome").Value
         cCampo_Valor = rstFiltrosSalvos.Fields("Campo_Valor").Value
         If nCampo_Linha <> rstFiltrosSalvos.Fields("Campo_Linha").Value Then
             nCampo_Linha = rstFiltrosSalvos.Fields("Campo_Linha").Value
             rstFiltros.AddNew
         End If
         rstFiltros.Fields(cCampo_Nome & "_op").Value = cCampo_Op 'iif(trim(cCampo_Op)="","=","
         rstFiltros.Fields(cCampo_Nome).Value = cCampo_Valor
         rstFiltros.UpdateBatch adAffectAllChapters
         rstFiltrosSalvos.MoveNext
         
   Wend

End If

BI_CarregarFiltros_Salvos = True

Exit Function
dkfjdk:
MsgBox Err.Description
  
End Function

Function BI_IniciarUI_RstFiltro(nIDTemplate As Integer, cCampos As String, idTemplateSalvo As Integer, rstFiltrosDefinidos As ADODB.Recordset) As ADODB.Recordset
On Error GoTo dskjdkjs
Dim rstFiltros As New ADODB.Recordset
'Dim rstTemplate As New ADODB.Recordset

'set rstTemplate = BI_ListarTemplate(nid
Dim vrCampos As Variant
Dim cNomeCampo As String
Dim cNomeCampoQuery As String
Dim nPosEspaco As Integer
vrCampos = Split(cCampos, ",")
If rstFiltros.State = 0 Then
    Set rstFiltros = New ADODB.Recordset
    Set clNomeCamposQuery = New Collection
    For i = 0 To UBound(vrCampos)
        nPosEspaco = InStr(vrCampos(i), " ")
        If nPosEspaco > 0 Then
            cNomeCampo = Trim(Mid(Trim(vrCampos(i)), nPosEspaco))
            cNomeCampoQuery = Trim(Left(vrCampos(i), nPosEspaco - 1))
        Else
            cNomeCampo = vrCampos(i)
            NomeCampoQuery = vrCampos(i)
        End If
        
        clNomeCamposQuery.Add cNomeCampoQuery, cNomeCampo & "0"
        
        rstFiltros.Fields.Append cNomeCampo & "_Op", adVarChar, 3
        rstFiltros.Fields.Append cNomeCampo, adVarChar, 100
    Next
    
    rstFiltros.Open , , adOpenStatic, adLockOptimistic
    
    BI_CarregarFiltros nIDTemplate, rstFiltros, idTemplateSalvo, rstFiltrosDefinidos
End If

Set BI_IniciarUI_RstFiltro = rstFiltros

Exit Function
dskjdkjs:
MsgBox Err.Description

End Function

Function BI_CarregarFiltros(IdBi As Integer, rstFiltrosAtual As ADODB.Recordset, idTemplateSalvo As Integer, rstFiltrosDefinidos As ADODB.Recordset) As Boolean
On Error GoTo dkfjdk
Dim rstFiltrosSalvos As New ADODB.Recordset

If idTemplateSalvo = 0 Then
   BI_IniciarFiltrosVazio rstFiltrosAtual, rstFiltrosDefinidos
Else
    Set rstFiltrosSalvos = BI_Filtros_Adicionais(IdBi, idTemplateSalvo)

    BI_CarregarFiltros_Salvos rstFiltrosAtual, rstFiltrosSalvos
End If
    

BI_CarregarFiltros = True


Exit Function
dkfjdk:
MsgBox Err.Description
End Function



Function BI_IniciarFiltrosVazio(rstFiltros As ADODB.Recordset, rstFiltrosDefinidosAnteriormente As ADODB.Recordset) As Boolean
On Error GoTo dkfjdk
If rstFiltrosDefinidosAnteriormente.State = 0 Then
    rstFiltros.AddNew
    For i = 0 To rstFiltros.Fields.Count - 1
        If rstFiltros.Fields(i).Name Like "*_Op*" Then
            rstFiltros.Fields(i).Value = ""
        End If
    Next
Else
    If rstFiltrosDefinidosAnteriormente.RecordCount > 0 Then
       rstFiltrosDefinidosAnteriormente.MoveFirst
       Dim cCampo As String
       While Not rstFiltrosDefinidosAnteriormente.EOF
                rstFiltros.AddNew
                For i = 0 To rstFiltrosDefinidosAnteriormente.Fields.Count - 1
                     cCampo = rstFiltrosDefinidosAnteriormente.Fields(i).Name
                     If BI_BuscarCampoNoRst(rstFiltros, cCampo) Then
                        rstFiltros.Fields(cCampo).Value = rstFiltrosDefinidosAnteriormente.Fields(cCampo).Value
                     End If
                Next
                rstFiltrosDefinidosAnteriormente.MoveNext
       Wend
    End If
End If

BI_IniciarFiltrosVazio = True

Exit Function
dkfjdk:
MsgBox Err.Description

End Function



Function BI_AjustarUI_Grid(dbg As DataGrid) As Boolean
On Error GoTo sdkjskj

For i = 0 To dbg.Columns.Count - 1
    If dbg.Columns(i).Caption Like "*_Op*" Then
        dbg.Columns(i).Caption = ""
        dbg.Columns(i).Width = 500
        dbg.Columns(i).Alignment = dbgCenter
    Else
        dbg.Columns(i).Width = 4500
    End If
    dbg.Columns(i).Button = True
Next

BI_AjustarUI_Grid = True

Exit Function
sdkjskj:
MsgBox Err.Description

End Function
Function BI_TemplatesSalvos_Por_Visao(idVisao As Integer) As ADODB.Recordset
On Error GoTo sdkjskj


Set BI_TemplatesSalvos_Por_Visao = BI_getDAO.GerarResultSet("select * from BI_Template_Salvos where id_template=" & IIf(idVisao = 0, "id_template", idVisao))


Exit Function
sdkjskj:
MsgBox Err.Description

End Function

Function BI_TemplatesSalvos(idTemplate As Integer) As ADODB.Recordset
On Error GoTo sdkjskj


Set BI_TemplatesSalvos = BI_getDAO.GerarResultSet("select * from BI_Template_Salvos where ID=" & idTemplate)


Exit Function
sdkjskj:
MsgBox Err.Description

End Function
Function BI_TemplateSalvos_PorNome(cNomeTemplate As String, ID As Integer) As ADODB.Recordset
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = BI_DAO.GerarResultSet("select * from BI_Template_salvos where nome='" & cNomeTemplate & "'" & IIf(ID > 0, " and id<>" & ID, ""))

Set BI_TemplateSalvos_PorNome = rstTmp
Exit Function
skdjskj:
MsgBox Err.Description

End Function



Function BI_BuscarCampoNoRst(rstTmp As ADODB.Recordset, cCampo As String) As Boolean
On Error GoTo sdjskdjk

For i = 0 To rstTmp.Fields.Count - 1
    If rstTmp(i).Name = cCampo Then
       BI_BuscarCampoNoRst = True
       Exit Function
    End If
Next


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function BI_LocalizarNaColecao(clColecao As Collection, cTexto As String) As Boolean
On Error GoTo sdkjsk

For i = 1 To clColecao.Count
    If clColecao(i) = cTexto Then
        BI_LocalizarNaColecao = True
        Exit Function
    End If
Next

Exit Function
sdkjsk:
MsgBox Err.Description
End Function
