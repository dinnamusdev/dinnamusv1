Attribute VB_Name = "Module1"
Public nLargura_Form_Grid As Long
Public nAltura_Form_Grid As Long


Public bJaCarregouForm As Boolean
Public clRegistroSelecionado As Collection
Public clListaValoresDistintosFiltro As New Collection
Public cTextoBuscaPadrao As String
Public nIndiceBuscaPadrao As Integer
Public cQuery_Grid As String
Public clColuna_Grid As New Collection
Public clBusca_Grid As New Collection
Public dDaoDinnamus As DAO_DinnamuS.Conexao
Public rstTmp As ADODB.Recordset
Public bNaoExibirMSG_Inicial_Grid  As Boolean
Public bExibirFiltro As Boolean

Public Function Pesquisar(ByVal nIndiceCampoBusca As Integer, ByVal cValorBusca As String, Optional cTextoBusca2 As String) As Boolean
On Error GoTo skdjsk

Dim bBusca As New c_Grid_Busca
Set bBusca = clBusca_Grid(nIndiceCampoBusca + 1)
If ValidarValorDeBusca(cValorBusca, bBusca.TipoCampo) Then
    Dim cString As String
    Dim cStringBusca As String
'    cStringBusca = IIf(InStr(cQuery_Grid, "WHERE") = 0, " WHERE ", " AND ") & bBusca.NomeCampo & " " & bBusca.OperadorBusca & " '" & cValorBusca & IIf(UCase(bBusca.OperadorBusca) = "LIKE", "%'", "'")
    cValorBusca = Replace(Replace(cValorBusca, Chr(34), ""), Chr(39), "")
    
    cString = PrepararStringBusca(cQuery_Grid, bBusca, cValorBusca, cTextoBusca2)
    
    Set rstTmp = dDaoDinnamus.GerarResultSet(cString)
Else
    MsgBox "O campo recebe somente valores " & bBusca.TipoCampo, vbExclamation, "Informação inválida"
End If
    
Pesquisar = True

Exit Function
skdjsk:
MsgBox Err.Description & "- Pesquisar"

End Function
Private Function PrepararStringBusca(ByVal cStringSql As String, bBusca As c_Grid_Busca, cTextoBusca As String, Optional cTextoBusca2 As String) As String
On Error GoTo akjsdkas
Dim cStringBusca As String
Dim cStringRetorno As String
Dim nPosClausulaWhere As Long
Dim cStringMarcacao As String
cStringSql = UCase(cStringSql)

nPosClausulaWhere = InStr(cStringSql, "WHERE")
If Len(Trim(cTextoBusca2)) = 0 Then
   cStringBusca = bBusca.NomeCampo & " " & bBusca.OperadorBusca & " '" & cTextoBusca & IIf(UCase(bBusca.OperadorBusca) = "LIKE", "%'", "'")
Else
   cStringBusca = bBusca.NomeCampo & " " & bBusca.OperadorBusca & " '" & cTextoBusca & "' AND '" & cTextoBusca2 & "' "
End If

If nPosClausulaWhere > 0 Then
   cStringRetorno = Replace(cStringSql, "WHERE", " WHERE " & cStringBusca & " AND ")
Else
   cStringMarcacao = RetornaClausula_DeMarcacao(cStringSql)
   cStringRetorno = Replace(cStringSql, cStringMarcacao, "WHERE " & cStringBusca & " " & cStringMarcacao)
End If

PrepararStringBusca = cStringRetorno

Exit Function
akjsdkas:
MsgBox Err.Description

End Function
Private Function RetornaClausula_DeMarcacao(ByVal cStringSql As String) As String
On Error GoTo sdkjskj
Dim clTmp As New Collection
Dim vrDados As Variant
Dim cClausula As String

cStringSql = UCase(cStringSql)

cStringSql = Replace(Replace(cStringSql, "GROUP BY", "GROUP.BY"), "ORDER BY", "ORDER.BY")

vrDados = Split(cStringSql, " ")

For i = 0 To UBound(vrDados) - 1
    cClausula = UCase(vrDados(i))
    If cClausula = "GROUP.BY" Or cClausula = "ORDER.BY" Or cClausula = "HAVING" Or cClausula = "UNION" Or cClausula = "COMPUTE" Then
       clTmp.Add Replace(cClausula, ".", " ")
       Exit For
    End If
Next

RetornaClausula_DeMarcacao = IIf(clTmp.Count > 0, clTmp(1), "")

Exit Function
sdkjskj:
MsgBox Err.Description & " - RetornaClausula_DeMarcacao"
End Function
Private Function ValidarValorDeBusca(cValorBusca As String, cTipoCampo As String) As Boolean
On Error GoTo skdjskjk

If UCase(cTipoCampo) = "NUMERICOS" Then
   If Not IsNumeric(cValorBusca) Then Exit Function
End If

ValidarValorDeBusca = True

Exit Function
skdjskjk:
MsgBox Err.Description & " - ValidarValorDeBusca"


End Function
Public Function DefinirLayout_Grid() As Boolean
On Error GoTo sdkjskj
    
Dim cColuna As New c_Grid_Colunas
With frm_c_Grid
    For i = 0 To .dbgResultado.Columns.Count - 1
        Set cColuna = RetornaColuna(i + 1)
        If cColuna.Nome <> "" Then
            .dbgResultado.Columns(i).Caption = cColuna.Nome
            .dbgResultado.Columns(i).Width = cColuna.Tamanho
            If Len(Trim(cColuna.Mascara)) > 0 Then
               .dbgResultado.Columns(i).NumberFormat = cColuna.Mascara
            End If
            .dbgResultado.Columns(i).Alignment = IIf(cColuna.Alinhamento = 0, MSDataGridLib.AlignmentConstants.dbgLeft, cColuna.Alinhamento)
            .dbgResultado.Columns(i).Button = bExibirFiltro
            .cmdRemoverFiltro.Visible = bExibirFiltro
            .dbgResultado.Columns(i).Visible = True
        Else
            .dbgResultado.Columns(i).Visible = False
        End If
        
    Next
End With
        

DefinirLayout_Grid = True
    
Exit Function
sdkjskj:
MsgBox Err.Description & " - DefinirLayout_Grid"
 
End Function
Function RetornaColuna(nIndice As Integer) As c_Grid_Colunas
On Error GoTo sdkjsk


Set RetornaColuna = clColuna_Grid(nIndice)

Exit Function
sdkjsk:

Set RetornaColuna = New c_Grid_Colunas


End Function

Public Function InicializarValoresDistintos(cNomeColuna As String) As Boolean
On Error GoTo dfjdfkjkdk
Dim rstTmp_Copia As ADODB.Recordset
Dim clValoresDistintos As New Collection

Set rstTmp_Copia = rstTmp.Clone

rstTmp_Copia.Sort = cNomeColuna

With rstTmp_Copia
        
     If .RecordCount > 0 Then
        Dim cValor As Variant
        .MoveFirst
        cValor = IIf(IsNull(.Fields(cNomeColuna)), "", .Fields(cNomeColuna))
        clValoresDistintos.Add cValor
        While Not .EOF
                   
                   If cValor <> .Fields(cNomeColuna) Then
                      clValoresDistintos.Add IIf(IsNull(.Fields(cNomeColuna).Value), "", .Fields(cNomeColuna).Value)
                      cValor = .Fields(cNomeColuna)
                   End If
                  .MoveNext
        Wend
        clListaValoresDistintosFiltro.Add clValoresDistintos, cNomeColuna
     End If
End With


rstTmp_Copia.Close
Set clValoresDistintos = Nothing
Set rstTmp_Copia = Nothing

InicializarValoresDistintos = True

Exit Function
dfjdfkjkdk:
MsgBox Err.Description & "- InicializarValoresDistintos"

End Function


Function FiltrarResultSet(cNomeColuna As String, clListaValoresSelecionados As Collection) As Boolean
On Error GoTo sdkjsk

Dim rstTmp_Filtrado As ADODB.Recordset
Dim cStringFiltro As String
For i = 1 To clListaValoresSelecionados.Count
    cStringFiltro = cStringFiltro & cNomeColuna & "='" & clListaValoresSelecionados(i) & "'" & IIf(clListaValoresSelecionados.Count > 1 And i < clListaValoresSelecionados.Count, " OR ", "")
Next

rstTmp.Filter = cStringFiltro


FiltrarResultSet = True

Exit Function
sdkjsk:
MsgBox Err.Description & " - FiltrarResultSet"
End Function

Public Function ResetarListaValoresDistintos() As Boolean
On Error GoTo skdsjk

If clListaValoresDistintosFiltro.Count > 0 Then
    For i = clListaValoresDistintosFiltro.Count To 1
        clListaValoresDistintosFiltro.Remove (i)
    Next
End If



Exit Function

skdsjk:
MsgBox Err.Description & "- ResetarListaValoresDistintos"

End Function


Public Function PreencherComboBusca() As Boolean
On Error GoTo skdjaskjd

Dim bBusca As New c_Grid_Busca
frm_c_Grid.cbCampo.Clear
If clBusca_Grid.Count > 0 Then
    frm_c_Grid.frmBusca.Visible = True
    For i = 1 To clBusca_Grid.Count
        Set bBusca = clBusca_Grid(i)
        frm_c_Grid.cbCampo.AddItem (bBusca.Caption)
        If UCase(bBusca.OperadorBusca) = "BETWEEN" Then
           frm_c_Grid.cbCampo.ItemData(i - 1) = i
        End If
    Next
Else
    frm_c_Grid.frmBusca.Visible = False
End If

PreencherComboBusca = True

Exit Function
skdjaskjd:
MsgBox Err.Description
End Function



