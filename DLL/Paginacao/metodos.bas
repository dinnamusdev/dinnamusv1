Attribute VB_Name = "metodos"
Public Function Inicializar_Parametros() As Boolean
On Error GoTo dkfjdk

If Not PreparaQuery() Then Exit Function

If Not DefinirVariaveisDeControle() Then Exit Function

Inicializar_Parametros = True

Exit Function
dkfjdk:
MsgBox Err.Description
End Function
Private Function PreparaQuery() As Boolean
On Error GoTo slkdjskdj

Dim nPosFrom As Integer, nTotRegistros As Integer
nPosFrom = InStr(UCase(c_Query), "FROM")

c_Query_Contagem = "SELECT COUNT(*) AS TotalRegistos " + Mid(UCase(c_Query), nPosFrom)
c_Query_Preparada = "SELECT TOP X * " + Mid(UCase(c_Query), nPosFrom)


PreparaQuery = True

Exit Function
slkdjskdj:
MsgBox Err.Description
End Function
Private Function CapturarUltimoValorChavePrimariaTabela() As Boolean
On Error GoTo skdjskj
Dim cQueryVerificacao  As String

cQueryVerificacao = Replace(c_Query_Preparada, "TOP X", "TOP 1") & " ORDER BY " & c_CampoChavePrimaria & " DESC"

nUltimoValorChavePrimaria_Tabela = dDao.GerarResultSet(cQueryVerificacao).Fields(c_CampoChavePrimaria)

CapturarUltimoValorChavePrimariaTabela = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Private Function DefinirVariaveisDeControle() As Boolean
On Error GoTo skdjsk

nTotalRegistro = dDao.GerarResultSet(c_Query_Contagem)!TotalRegistos

nNumeroDePaginas = Round(nTotalRegistro / nRegistrosPorPaginas, 0)

If nTotalRegistro Mod nRegistrosPorPaginas <> 0 Then
   nNumeroDePaginas = nNumeroDePaginas + 1
End If

DefinirVariaveisDeControle = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Public Function PaginarRegistros(nTipoPaginacao As Integer) As ADODB.Recordset
On Error GoTo skdjsk
'nTipoPaginacao  ( 1 - Avanca / 2 - Volta )
Dim cQueryPaginar As String
Dim rstTmp As New ADODB.Recordset
cQueryPaginar = Replace(c_Query_Preparada, "TOP X", "TOP " & nRegistrosPorPaginas)

If nUltimoValorChavePrimaria > 0 Then
   If nTipoPaginacao = 1 Then
      cQueryPaginar = cQueryPaginar & IIf(InStr(UCase(cQueryPaginar), "WHERE") = 0, " WHERE ", " AND ") & c_CampoChavePrimaria & " > " & nUltimoValorChavePrimaria
   Else
      cQueryPaginar = cQueryPaginar & IIf(InStr(UCase(cQueryPaginar), "WHERE") = 0, " WHERE ", " AND ") & c_CampoChavePrimaria & " >= " & nUltimoValorChavePrimaria - nRegistrosPorPaginas
   End If
End If

'cQueryPaginar = cQueryPaginar & " ORDER BY " & c_CampoChavePrimaria

'Set rstTmp = dDao.GerarResultSet(cQueryPaginar)

rstTmp.Open cQueryPaginar, dDao.GetObjetoConexao, adOpenKeyset, adLockOptimistic, adCmdTableDirect
                
With rstTmp
     If .RecordCount > 0 Then
        '.Sort = c_CampoChavePrimaria & " ASC"
        If nTipoPaginacao = 1 Then
           .MoveLast
        Else
           .MoveFirst
        End If
        nUltimoValorChavePrimaria = .Fields(c_CampoChavePrimaria)
     End If
     .MoveFirst
End With

Set PaginarRegistros = rstTmp

Exit Function
skdjsk:
MsgBox Err.Description
End Function

