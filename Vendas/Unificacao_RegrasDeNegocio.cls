VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RegrasDeNegocio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Private rstNotasUnificadas As ADODB.Recordset
Private dDaoRegraDeNegocio As DAO_DinnamuS.Conexao


Public Function Unificacao_ListarCotacoesPendentes(dData As Date, clCotacoes As Collection) As ADODB.Recordset
On Error GoTo SDSKJ


Dim cStringComplementar As String
For i = 1 To clCotacoes.Count
    cStringComplementar = cStringComplementar & clCotacoes(i) & IIf(i < clCotacoes.Count And clCotacoes.Count > 1, ",", "")
Next

Set Unificacao_ListarCotacoesPendentes = dDaoRegraDeNegocio.GerarResultSet("select codigo,valor from dadosorc where data='" & Format(dData, "mm/dd/yy") & "' and isnull(recebido,'')='N' and isnull(feito,'')='N'" & IIf(Len(Trim(cStringComplementar)) > 0, " and not codigo in ( " & cStringComplementar & " ) ", ""))


Exit Function
SDSKJ:
MsgBox Err.Description
End Function


Public Function Unificacao_ListaDadosCotacoes_Itens(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo SDSKJ


Set Unificacao_ListaDadosCotacoes_Itens = dDaoRegraDeNegocio.GerarResultSet("select IO.* from itensorc io inner join dadosorc do on do.codigo=io.codigo where IO.codigo =" & nCodigoVenda & " and isnull(do.recebido,'')='N' and isnull(do.feito,'')='N'")


Exit Function
SDSKJ:
MsgBox Err.Description

End Function

Public Function Unificacao_ListaDadosCotacoes(clCotacoes As Collection) As ADODB.Recordset
On Error GoTo SDSKJ


Dim cStringFiltro As String

For i = 1 To clCotacoes.Count
    cStringFiltro = cStringFiltro & IIf(i > 1, ",", "") & clCotacoes(i)
Next


Set Unificacao_ListaDadosCotacoes = dDaoRegraDeNegocio.GerarResultSet("select do.codigo,do.vendedor, isnull(sum(io.total),0) ValorBruto , isnull(max(do.Desconto),0) Desconto , isnull(sum(io.total),0) -  isnull(max(do.Desconto),0)  ValorLiquido   from itensorc io inner join dadosorc do on do.codigo=io.codigo where IO.codigo in(" & cStringFiltro & ") and isnull(do.recebido,'')='N' and isnull(do.feito,'')='N' group by do.codigo,do.vendedor")


Exit Function
SDSKJ:
MsgBox Err.Description

End Function


Public Function Unificacao_VerificarExistenciaCotacao(nCodigoCotacao As Long) As Boolean
On Error GoTo jdkasjdka

Dim clCotacao As New Collection

clCotacao.Add nCodigoCotacao

If Unificacao_ListaDadosCotacoes(clCotacao).RecordCount > 0 Then
   Unificacao_VerificarExistenciaCotacao = True
End If

Exit Function
jdkasjdka:
MsgBox Err.Description
End Function

Private Function Unificacao_NotasUnificadas_Preparar() As Boolean
On Error GoTo kdfjfdkjk

Set rstNotasUnificadas = New ADODB.Recordset

With rstNotasUnificadas
    With .Fields
         .Append "CodigoNota", adBigInt
         .Append "Vendedor", adVarChar, 200
         .Append "ValorBruto", adCurrency
         .Append "Desconto", adCurrency
         .Append "ValorLiquido", adCurrency
    End With
    .Open , , adOpenStatic, adLockBatchOptimistic
End With

Unificacao_NotasUnificadas_Preparar = True

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Listar() As ADODB.Recordset
On Error GoTo kdfjfdkjk

Set Unificacao_NotasUnificadas_Listar = rstNotasUnificadas

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Excluir(nCodigoNota As Long) As Boolean
On Error GoTo kdfjfdkjk

If Unificacao_NotasUnificadas_Pesquisar(nCodigoNota) Then
   rstNotasUnificadas.Delete
End If

Unificacao_NotasUnificadas_Excluir = True


Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function
Public Function Unificacao_NotasUnificadas_Pesquisar(nCodigoNota As Long) As Boolean
On Error GoTo kdfjfdkjk

With rstNotasUnificadas
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("CodigoNota=" & nCodigoNota)
        If Not .EOF Then
           Unificacao_NotasUnificadas_Pesquisar = True
        End If
     End If
End With

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Incluir(nuNotaUnificacao As Entidade) As Boolean

On Error GoTo kdfjfdkjk

With rstNotasUnificadas
     .AddNew
     !CodigoNota = nuNotaUnificacao.CodigoNota
     !Desconto = nuNotaUnificacao.Desconto
     !Vendedor = nuNotaUnificacao.Vendedor
     !ValorBruto = nuNotaUnificacao.ValorBruto
     !ValorLiquido = nuNotaUnificacao.ValorLiquido
End With


Unificacao_NotasUnificadas_Incluir = True

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Inicializar_Class(dDaoRN As DAO_DinnamuS.Conexao) As Boolean
On Error GoTo kjskdjsk

Set dDaoRegraDeNegocio = dDaoRN

If Not Unificacao_NotasUnificadas_Preparar() Then Exit Function

Inicializar_Class = True

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function

Public Function ConexaoDAO() As DAO_DinnamuS.Conexao
On Error GoTo dkjskj

Set ConexaoDAO = dDaoUnificacao

Exit Function
dkjskj:
MsgBox Err.Description
End Function


