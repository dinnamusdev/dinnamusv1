Attribute VB_Name = "Unificacao_UI"
Function ConsultarCliente_UI(cTipoBusca As String, cValorBusca As String) As Collection
On Error GoTo kdfjdkfj
Dim clDados As New Collection

If cTipoBusca = "Nome" Then
  Set clDados = ConsultarCliente_Nome(cValorBusca)
End If

Set ConsultarCliente_UI = clDados

Exit Function
kdfjdkfj:
MsgBox Err.Description
End Function


Public Function ConsultarCliente_Nome_Inicializa(nCodigoLoja As Integer) As Boolean
On Error GoTo kdfjdkfj
Dim clDados As New Collection

Dim bBusca As New Metodos_Aux.c_Grid_Busca
Dim cColunas As New Metodos_Aux.c_Grid_Colunas
Dim clBuscas As New Collection
Dim clColunas As New Collection

Dim BRetorno As Boolean

With cColunas
    .Nome = "Codigo"
    .Tamanho = 1500
End With

clColunas.Add cColunas

Set cColunas = New Metodos_Aux.c_Grid_Colunas

With cColunas
    .Nome = "Nome Cliente"
    .Tamanho = 5500
End With

clColunas.Add cColunas

With bBusca
     .Caption = "Nome do Cliente"
     .NomeCampo = "Nome"
     .OperadorBusca = "LIKE"
End With

clBuscas.Add bBusca

BRetorno = maGrid_Cliente.Inicializa(dDaoUnificacao_Obj(), "select codigo,nome from clientes where loja=" & nCodigoLoja & " order by nome", clColunas, clBuscas, "Localizar Cliente", 7500, 7500)
'bRetorno = maGrid_Cliente.Inicializa(dDaoUnificacao_Obj(), "select codigo,nome from clientes where loja=" & nCodigoLoja & " order by nome", clColuna, clBusca, "Localizar Cliente", 7500, 7500)

ConsultarCliente_Nome_Inicializa = BRetorno

Exit Function
kdfjdkfj:
MsgBox Err.Description

End Function


Public Function ConsultarCliente_Nome(cTextoBusca As String) As Collection
On Error GoTo kdfjdkfj

Dim clDadosBuscaCliente As New Collection

If Not ConsultarCliente_Nome_Inicializa(n_CodigoLoja) Then
    MsgBox "Não inicializou o grid de consulta", vbExclamation
    Exit Function
End If
 
Set clDadosBuscaCliente = maGrid_Cliente.Exibir_Form(cTextoBusca, 0, False)

Set ConsultarCliente_Nome = clDadosBuscaCliente

Exit Function
kdfjdkfj:
MsgBox Err.Description
End Function


Public Function ConsultarCotacao_Inicializar(nCodigoLoja As Integer) As Boolean
On Error GoTo jskjkd
Dim BRetorno As Boolean

Dim cgc_Colunas As New c_Grid_Colunas
Dim cgc_Busca As New c_Grid_Busca
Dim clColunas_GridCotacao As New Collection
Dim clBusca_GridCotacao As New Collection

cgc_Colunas.Nome = "Cliente"
cgc_Colunas.Tamanho = 2500
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Data"
cgc_Colunas.Tamanho = 1300
cgc_Colunas.Mascara = "dd/MM/yyyy"
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Vendedor"
cgc_Colunas.Tamanho = 2200
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Valor"
cgc_Colunas.Tamanho = 1500
cgc_Colunas.Mascara = "##,##0.00 "
cgc_Colunas.Alinhamento = MSDataGridLib.AlignmentConstants.dbgRight
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Codigo"
cgc_Colunas.Tamanho = 1000
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Loja"
cgc_Colunas.Tamanho = 1000
clColunas_GridCotacao.Add cgc_Colunas



Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Nome Cliente"
cgc_Busca.NomeCampo = "DO.CLIENTE"
cgc_Busca.OperadorBusca = "LIKE"

clBusca_GridCotacao.Add cgc_Busca


Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Data"
cgc_Busca.NomeCampo = "DO.DATA"
cgc_Busca.OperadorBusca = "BETWEEN"
cgc_Busca.Mascara = "99/99/99"
clBusca_GridCotacao.Add cgc_Busca



Dim cStringSql As String
cStringSql = "SELECT DO.CLIENTE,DO.DATA,V.NOME ,DO.TOTALBRUTO,DO.CODIGO,DO.LOJA" & _
"    FROM DADOSORC DO " & _
"        INNER JOIN VENDEDOR V " & _
"            ON V.CODIGO=DO.CODVENDEDOR AND DO.LOJA=V.LOJA " & _
"    WHERE DO.FEITO='N' AND DO.LOJA=" & nCodigoLoja & _
"    ORDER BY DO.CODIGO"





BRetorno = maGrid_Cotacoes.Inicializa(dDaoUnificacao_Obj(), cStringSql, clColunas_GridCotacao, clBusca_GridCotacao, "COTAÇÕES PENDENTES", 7500, 10000)

    ConsultarCotacao_Inicializar = BRetorno

Exit Function
jskjkd:
MsgBox Err.Description
End Function
