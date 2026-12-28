Attribute VB_Name = "Module1"
Public dDaoDinnamuS As New DAO_DinnamuS.Conexao
Public rstFormaPagamentoVenda As New ADODB.Recordset
Public rstItensDevolvidos  As New ADODB.Recordset
Public rstItensVendidos  As New ADODB.Recordset
Public rstParcelasFormaDePagamento  As New ADODB.Recordset
Public rstDadosCartao  As New ADODB.Recordset
Public rstLoja As New ADODB.Recordset
Public rstDadosVenda  As New ADODB.Recordset
Public eEstoque As New EstoqueDinnamuS


