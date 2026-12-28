Attribute VB_Name = "Declaracaoes"

Public nTotalRegistro As Long, nNumeroDePaginas As Long, nRegistrosPorPaginas As Integer, nUltimoValorChavePrimaria As Long, nUltimoValorChavePrimaria_Tabela As Long
Public nPaginaAtual As Long

Public c_Query_Preparada As String, c_CampoChavePrimaria As String, c_Query_Contagem As String, c_Query As String
Public dDao As New DAO_DinnamuS.Conexao
Public rstDados As New ADODB.Recordset

