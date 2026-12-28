Attribute VB_Name = "Teste_Unitario"
Sub teste()
Dim dDaoDin As New DAO_DinnamuS.Conexao
Dim vVenda As New Venda.VendaDinnamuS

dDaoDin.AbrirConexaoUniversal True

vVenda.Iniciar dDaoDin

Debug.Print vVenda.ProcessarVenda(385, 2, "Orçamento", "1314508172913", 3, 1)

dDaoDin.FechaConexaoUniversal , True

End Sub
