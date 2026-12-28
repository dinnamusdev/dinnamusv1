Attribute VB_Name = "Module1"
Sub Teste()

Dim ct As New cartaofidelidade

Dim dDaoTeste As New DAO_DinnamuS.Conexao

dDaoTeste.AbrirConexaoUniversal True

ct.ConsultarCliente 1, 2, "Gerente", "CARTÃO ACUMULADOR DE PONTOS"

'Debug.Print ct.CalcularPontuacao(10563)

'Debug.Print ct.AcumularVenda(dDaoTeste, 999, 10)



End Sub
