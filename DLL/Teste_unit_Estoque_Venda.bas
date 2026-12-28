Attribute VB_Name = "Module1"
Sub teste()
Dim e_estoque As New EstoqueDinnamuS
Dim dDao As New DAO_DinnamuS.Conexao

dDao.AbrirConexaoUniversal True

Debug.Print e_estoque.Iniciar(dDao)






End Sub
