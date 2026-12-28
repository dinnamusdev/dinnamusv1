Attribute VB_Name = "Module1"
Sub Unitario()
Dim TesteUI As New Unificacao_BR.UI
Debug.Print TesteUI.Inicializar_UI(1)



End Sub

Sub Unit_2()
    
    Dim ma As New Metodos_Auxiliares
    Dim dao As New DAO_DinnamuS.Conexao
    dao.InicializaConexao "FILE NAME = CNXDINNAMUS.CNX"
    Debug.Print ma.Inicializar_DAO(dao)
    
End Sub
