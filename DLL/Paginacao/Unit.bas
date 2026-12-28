Attribute VB_Name = "unit"
Sub teste()
Dim pg As New PaginacaoDados.Paginar
Dim dDaoDinnamuS As New DAO_DinnamuS.Conexao
Dim nTotalPaginas As Long


Debug.Print dDaoDinnamuS.AbrirConexaoUniversal()
Dim RstRetorno As New ADODB.Recordset
Debug.Print pg.Inicializar(dDaoDinnamuS, "select * from tbl_imoveis_2 where codigo >66000", "Codigo", 100)

nTotalPaginas = pg.NumeroDePaginas()

For i = 1 To nTotalPaginas
    Set RstRetorno = pg.Paginar_Proximo()
    RstRetorno.Sort = "codigo"
    Debug.Print "Inicio Pagina de dados : " & i
    While Not RstRetorno.EOF
          Debug.Print RstRetorno!codigo
          RstRetorno.MoveNext
    Wend
    If nTotalPaginas >= 14 Then
       Debug.Print "65"
    End If
    Debug.Print "Fim Pagina de dados : " & i & " - Foram Lidos " & RstRetorno.RecordCount
    
Next


End Sub

