Attribute VB_Name = "TESTE_UNIT"
Sub teste()
Set dDaoDinnamus = New DAO_DinnamuS.Conexao

dDaoDinnamus.InicializaConexao "FILE NAME=CNXDINNAMUS.CNX"

Dim C_GRID_TESTE As New c_Grid
Dim cgc_Colunas As New c_Grid_Colunas
Dim cgc_Busca As New c_Grid_Busca
Dim clColunas As New Collection
Dim clBusca As New Collection

cgc_Colunas.Nome = "Cliente"
cgc_Colunas.Tamanho = 2500
clColunas.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Data"
cgc_Colunas.Tamanho = 1300
cgc_Colunas.Mascara = "dd/MM/yyyy"
clColunas.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Vendedor"
cgc_Colunas.Tamanho = 2200
clColunas.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Valor"
cgc_Colunas.Tamanho = 1500
cgc_Colunas.Mascara = "##,##0.00 "
cgc_Colunas.Alinhamento = MSDataGridLib.AlignmentConstants.dbgRight

clColunas.Add cgc_Colunas
Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Codigo"
cgc_Colunas.Tamanho = 1000
clColunas.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Loja"
cgc_Colunas.Tamanho = 1000
clColunas.Add cgc_Colunas



Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Nome Cliente"
cgc_Busca.NomeCampo = "DO.CLIENTE"
cgc_Busca.OperadorBusca = "LIKE"

clBusca.Add cgc_Busca


Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Data"
cgc_Busca.NomeCampo = "DO.DATA"
cgc_Busca.OperadorBusca = "BETWEEN"
cgc_Busca.Mascara = "99/99/99"
clBusca.Add cgc_Busca



Dim cStringSql As String
cStringSql = "SELECT DO.CLIENTE,DO.DATA,V.NOME ,DO.TOTALBRUTO,DO.CODIGO,DO.LOJA" & _
"    FROM DADOSORC DO " & _
"        INNER JOIN VENDEDOR V " & _
"            ON V.CODIGO=DO.CODVENDEDOR AND DO.LOJA=V.LOJA " & _
"    WHERE DO.FEITO='N' " & _
"    ORDER BY DO.CODIGO"





Debug.Print C_GRID_TESTE.Inicializa(dDaoDinnamus, cStringSql, clColunas, "Procurar Clientes", 7500, 10000, True, clBusca)

Debug.Print C_GRID_TESTE.Exibir_Form("27/03/08", 1, True).Count

Debug.Print C_GRID_TESTE.Exibir_Form("TESTE", 0, False).Count

Debug.Print C_GRID_TESTE.Finaliza()


End Sub

Public Function ConsultarCliente_Nome_Inicializa() As Boolean
On Error GoTo kdfjdkfj
Dim clDados As New Collection
Dim clBusca As New Collection
Dim clColuna As New Collection
Dim bBusca As New Metodos_Aux.c_Grid_Busca
Dim cColunas As New Metodos_Aux.c_Grid_Colunas
Dim bRetorno As Boolean
Dim nCodigoLoja As Integer
Dim C_GRID_TESTE As New c_Grid
nCodigoLoja = 1
Set dDaoDinnamus = New DAO_DinnamuS.Conexao

dDaoDinnamus.InicializaConexao "FILE NAME=CNXDINNAMUS.CNX"


With cColunas
    .Nome = "Codigo Cliente"
    .Tamanho = 500
End With

clColuna.Add cColunas

Set cColunas = New Metodos_Aux.c_Grid_Colunas

With cColunas
    .Nome = "Nome Cliente"
    .Tamanho = 3000
End With

clColuna.Add cColunas


bRetorno = C_GRID_TESTE.Inicializa(dDaoDinnamus, "select codigo,nome,endereco from clientes where loja=" & nCodigoLoja & " order by nome", clColuna, "Localizar Cliente", 6000, 6000, False)

Debug.Print "Primeiro"
Debug.Print C_GRID_TESTE.Exibir_Form("FERNAN", 0, False).Count
Debug.Print "Segundo"
bRetorno = C_GRID_TESTE.Inicializa(dDaoDinnamus, "select codigo,nome,endereco from clientes where loja=" & nCodigoLoja & " order by nome", clColuna, "Localizar Cliente", 6000, 6000, False)
Debug.Print C_GRID_TESTE.Exibir_Form("ammms", 0, False).Count
Debug.Print "Finalizando"
Debug.Print C_GRID_TESTE.Finaliza()

ConsultarCliente_Nome_Inicializa = bRetorno

Exit Function
kdfjdkfj:
MsgBox Err.Description
Resume Next
End Function


Function teste2()
Dim ma As New Metodos_Auxiliares
Dim dao As New DAO_DinnamuS.Conexao
Debug.Print ma.Inicializar_DAO(dao)
End Function

Function Teste3()
Dim maCapturarValores As New CapturaValores
Dim clDados As New Collection

maCapturarValores.AddCampo "Número de Parcelas ...:", "", "###", "1", eValor
maCapturarValores.AddNovaLinha
maCapturarValores.AddCampo "Data Primeiro Vencto..:", "99/99/99", "dd/mm/yyyy", CStr(Date), eData
maCapturarValores.Iniciar "aaaaaaaaa", 1000, 2000
maCapturarValores.Exibir



End Function


Function Teste_CapturaCheques()
Dim chCapCheque As New CapturarCheques
Dim dDaoCapCheque As New DAO_DinnamuS.Conexao


Debug.Print chCapCheque.CapturarCheques_AddCheque(100, Date + 30)
Debug.Print chCapCheque.CapturarCheques_AddCheque(200, Date + 60)
Debug.Print chCapCheque.CapturarCheques_AddCheque(300, Date + 90)
Debug.Print dDaoCapCheque.InicializaConexao("FILE NAME=CNXDINNAMUS.CNX")

Debug.Print chCapCheque.CapturarCheques_Iniciar(dDaoCapCheque, 1, "Capturar Cheques - Orçamento", 4000, 3000)

Dim rstTmp_Retorno As ADODB.Recordset

Set rstTmp_Retorno = chCapCheque.CapturarCheques_Exibir("Fernando Zoé", "111.222.333-44")

Debug.Print rstTmp_Retorno.RecordCount

chCapCheque.CapturarCheques_SetarRecordSet rstTmp_Retorno

Set rstTmp_Retorno = chCapCheque.CapturarCheques_Exibir("CLIENTE DE TESTE", "123.456.789-00")



Debug.Print chCapCheque.CapturarCheques_Finalizar

Set chCapCheque = Nothing

End Function

Public Function CapturarValores_Codigo_Sequencial(cMensagemTopo As String) As Collection
On Error GoTo kdjskj

Dim maCapturarValores As New CapturaValores
maCapturarValores.Iniciar "aaaaaaaaa", 1000, 2000
maCapturarValores.AddCampo "Número de Parcelas ...:", "", "###", "1", eValor
maCapturarValores.AddNovaLinha
maCapturarValores.AddCampo "Data Primeiro Vencto..:", "99/99/99", "dd/mm/yyyy", CStr(Date), eData

maCapturarValores.Exibir

Exit Function
kdjskj:
MsgBox Err.Description
End Function

