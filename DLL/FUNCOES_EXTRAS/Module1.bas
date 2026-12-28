Attribute VB_Name = "Module1"
Public Function teste()
Dim funcoes2 As New FUNCOES_EXTRAS.MetodosDeNegocio
 
Dim pProduto As New Produto
Set pProduto = funcoes2.ConsultarProdutos(1, "1010000774", True, 2, 0, , , 1, False)

Debug.Print pProduto.CP_Nome & " " & pProduto.IG_NomeCor & pProduto.IG_CodTam

'Set pProduto = clRetorno(1)


End Function

Public Function testefila()


Dim fila As New filaenvio
Dim filaenvio As New FilaEnvioArquivo

filaenvio.Data = CDate(Date & " " & Time)
filaenvio.IDRegistro = 9999
filaenvio.NomeArquvo = "c:\nota2.txt"
filaenvio.NomeModulo = "transferencia"
filaenvio.cl_FilaEnvioTransmitir.Add CDate(Date & " " & Time), 1, "fernandozoe@ig.com.br"
filaenvio.cl_FilaEnvioTransmitir.Add CDate("01/01/01"), 2, "fernandozoe@hotmail.com"
fila.ColocarNaFila filaenvio


End Function

Public Function TesteImpressora()

        Dim iteste As New Impressoras
        Dim pImpressora As Printer
        Set pImpressora = iteste.ImpressorasDisponiveis(1)
        Debug.Print pImpressora.DeviceName
        
End Function


Public Function TesteIde()
'Dim id_din As New FUNCOES_EXTRAS.MetodosDeNegocio

'Debug.Print id_din.IdentificarVendedorDinnamuS(2)

End Function



Public Function TesteBuscaCliente()

Dim teste As New LocalizarClientes

Debug.Print teste.Localizar("", "CODIGO").Nome

End Function

Public Function testelocalizararq()
Dim lslistaarq As New ManipularArquivos

lslistaarq.ListarArquivos True
End Function

Public Function TesteSolicitacao()
Dim solic As New Solicitacao
'solic.SolicitarTransmissaoEnvio 10, 103
solic.Consultar_SolicitacaoTransmissaoEnvio 1, 103
End Function
