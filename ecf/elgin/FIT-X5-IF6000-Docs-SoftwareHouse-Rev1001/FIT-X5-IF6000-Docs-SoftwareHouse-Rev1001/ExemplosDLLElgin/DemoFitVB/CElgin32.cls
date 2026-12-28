VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CElgin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Description = "Classe referente as funções da Dll Elgin32"
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Fecha aberta pela DLL                                           //
'// Função: FechaPortaSerial() as Integer                                      //
'// Parametros:                                                                //
'//   Sem parametros                                                           //
'//                                                                            //
'// Retorno:                                                                   //
'//   1: Porta fechada com sucesso                                             //
'//   0: Erro ao fechar a porta.                                               //
'//                                                                            //
'//****************************************************************************//
Public Function FechaPortaSerial() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_FechaPortaSerial
    FechaPortaSerial = iRetorno
End Function
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Abre porta serial definida no arquico Elgin.ini               //
'// Função: AbrePortaSerial() as Integer                                       //
'// Parametros:                                                                //
'//   Sem parametros                                                           //
'//                                                                            //
'// Retorno:                                                                   //
'//   1: Porta aberta com sucesso                                              //
'//   0: Erro ao abrir a porta.                                                //
'//                                                                            //
'//****************************************************************************//
Public Function AbrePortaSerial() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_AbrePortaSerial
    AbrePortaSerial = iRetorno
End Function
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Realiza a leitura da memória fiscal utilizando as funções MFD   //
'// Função: LeituraMemoriaFiscal(ByVal iTipoLeitura as Integer              //
'//                                ByVal strDadoInicial as String,             //
'//                                ByVal strDadofinal as String,               //
'//                                ByVal strDestino as String) As Integer      //
'// Parametros:                                                                //
'//   [IN] iTipoLeitura as Integer - flag indicando o tipo da leitura da       //
'//                                  memória fiscal:                           //
'//                                     0 - Leitura por COO                    //
'//                                     1 - Leitura por Data                   //
'//   [IN] strDadoInicial as String - Dado inicial que será usado para leitura //
'//                                   da memória fiscal (Data ou COO)          //
'//   [IN] strDadoFinal as String - Dado final que será usado para leitura da  //
'//                                 memória fiscal (Data ou COO)               //
'//   [IN] strFlagLeitura as String - Flag do tipo de leiura da memória fiscal //
'//                                 "c" - Completa                             //
'//                                 "s" - Simplificada (Leitura Padrão)        //
'//   [IN] iDestino As Integer - Define o local que será impresso a leitura:   //
'//                               0 - Impressora (Padrão)                      //
'//                               >0 - Porta serial(Gravado em um arquivo Txt) //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//         de sistema do Windows.                                             //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar no arquivo STATUS.TXT ou RETORNO.TXT.         //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function LeituraMemoriaFiscal(ByVal iTipoLeitura As Integer, _
                                        ByVal strDadoInicial As String, _
                                        ByVal strDadofinal As String, _
                                        ByVal strFlagLeitura As String, _
                                        ByVal iDestino As Integer) As Integer
    Dim iRetorno As Integer
    
    'Valida flag de leitura
    If (strFlagLeitura <> "c") Then
       strFlagLeitura = "s"
    End If
    
    If (iDestino > 0) Then
        'Leitura Serial (Grava a leitura em um arquivo)
        If (iTipoLeitura = 0) Then
            'Leitura por COO
            iRetorno = Elgin_LeituraMemoriaFiscalSerialReducao(strDadoInicial, strDadofinal, strFlagLeitura)
        Else
            'Leitura por Data
            iRetorno = Elgin_LeituraMemoriaFiscalSerialData(strDadoInicial, strDadofinal, strFlagLeitura)
        End If
    Else
        'Imprime na impressora
        If (iTipoLeitura = 0) Then
            'Leitura por COO
            iRetorno = Elgin_LeituraMemoriaFiscalReducao(strDadoInicial, strDadofinal, strFlagLeitura)
        Else
            'Leitura por Data
            iRetorno = Elgin_LeituraMemoriaFiscalData(strDadoInicial, strDadofinal, strFlagLeitura)
        End If
    End If
    
    LeituraMemoriaFiscal = iRetorno
    
End Function
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Realiza o download da memória de Fita detalhe da impressora para//
'//            um arquivo txt.                                                 //
'// Função: LeituraFitaDetalhe(ByVal strNomeArquivo As String                  //
'//                            ByVal strTipoDownload As String,                //
'//                            ByVal strDadoInicial As String,                 //
'//                            ByVal strDadoFinal As String,                   //
'//                            ByVal strUsuario As String) As Integer          //
'// Parametros:                                                                //
'//   [IN] strNomeArquivo As String - Nome do arquivo que será criado para     //
'//                                   gravar as informações da fita detalhe    //
'//   [IN] strTipoDownload As String - flag indicando o tipo da leitura da     //
'//                                    memória fiscal:                         //
'//                                      "0": download total.                  //
'//                                      "1": download por data.               //
'//                                      "2": download por COO.                //
'//   [IN] strDadoInicial as String - Dado inicial que será usado para leitura //
'//                                   da memória fiscal (Data ou COO)          //
'//   [IN] strDadoFinal as String - Dado final que será usado para leitura da  //
'//                                 memória fiscal (Data ou COO)               //
'//   [IN] strUsuario As String - Número de ordem do proprietário da ECF.      //
'//                               Ex.: "1", "2"                                //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function LeituraFitaDetalhe(ByVal strNomeArquivo, _
                                   ByVal strTipoDownload As String, _
                                   ByVal strDadoInicial As String, _
                                   ByVal strDadofinal As String, _
                                   ByVal strUsuario As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_DownloadMFD(strNomeArquivo, strTipoDownload, strDadoInicial, strDadofinal, strUsuario)
    LeituraFitaDetalhe = iRetorno
End Function
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Emite a leitura X                                               //
'// Função: EmiteLeituraX(ByVal strDestino As String) As Integer               //
'// Parametros:                                                                //
'//   [IN] iDestino As Integer - Define o local que será impresso a leitura:   //
'//                               0 - Impressora (Padrão)                      //
'//                               >0 - Porta serial(Gravado em um arquivo Txt) //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -1: Valor incorreto para o parâ
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function EmiteLeituraX(ByVal iDestino As Integer) As Integer
    Dim iRetorno As Integer
    
    If (iDestino <= 0) Then
        iRetorno = Elgin_LeituraX()
    Else
        iRetorno = Elgin_LeituraXSerial()
    End If
        
    EmiteLeituraX = iRetorno
    
End Function
'//****************************************************************************//
'// Data: 08/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Emite a Redução Z na impressora. Permite ajustar o relógio      //
'//            interno da impressora em até 5 minutos.                         //
'// Função: EmiteReducaoZ(ByVal strData As String,                             //
'//                       ByVal strHora As String) As Integer                  //
'// Parametros:                                                                //
'//   [IN] strData As String - Data atual da impressora no formato ddmmaa ou   //
'//                            dd/mm/aa, dd/mm/aaaa ou dd/mm/aa                //
'//   [IN] strHora As String - Hora a ser alterada no formato hhmmss ou        //
'//                            hh:mm:ss.                                       //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function EmiteReducaoZ(ByVal strData As String, ByVal strHora As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_ReducaoZ(strData, strHora)
    EmiteReducaoZ = iRetorno
End Function

'//****************************************************************************//
'// Data: 11/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status da impressora                                 //
'// Função: VerificaStatusImpressora(ByRef iACK As Integer,                    //
'//                                  ByRef iST1 As Integer,                    //
'//                                  ByRef iST2 As Integer) As Integer         //
'// Parametros:                                                                //
'//   [OUT] iACK As Integer - Byte indicativo de recebimento do comando pela   //
'//                           impressora:                                      //
'//                             iACK = 06 - Recebido com sucesso               //
'//                             iACK = 21 - Falaha no recebimento              //
'//   [OUT] iST1 As Integer - Byte inciativo com os e status da impressora     //
'//   [OUT] iST2 As Integer - Byte inciativo com os e status da impressora     //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusImpressora(ByRef iACK As Integer, ByRef iST1 As Integer, ByRef iST2 As Integer) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_VerificaEstadoImpressora(iACK, iST1, iST2)
    VerificaStatusImpressora = iRetorno
End Function
'//****************************************************************************//
'// Data: 15/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status do cupom                                      //
'// Função: VerificaStatusCupom(ByRef strNumCaixa As String,                   //
'//                             ByRef strNumCupom As String,                   //
'//                             ByRef strHora As String,                       //
'//                             ByRef strData As String,                       //
'//                             ByRef strSubtotal As String,                   //
'//                             ByRef strGrandeTotal As String,                //
'//                             ByRef strQtdItens As String                    //
'// Parametros:                                                                //
'//   [OUT] strNumCaixa as string - número da ECF em uma loja(número do caixa) //
'//   [OUT] strNumCupom as string - número do ultimo cupom emitido (COO)       //
'//   [OUT] strHota as string - hora em que o cupom foi aberto                 //
'//   [OUT] strData as string - data em que o cupom foi aberto                 //
'//   [OUT] strSubtotal as string - subtotal do cupom                          //
'//   [OUT] strGrandeTotal as string - grande total da impressora              //
'//   [OUT] strQtdItens as string - quantidades de itens emitido no cupom      //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusCupom(ByRef strNumCaixa As String, _
                                    ByRef strNumCupom As String, ByRef strHora As String, _
                                    ByRef strData As String, ByRef strSubtotal As String, _
                                    ByRef strGrandeTotal As String, ByRef strQtdItens As String) As Integer
    Dim iRetorno As Integer
    Dim strDataHora As String
    
    'Pega o número do ECF (número do caixa)
    strNumCaixa = Space(4)
    iRetorno = Elgin_NumeroCaixa(strNumCaixa)
    'Pega o número do Cupom
    strNumCupom = Space(6)
    iRetorno = Elgin_NumeroCupom(strNumCupom)
    'Pega a data e a hora do ultimo documento
    strDataHora = Space(12)
    iRetorno = Elgin_DataHoraUltimoDocumentoMFD(strDataHora)
    'Pega Subtotal
    strSubtotal = Space(14)
    iRetorno = CapturaSubTotal(strSubtotal)
    'Pega grande total
    strGrandeTotal = Space(18)
    iRetorno = Elgin_GrandeTotal(strGrandeTotal)
    'Pega a quantidade de intens vendidos no ultimo cupom
    iRetorno = VerificaStatusNumItens(strQtdItens)
    
    strTipoDocumento = "Informação não disponível"
    
    strData = Mid(strDataHora, 1, 6)
    strHora = Mid(strDataHora, 7, 6)
        
    VerificaStatusCupom = iRetorno
End Function

'//****************************************************************************//
'// Data: 15/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status das aliquotas                                 //
'// Função: VerificaStatusAliquotas(ByRef strAliquotas As String) As Integer   //
'// Parametros:                                                                //
'//   [OUT] strAliquotas As String - status das aliquotas                      //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusAliquotas(ByRef strAliquotas As String) As Integer
    Dim iRetorno As Integer
    'iRetorno = Elgin_VerificaAliquotasIss(strAliquotas)
    'iRetorno = Elgin_VerificaIndiceAliquotasIss(strAliquotas)
    
    
    iRetorno = Elgin_RetornoAliquotas(strAliquotas)

    VerificaStatusAliquotas = iRetorno
End Function
'//****************************************************************************//
'// Data: 07/12/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status das aliquotas de ISS                          //
'// Função: VerificaStatusAliquotasISS(ByRef strAliquotas As String) As Integer//
'// Parametros:                                                                //
'//   [OUT] strAliquotas As String - status das aliquotas de ISS               //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusAliquotasISS(ByRef strAliquotas As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_VerificaAliquotasIss(strAliquotas)
    VerificaStatusAliquotasISS = iRetorno
End Function
'//****************************************************************************//
'// Data: 07/12/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o indice das aliquotas de ISS                          //
'// Função: VerificaIndicesAliquotasISS(ByRef strIndices As String) As Integer //
'// Parametros:                                                                //
'//   [OUT] strIndices As String - indices das aliquotas de ISS                //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaIndicesAliquotasISS(ByRef strIndices As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_VerificaIndiceAliquotasIss(strIndices)
    VerificaIndicesAliquotasISS = iRetorno
End Function
'//****************************************************************************//
'// Data: 07/12/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica os totalizadores não fiscais                           //
'// Função: VerificaTotalizadoresNaoFiscais(strTotalizadores) As Integer       //
'// Parametros:                                                                //
'//   [OUT] strTotalizadores As String - totalizadores não fiscais cadastrados //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaTotalizadoresNaoFiscais(ByRef strTotalizadores As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_VerificaTotalizadoresNaoFiscaisMFD(strTotalizadores)
    VerificaTotalizadoresNaoFiscais = iRetorno
End Function
'//****************************************************************************//
'// Data: 15/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status das formas de pagamentos                      //
'// Função: VerificaStatusFormasPagamento(ByRef strFormasPagamento As String)  //
'//                                       As Integer                           //
'// Parametros:                                                                //
'//   [OUT] strFormasPagamento As String - status das formas de pagamentos     //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusFormasPagamento(ByRef strFormasPagamento As String) As Integer
    Dim iRetorno As Integer
    
    'iRetorno = Elgin_VerificaFormasPagamentoMFD(strFormasPagamento)
    iRetorno = Elgin_VerificaFormasPagamento(strFormasPagamento)

    VerificaStatusFormasPagamento = iRetorno
End Function

'//****************************************************************************//
'// Data: 15/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o valor de troco do dia                                //
'// Função: VerificaStatusTroco(ByRef strTroco As String) As Integer           //
'// Parametros:                                                                //
'//   [OUT] strTroco As String - valor de troco do dia                         //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusTroco(ByRef strTroco As String) As Integer
    Dim iRetorno As Integer
    
    iRetorno = Elgin_TotalDiaTroco(strTroco)

    VerificaStatusTroco = iRetorno
End Function
'//****************************************************************************//
'// Data: 16/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o status dos comprovantes não fiscais                  //
'// Função: VerificaStatusCNFs(ByRef strTotalVendasNFs As String,              //
'//                            ByRef strTotalAcrescimos As String,             //
'//                            ByRef strTotalDescontos As String,              //
'//                            ByRef strTotalCancelados As String) As Integer  //
'// Parametros:                                                                //
'//   [OUT] strTotalVendasNFs As String - valor total das vendas não fiscais   //
'//   [OUT] strTotalAcrescimos As String - valor total dos acréscimos dados nas//
'//                                        vendas não fiscais                  //
'//   [OUT] strTotalDescontos As String - valor total dos acréscimos dados nas //
'//                                       vendas não fiscais                   //
'//   [OUT] strTotalCancelados As String - valor total dos cupons não fiscais  //
'//                                        cancelados                          //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusCNFs(ByRef strTotalVendasNFs As String, _
                                   ByRef strTotalAcrescimos As String, _
                                   ByRef strTotalDescontos As String, _
                                   ByRef strTotalCancelados As String) As Integer
    Dim iRetorno As Integer
    Dim strTotalizadores As String
    strTotalizadores = Space(889)
    
    iRetorno = Elgin_VerificaTotalizadoresParciaisMFD(strTotalizadores)
    strTotalVendasNFs = Mid(strTotalizadores, 406, 210)
    strTotalDescontos = Mid(strTotalizadores, 636, 14)
    strTotalAcrescimos = Mid(strTotalizadores, 650, 14)
    strTotalCancelados = Mid(strTotalizadores, 664, 14)
    
    VerificaStatusCNFs = iRetorno
End Function
'//****************************************************************************//
'// Data: 16/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o número de itens vendido no cupom atual ou no ultimo  //
'//            cupom.                                                          //
'// Função: VerificaStatusNumItens(ByRef strNumItens As String) As Integer     //
'// Parametros:                                                                //
'//   [OUT] strNumItens As String - número de itens do cupom                   //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusNumItens(ByRef strNumItens As String) As Integer
    Dim iRetorno As Integer
    
    iRetorno = Elgin_UltimoItemVendido(strNumItens)

    VerificaStatusNumItens = iRetorno
End Function
'//****************************************************************************//
'// Data: 16/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Retorna os dados do atual propretário do ECF                    //
'// Função: VerificaStatusDadosProrietario(ByRef strNumECF As String,          //
'//                                      ByRef strNumLoja As String,           //
'//                                      ByRef strCliche As String,            //
'//                                      ByRef strCNPJ As String,              //
'//                                      ByRef strIE As String,                //
'//                                      ByRef strIM As String) As Integer     //
'// Parametros:                                                                //
'//   [OUT] strNumECF As String - número da ECF                                //
'//   [OUT] strNumLoja As String - número da loja                              //
'//   [OUT] strCliche As String - Dados do cliche do proprietário              //
'//   [OUT] strCNPJ As String - CNPJ do proprietário                           //
'//   [OUT] strIE As String - Inscrição Estadual da empresa                    //
'//   [OUT] strIM As String - Inscrição Municipal da empresa                   //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusDadosProrietario(ByRef strNumECF As String, _
                                               ByRef strNumLoja As String, _
                                               ByRef strCliche As String, _
                                               ByRef strCNPJ As String, _
                                               ByRef strIE As String, _
                                               ByRef strIM As String) As Integer
    Dim iRetorno As Integer
    'Pega o número da ECF
    iRetorno = Elgin_NumeroCaixa(strNumECF)
    'Pega o número da Loja
    iRetorno = Elgin_NumeroLoja(strNumLoja)
    'Pega os dados do cliche
    iRetorno = Elgin_ClicheProprietario(strCliche)
    'Pega o CNPJ e a Inscrição Estadual do proprietário
    iRetorno = Elgin_CGC_IE(strCNPJ, strIE)
    'Pega a inscrição municipal do proprietario
    iRetorno = Elgin_InscricaoMunicipalMFD(strIM)
    
    VerificaStatusDadosProrietario = iRetorno
End Function
'//****************************************************************************//
'// Data: 16/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Retorna os dados referentes ao ECF                              //
'// Função: VerificaStatusDadosECF(ByRef strMarca As String,                   //
'//                                ByRef strModelo As String,                  //
'//                                ByRef strVersao As String,                  //
'//                                ByRef strNumSerie As String,                //
'//                                ByRef strGrandeTotal As String,             //
'//                                ByRef strNumProprietarios As String,        //
'//                                ByRef strDataSB As String,                  //
'//                                ByRef strHoraSB As String) As Integer       //
'// Parametros:                                                                //
'//   [OUT] strMarca As String - marca do ECF                                  //
'//   [OUT] strModelo As String - modelo do ECF                                //
'//   [OUT] strVersao As String - versão do software basico do ECF             //
'//   [OUT] strNumSerie As String - número de serie do ECF                     //
'//   [OUT] strGrandeTotal As String - Grande total do ECF                     //
'//   [OUT] strNumProprietarios As String - Número de proprietarios do ECF     //
'//   [OUT] strDataSB As String - Data de gravação do Software basico          //
'//   [OUT] strHoraSB As String - Hora de gravação do Software basico          //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaStatusDadosECF(ByRef strMarca As String, _
                                       ByRef strModelo As String, _
                                       ByRef strVersao As String, _
                                       ByRef strNumSerie As String, _
                                       ByRef strGrandeTotal As String, _
                                       ByRef strNumProprietarios As String, _
                                       ByRef strDataSB As String, _
                                       ByRef strHoraSB As String) As Integer
    Dim iRetorno As Integer
    Dim strTipo As String
    
    strTipo = Space(7)
    'Pega marca e modelo do ECF - não esta funcionando
    iRetorno = Elgin_MarcaModeloTipoImpressoraMFD(strMarca, strModelo, strTipo)
    'Pega a versão do software basico
    iRetorno = Elgin_VersaoFirmware(strVersao)
    'Pega o número de serie
    iRetorno = Elgin_NumeroSerie(strNumSerie)
    'Pega o grande total
    iRetorno = Elgin_GrandeTotal(strGrandeTotal)
    'Pega o número de proprietário
    iRetorno = Elgin_NumeroSubstituicoesProprietario(strNumProprietarios)
    'Pega data e hora de gravação do Software Basico
    iRetorno = Elgin_DataHoraSoftwareBasico(strDataSB, strHoraSB)

    VerificaStatusDadosECF = iRetorno
End Function
'//****************************************************************************//
'// Data: 18/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Captura a data e a hora atual do ECF                            //
'// Função: CapturaDataHoraAtual(ByRef strData As String,                      //
'//                              ByRef strHora As String) As Integer           //
'// Parametros:                                                                //
'//   [OUT] strData As String - Data atual do ECF                              //
'//   [OUT] strHora As String - Hora atual do ECF                              //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function CapturaDataHoraAtual(ByRef strData As String, ByRef strHora As String) As Integer
    Dim iRetorno As Integer
    strData = Space(10)
    strHora = Space(10)
    iRetorno = Elgin_DataHoraImpressora(strData, strHora)
    CapturaDataHoraAtual = iRetorno
End Function
'//****************************************************************************//
'// Data: 18/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Programa uma aliquota no ECF                                    //
'// Função: ProgramaAliquota(ByVal strPercentual As String,                    //
'//                          ByVal iTipo As Integer) As Integer                //
'// Parametros:                                                                //
'//   [IN] strPercentual As String - percentual da alíquota                    //
'//   [IN] iTipo As Integer - Tipo de alíquota:                                //
'//                                 0 - ICMS                                   //
'//                                 1 - ISSQN                                  //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ProgramaAliquota(ByVal strPercentual As String, ByVal iTipo As Integer) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_ProgramaAliquota(strPercentual, iTipo)
    ProgramaAliquota = iRetorno
End Function
'//****************************************************************************//
'// Data: 18/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Programa uma forma pagamento                                    //
'// Função: ProgramaFormaPagamento(ByVal strFormaPagamento As String,          //
'//                                ByVal strOperacaoTEF As String) As Integer  //
'// Parametros:                                                                //
'//   [IN] strFormaPagamento As String - nome da forma de pagamento            //
'//   [IN] strOperacaoTEF As String - flag para identificar se a forma de      //
'//                                   pagamentop ermite vinculo:               //
'//                                     0 - Não permite vinculo                //
'//                                     1 - Permite vinculo                    //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ProgramaFormaPagamento(ByVal strFormaPagamento As String, ByVal strFlagVinculado As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_ProgramaFormaPagamentoMFD(strFormaPagamento, strFlagVinculado)
    ProgramaFormaPagamento = iRetorno
End Function
'//****************************************************************************//
'// Data: 18/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Programa a forma de totalização do cupom: Arredondamento ou     //
'//            truncamento                                                     //
'// Função: ProgramaTrucamentoArredondamento(ByVal iFlag As Integer) As Integer//
'// Parametros:                                                                //
'//   [IN] iFlag as Integer - flag do tipo de totalização:                     //
'//                             0 - Arredondamento                             //
'//                             1 - Truncamento                                //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ProgramaTrucamentoArredondamento(ByVal iFlag As Integer) As Integer
    Dim iRetorno As Integer
    
    If (iFlag = 0) Then
        iRetorno = Elgin_ProgramaArredondamento()
    ElseIf (iFlag = 1) Then
        iRetorno = Elgin_ProgramaTruncamento()
    End If
    
    ProgramaTrucamentoArredondamento = iRetorno
End Function
'//****************************************************************************//
'// Data: 18/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica a forma de totalização do cupom: Arredondamento ou     //
'//            truncamento                                                     //
'// Função: CapturaFormaTotalizacao(ByRef strFlag As string) As Integer        //
'// Parametros:                                                                //
'//   [OUT] strFlag as Integer - flag do tipo de totalização:                  //
'//                               0 - Arredondamento                           //
'//                               1 - Truncamento                              //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function CapturaFormaTotalizacao(ByRef iFlag As Integer) As Integer
    Dim iRetorno As Integer
    Dim strFlag As String
    
    strFlag = Space(1)
    iRetorno = Elgin_VerificaTruncamento(strFlag)
    iFlag = CInt(strFlag)
    
    CapturaFormaTotalizacao = iRetorno
End Function
'//****************************************************************************//
'// Data: 19/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Verifica o estado do ECF                                        //
'// Função: VerificaFlagsFiscais(ByRef bCupomAberto As Boolean,                //
'//                              ByRef bPagamentoIniciado As Boolean,          //
'//                              ByRef bHorarioVerao As Boolean,               //
'//                              ByRef bReducaoZRealizada As Boolean,          //
'//                              ByRef bPermiteCancelamento As Boolean,        //
'//                              ByRef bMFDEsgotada As Boolean) As Integer     //
'// Parametros:                                                                //
'//   [OUT] bCupomAberto As Boolean - flag que indica se o cupom fiscal esta   //
'//                                   aberto                                   //
'//   [OUT] bPagamentoIniciado As Boolean - falg que indica se o cupom esta em //
'//                                         faze de fechamento de pagamento    //
'//   [OUT] bHorarioVerao As Boolean - flag que indica se a impressora esta com//
'//                                    o horário de verão ativo                //
'//   [OUT] bReducaoZRealizada As Boolean - flag que indica se a redução Z do  //
'//                                         dia ja foi realizada               //
'//   [OUT] bPermiteCancelamento As Boolean - falg que indica se pode ser      //
'//                                        realizado o cancelamento de um cupom//
'//   [OUT] bMFDEsgotada As Boolean) As Integer - memória fiscal cheia         //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VerificaFlagsFiscais(ByRef bCupomAberto As Boolean, _
                                     ByRef bPagamentoIniciado As Boolean, _
                                     ByRef bHorarioVerao As Boolean, _
                                     ByRef bReducaoZRealizada As Boolean, _
                                     ByRef bPermiteCancelamento As Boolean, _
                                     ByRef bMFDEsgotada As Boolean) As Integer
    Dim iRetorno As Integer
    Dim strFlag As String
    Dim iFlag As Integer
    
    strFlag = Space(3)
    iRetorno = Elgin_FlagsFiscaisStr(strFlag)
    If (iRetorno <> 1) Then
        strFlag = "0"
    End If
    
    iFlag = CInt(strFlag)
    
    If (iFlag And 1) Then
        bCupomAberto = True
    Else
        bCupomAberto = False
    End If
    If (iFlag And 2) Then
        bPagamentoIniciado = True
    Else
        bPagamentoIniciado = False
    End If
    If (iFlag And 4) Then
        bHorarioVerao = True
    Else
        bHorarioVerao = False
    End If
    If (iFlag And 8) Then
        bReducaoZRealizada = True
    Else
        bReducaoZRealizada = False
    End If
    If (iFlag And 32) Then
        bPermiteCancelamento = True
    Else
        bPermiteCancelamento = False
    End If
    If (iFlag And 128) Then
        bMFDEsgotada = True
    Else
        bMFDEsgotada = False
    End If
    
    VerificaFlagsFiscais = iRetorno
End Function
'//****************************************************************************//
'// Data: 22/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Programa e desprograma o horário de verão. Se a impressora já   //
'//            estiver no horário de verão o mesmo será desprogramado atrasando//
'//            o relógio em 1 (uma) hora, caso contrário será adiantado 1 (uma)//
'//            hora.                                                           //
'// Função: ProgramaHorarioVerao() As Integer                                  //
'// Parametros:                                                                //
'//   Não possui                                                               //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ProgramaHorarioVerao() As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_ProgramaHorarioVerao()
        
    ProgramaHorarioVerao = iRetorno
End Function

'//****************************************************************************//
'// Data: 12/11/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Abre o cupom fiscal no ECF                                      //
'// Função: AbreCupomFiscal(ByVal strCPF_CNPJ As String,                       //
'//                         ByVal strNomeCliente As String,                    //
'//                         ByVal strEndereco As String) As Integer            //
'// Parametros:                                                                //
'//   [IN] strCPF_CNPJ As String - CPF ou CNPJ do cliente                      //
'//   [IN] strNomeCliente As String - Nome do cliente                          //
'//   [IN] strEndereco As String - Endereço do cliente                         //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function AbreCupomFiscal(ByVal strCPF_CNPJ As String, ByVal strNomeCliente As String, ByVal strEndereco As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_AbreCupomMFD(strCPF_CNPJ, strNomeCliente, strEndereco)
        
    AbreCupomFiscal = iRetorno
End Function
'//****************************************************************************//
'// Data: 23/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Vende um item fiscal                                            //
'// Função: VendeItemFiscal(ByVal strCodProduto As String,                     //
'//                         ByVal strDescricao As String,                      //
'//                         ByVal strCodAliquota As String,                    //
'//                         ByVal strUnidade As String,                        //
'//                         ByVal strQuantidade As String,                     //
'//                         ByVal strNumCasasDecimais As String,               //
'//                         ByVal strValorUnitario As String,                  //
'//                         ByVal strTipoDesconto As String,                   //
'//                         ByVal strDesconto As String) As Integer            //
'// Parametros:                                                                //
'//   [IN] strCodProduto As String - Código do produto                         //
'//   [IN] strDescricao As String - Descrição do produto                       //
'//   [IN] strCodAliquota As String - Código da alíquota                       //
'//   [IN] strUnidade As String - Unidade de medida da quantidade do produto   //
'//   [IN] strQuantidade As String - Quantidade do produto                     //
'//   [IN] strNumCasasDecimais As String - Número de casas decimais do valor   //
'//                                        unitário                            //
'//   [IN] strValorUnitario As String - Valor unitário do produto              //
'//   [IN] strTipoDesconto As String - Tipo de desconto:                       //
'//                                     $ - desconto por valor                 //
'//                                     % - desconto por porcentagem           //
'//   [IN] strDesconto As String - Valor do desconto                           //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function VendeItemFiscal(ByVal strCodProduto As String, ByVal strDescricao As String, _
                                 ByVal strCodAliquota As String, ByVal strUnidade As String, _
                                 ByVal strQuantidade As String, ByVal strNumCasasDecimais As String, _
                                 ByVal strValorUnitario As String, ByVal strTipoDesconto As String, _
                                 ByVal strDesconto As String) As Integer
    Dim iRetorno As Integer
   
    iRetorno = Elgin_VendeItem(strCodProduto, strDescricao, strCodAliquota, _
                                  strUnidade, strQuantidade, CInt(strNumCasasDecimais), _
                                  strValorUnitario, strTipoDesconto, strDesconto)
        
    VendeItemFiscal = iRetorno
End Function
'//****************************************************************************//
'// Data: 23/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Realiza uma operação de acréscimo ou desconto em um item fiscal //
'// Função: AcrescimoDescontoItemMFD(ByVal strNumItem As String,               //
'//                                  ByVal strOperacao As String,              //
'//                                  ByVal strTipoOperacao As String,          //
'//                                  ByVal strValor As String) As Integer      //
'// Parametros:                                                                //
'//   [IN] strNumItem As String - Número do item que será emitido a operação   //
'//   [IN] strOperacao As String - Operação:                                   //
'//                                 A - Acréscimo                              //
'//                                 D - Desconto                               //
'//   [IN] strTipoOperacao As String - Tipo da operação:                       //
'//                                     $ - por valor                          //
'//                                     % - por porcentagem                    //
'//   [IN] strValor As String - Valor da operação                              //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function AcrescimoDescontoItemMFD(ByVal strNumItem As String, _
                                         ByVal strOperacao As String, _
                                         ByVal strTipoOperacao As String, _
                                         ByVal strValor As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_AcrescimoDescontoItemMFD(strNumItem, strOperacao, strTipoOperacao, strValor)
        
    AcrescimoDescontoItemMFD = iRetorno
End Function
'//****************************************************************************//
'// Data: 23/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cancela um item do cupom em aberto passando a posição desse item//
'// Função: CancelaItemGenerico(ByVal strNumItem As String) As Integer         //
'// Parametros:                                                                //
'//   [IN] strNumItem As String - Número do item que será cancelado            //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function CancelaItemGenerico(ByVal strNumItem As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_CancelaItemGenerico(strNumItem)
        
    CancelaItemGenerico = iRetorno
End Function
'//****************************************************************************//
'// Data: 23/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cancela o cupom aberto ou o ultimo cupom emitido                //
'// Função: CancelaCupom() As Integer                                          //
'// Parametros:                                                                //
'//   Não há parâmetros                                                        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function CancelaCupom() As Integer
    Dim iRetorno As Integer
    
    iRetorno = Elgin_CancelaCupom()
        
    CancelaCupom = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Realiza acrescimo ou desconto no subtotal                        //
'// Função: AlteraSubtotal(ByVal strOperacao As String,                         //
'//                        ByVal strTipoOperacao As String,                     //
'//                        ByVal strValor As String) As Integer                 //
'// Parametros:                                                                 //
'//    [IN] strOperacao As String - Operação:                                   //
'//                                     A - Acréscimo                           //
'//                                     D - Desconto                            //
'//    [IN] strTipoOperacao As String - Tipo da operação:                       //
'//                                         $ - por valor                       //
'//                                         % - por porcentagem                 //
'//    [IN] strValor As String) As Integer - Valor da operção                   //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function AlteraSubtotal(ByVal strOperacao As String, _
                               ByVal strTipoOperacao As String, _
                               ByVal strValor As String) As Integer
    Dim iRetorno As Integer
    
    iRetorno = Elgin_AcrescimoDescontoSubtotalMFD(strOperacao, strTipoOperacao, strValor)
        
    AlteraSubtotal = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Realiza o pagamento do cupom                                     //
'// Função: PagaCupom(ByVal strFormaPagamento As String, _                      //
'//                   ByVal strValor As String) As Integer                      //
'// Parametros:                                                                 //
'//    [IN] strFormaPagamento As String - Código ou nome da forma de pagamento  //
'//    [IN] strValor As String) As Integer - Valor do pagamento                 //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function PagaCupom(ByVal strFormaPagamento As String, _
                          ByVal strValor As String) As Integer
    Dim iRetorno As Integer
    
    iRetorno = Elgin_EfetuaFormaPagamento(strFormaPagamento, strValor)
        
    PagaCupom = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Captura o subtotal do cupom atual ou do ultimo cupom             //
'// Função: CapturaSubTotal(ByRef strSubTotal As String) As Integer             //
'// Parametros:                                                                 //
'//    [OUT] strSubTotal As String - Valor do subtotal do cupom                 //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function CapturaSubTotal(ByRef strSubtotal As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_SubTotal(strSubtotal)
    strSubtotal = Trim(strSubtotal)
    CapturaSubTotal = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Encerra cupom em aberto                                          //
'// Função: EncerraDocumento(ByVal strMensagem As String) As Integer            //
'// Parametros:                                                                 //
'//    [IN] strMensagem As String - Mensagem promocional para ser impressa no   //
'//                                 final do cupom                              //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function FinalizaVenda(ByVal strMensagem As String) As Integer
    Dim iRetorno As Integer

    iRetorno = Elgin_TerminaFechamentoCupom(strMensagem)

    FinalizaVenda = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Abre um cupom não fiscal não vinculado                           //
'// Função: AbreCupomNaoFiscal(ByVal strCGC As String, ByVal strNome As String, //
'//                            ByVal strEndereco As String) As Integer          //
'// Parametros:                                                                 //
'//    [IN] strCGC As String - CGC do cliente                                   //
'//    [IN] strNome As String - Nome do cliente                                 //
'//    [IN] strEndereco As String - Endereço do cliente                         //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function AbreCupomNaoFiscal(ByVal strCGC As String, ByVal strNome As String, _
                                   ByVal strEndereco As String) As Integer
    Dim iRetorno As Integer

    iRetorno = Elgin_AbreRecebimentoNaoFiscalMFD(strCGC, strNome, strEndereco)

    AbreCupomNaoFiscal = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Abre um cupom não fiscal vinculado                               //
'// Função: AbreCupomNaoFiscalVinculado(ByVal strFormaPagamento As String,      //
'//                                   ByVal strValor As String,                 //
'//                                   ByVal strNumeroCupom As String) As Integer//
'// Parametros:                                                                 //
'//    [IN] strFormaPagamento As String - Forma de pagamento realizada no cupom //
'//                                       que será gerado o vinculo             //
'//    [IN] strValor As String - Valor do cupom                                 //
'//    [IN] strNumeroCupom As String - Número do cupom a que se refere o        //
'//                                    comprovante                              //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function AbreCupomNaoFiscalVinculado(ByVal strFormaPagamento As String, ByVal strValor As String, _
                                   ByVal strNumeroCupom As String) As Integer
    Dim iRetorno As Integer

    iRetorno = Elgin_AbreComprovanteNaoFiscalVinculado(strFormaPagamento, strValor, strNumeroCupom)

    AbreCupomNaoFiscalVinculado = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Realiza a emissão de um item não fiscal                           //
'// Função: EfetuaRecebimentoNaoFiscal(ByVal strTotalizador As String,          //
'//                                    ByVal strValor As String) As Integer     //
'// Parametros:                                                                 //
'//    [IN] strTotalizador As String - Código do totalizador não fiscal         //
'//    [IN] strValor As String - Valor que será emitido no totalizador          //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function EfetuaRecebimentoNaoFiscal(ByVal strTotalizador As String, _
                                           ByVal strValor As String) As Integer
    Dim iRetorno As Integer

    iRetorno = Elgin_EfetuaRecebimentoNaoFiscalMFD(strTotalizador, strValor)

    EfetuaRecebimentoNaoFiscal = iRetorno
End Function
'//****************************************************************************//
'// Data: 24/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Realiza uma operação de acréscimo ou desconto em um item não    //
'//            fiscal                                                          //
'// Função: AcrescimoDescontoItemMFD(ByVal strNumItem As String,               //
'//                                  ByVal strOperacao As String,              //
'//                                  ByVal strTipoOperacao As String,          //
'//                                  ByVal strValor As String) As Integer      //
'// Parametros:                                                                //
'//   [IN] strNumItem As String - Número do item que será emitido a operação   //
'//   [IN] strOperacao As String - Operação:                                   //
'//                                 A - Acréscimo                              //
'//                                 D - Desconto                               //
'//   [IN] strTipoOperacao As String - Tipo da operação:                       //
'//                                     $ - por valor                          //
'//                                     % - por porcentagem                    //
'//   [IN] strValor As String - Valor da operação                              //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function AcrescimoDescontoItemNaoFiscalMFD(ByVal strNumItem As String, _
                                         ByVal strOperacao As String, _
                                         ByVal strTipoOperacao As String, _
                                         ByVal strValor As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_AcrescimoItemNaoFiscalMFD(strNumItem, strOperacao, strTipoOperacao, strValor)
        
    AcrescimoDescontoItemNaoFiscalMFD = iRetorno
End Function
'//*****************************************************************************//
'// Data: 24/01/2007                                                            //
'// Desenvolvedor: Claudio Sampaio                                              //
'//                                                                             //
'// Destrição: Realiza a emissão da segunda via do comprovante não fiscal       //
'//            vinculado                                                        //
'// Função: EmiteSegundaViaNaoFiscalVinculado() As Integer                      //
'// Parametros:                                                                 //
'//    Não há parâmetros                                                        //
'// Retorno:                                                                    //
'//   0: Erro de comunicação.                                                   //
'//   1: OK.                                                                    //
'//  -2: Parâmetro inválido na função.                                          //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório //
'//      de sistema do Windows.                                                 //
'//  -5: Erro ao abrir a porta de comunicação.                                  //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                           //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).             //
'//                                                                             //
'//*****************************************************************************//
Public Function EmiteSegundaViaNaoFiscalVinculado() As Integer
    Dim iRetorno As Integer

    iRetorno = Elgin_SegundaViaNaoFiscalVinculadoMFD()

    EmiteSegundaViaNaoFiscalVinculado = iRetorno
End Function
'//****************************************************************************//
'// Data: 24/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cancela um item do cupom em aberto passando a posição desse item//
'// Função: CancelaItemGenerico(ByVal strNumItem As String) As Integer         //
'// Parametros:                                                                //
'//   [IN] strNumItem As String - Número do item que será cancelado            //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function CancelaItemNaoFiscal(ByVal strNumItem As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_CancelaItemNaoFiscalMFD(strNumItem)
        
    CancelaItemNaoFiscal = iRetorno
End Function
'//****************************************************************************//
'// Data: 23/04/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cadastra totalizadores não fiscais na impressora                //
'// Função: NomeiaCupomNaoFiscal(ByVal iIndice as Integer,                     //
'//                              ByVal strNomeTotalizador As String) As Integer//
'// Parametros:                                                                //
'//   [IN] iIndice as Integer - Indice do que será registrado o totalizador    //
'//   [IN] strNomeTotalizador As String - Descrição do cupom não fiscal        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function NomeiaCupomNaoFiscal(ByVal iIndice As Integer, ByVal strNomeTotalizador As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_NomeiaTotalizadorNaoSujeitoIcms(iIndice, strNomeTotalizador)
        
    NomeiaCupomNaoFiscal = iRetorno
End Function

'//****************************************************************************//
'// Data: 23/04/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cadastra relatórios gerenciais na impressora                    //
'// Função: NomeiaCupomNaoFiscal(ByVal strIndice as String,                    //
'//                              ByVal strNomeRelatorio As String) As Integer  //
'// Parametros:                                                                //
'//   [IN] strIndice as String - Indice do que será registrado o totalizador   //
'//   [IN] strNomeTotalizador As String - Descrição do cupom não fiscal        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function NomeiaRelatorioGerencial(ByVal strIndice As String, ByVal strNomeRelatorio As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_NomeiaRelatorioGerencialMFD(strIndice, strNomeRelatorio)
        
    NomeiaRelatorioGerencial = iRetorno
End Function

'//****************************************************************************//
'// Data: 23/04/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Cadastra departamentos                                          //
'// Função: NomeiaCupomNaoFiscal(ByVal iIndice as Integer,                     //
'//                              ByVal strNomeDepartamento As String) As Integer//
'// Parametros:                                                                //
'//   [IN] iIndice as Integer - Indice do que será registrado o totalizador    //
'//   [IN] strNomeDepartamento As String - Descrição do cupom não fiscal       //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function NomeiaDepartamento(ByVal iIndice As String, ByVal strNomeDepartamento As String) As Integer
    Dim iRetorno As Integer
       
    iRetorno = Elgin_NomeiaDepartamento(iIndice, strNomeDepartamento)
        
    NomeiaDepartamento = iRetorno
End Function
'//****************************************************************************//
'// Data: 10/12/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Gera os arquivos RFD para o ATO OTEPE 1704                      //
'// Função: GeraRFD(ByVal strCRZ as String) As Integer                         //
'// Parametros:                                                                //
'//   [IN] strCRZ as String - Número inicial da faixa de Redução Z      //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function GeraRFD(ByVal strCRZ As String) As Integer
    Dim iRetorno As Integer
    iRetorno = RFD_ConvertedaMFD(strCRZ)
    GeraRFD = iRetorno
End Function
'//****************************************************************************//
'// Data: 16/01/2007                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Retorna o Status Estendido do equipamento                       //
'// Função: StatusEstendido(ByRef iStatus as Integer) As Integer               //
'// Parametros:                                                                //
'//   [OUT] iStatus as Integer - Status do ECF                                 //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório//
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function StatusEstendido(ByRef iStatus As Integer) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_StatusEstendidoMFD(iStatus)
    StatusEstendido = iRetorno
End Function

'//****************************************************************************//
'// Data: 17/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Abre relatório gerencial                                        //
'// Função: AbreRelatorioGerencial(ByVal strCodGerencial As String) As Integer //
'// Parametros:                                                                //
'//   [IN] strCodGerencial as String - Código do relatório gerencial           //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function AbreRelatorioGerencial(ByVal strCodGerencial As String) As Integer
    Dim iRetorno As Integer
    If (strCodGerencial = "") Then
        iRetorno = Elgin_AbreRelatorioGerencial()
    Else
        iRetorno = Elgin_AbreRelatorioGerencialMFD(strCodGerencial)
    End If
        
    AbreRelatorioGerencial = iRetorno
End Function

'//****************************************************************************//
'// Data: 17/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Usa relatório gerencial, imprime o texto do corpo do relatório  //
'// Função: UsaRelatorioGerencial(ByVal strTexto As String) As Integer         //
'// Parametros:                                                                //
'//   [IN] strTexto as String - Texto que será impresso no relatório           //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function UsaRelatorioGerencial(ByVal strTexto As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_UsaRelatorioGerencialMFD(strTexto)
    
    UsaRelatorioGerencial = iRetorno
End Function

'//****************************************************************************//
'// Data: 17/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Fecha relatório gerencial                                       //
'// Função: FechaRelatorioGerencial() As Integer                               //
'// Parametros:                                                                //
'//   -                                                                        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function FechaRelatorioGerencial() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_FechaRelatorioGerencial()
    
    FechaRelatorioGerencial = iRetorno
End Function

'//****************************************************************************//
'// Data: 19/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Gera um arquivo chamdo Retorno.txt no Path definido no Elgin.ini//
'//            com os registros do tipo 60 do sintegra                         //
'// Função: RegistrosTipo60() As Integer                                       //
'// Parametros:                                                                //
'//   -                                                                        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function RegistrosTipo60() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_RegistrosTipo60()
    
    RegistrosTipo60 = iRetorno
End Function


'//****************************************************************************//
'// Data: 19/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Gera um arquivo chamdo Retorno.txt no Path definido no Elgin.ini//
'//            com o relatório tipo 60 analítico referente a ultima redução z  //
'// Função: RelatorioTipo60Analitico() As Integer                              //
'// Parametros:                                                                //
'//   -                                                                        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function RelatorioTipo60Analitico() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_RelatorioTipo60AnaliticoMFD
        
    RelatorioTipo60Analitico = iRetorno
End Function

'//****************************************************************************//
'// Data: 19/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Gera um arquivo chamdo Retorno.txt no Path definido no Elgin.ini//
'//            com o relatório tipo 60 mestre referente a ultima redução z     //
'// Função: RelatorioTipo60Analitico() As Integer                              //
'// Parametros:                                                                //
'//   -                                                                        //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function RelatorioTipo60Mestre() As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_RelatorioTipo60Mestre
           
    RelatorioTipo60Mestre = iRetorno
End Function

'//****************************************************************************//
'// Data: 25/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Fecha cupom fiscal                                              //
'// Função: FechaCupomFiscalResumido(ByVal strFormaPagamento As String,        //
'//                                  ByVal strMensagem As String) As Integer   //
'// Parametros:                                                                //
'//   [IN] - strFormaPagamento as String - descrição ou indice da forma de     //
'//          pagamento que será usada para pagar o cupom fiscal                //
'//   [IN] - strMensagem as String - mensagem promocional que será impressa no //
'//          final do cupom fiscal                                             //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function FechaCupomFiscalResumido(ByVal strFormaPagamento As String, ByVal strMensagem As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_FechaCupomResumido(strFormaPagamento, strMensagem)
           
    FechaCupomFiscalResumido = iRetorno
End Function

'//****************************************************************************//
'// Data: 25/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Retorna o ultimo o erro do ultimo comando executado pela ECF    //
'// Função: RetornoImpressora(ByVal iCodErro As Integer, ByVal strMensagemErro //
'//                           As String) As Integer                            //
'// Parametros:                                                                //
'//   [OUT] - iCodErro as Integer - Código do erro                             //
'//   [OUT] - strMensagemErro as String - Mensagem do erro ocorrido            //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function RetornoImpressora(ByRef iCodErro As Integer, ByRef strMensagemErro As String) As Integer
    Dim iRetorno As Integer
    Dim iCodigo As Integer
    
    iRetorno = Elgin_RetornoImpressora(iCodigo, strMensagemErro)
    
    iCodErro = iCodigo
           
    RetornoImpressora = iRetorno
End Function

'//****************************************************************************//
'// Data: 25/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Imprime texto livre em cupom não fiscal                         //
'// Função: UsaComprovanteNãoFiscal(ByVal strTexto As String) As Integer       //
'// Parametros:                                                                //
'//   [IN] - strTexto as String - Texto que será impresso no cupom não fiscal  //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function UsaComprovanteNaoFiscal(ByVal strTexto As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_UsaComprovanteNaoFiscalVinculado(strTexto)
           
    UsaComprovanteNaoFiscal = iRetorno
End Function

'//****************************************************************************//
'// Data: 25/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Estorna comprovante nao fiscal vinculado                        //
'// Função: EstornoNaoFiscalVinculado(ByVal strCGC As String,                  //
'//         ByVal strNome As String, ByVal strEndereco As String) As Integer   //
'// Parametros:                                                                //
'//   [IN] - strCGC as String - CGC ou CPF do consumidor                       //
'//   [IN] - strNome as String - Nome do consumidor                            //
'//   [IN] - strEndereco as String - Endereço do consumidor                    //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function EstornoNaoFiscalVinculado(ByVal strCGC As String, ByVal strNome As String, ByVal strEndereco As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_EstornoNaoFiscalVinculadoMFD(strCGC, strNome, strEndereco)
           
    EstornoNaoFiscalVinculado = iRetorno
End Function

'//****************************************************************************//
'// Data: 25/03/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Estorna comprovante nao fiscal vinculado                        //
'// Função: ImprimeCheque(ByVal strNumBanco As String,                         //
'//                       ByVal strValor As String,                            //
'//                       ByVal strFavorecido As String,                       //
'//                       ByVal strCidade As String,                           //
'//                       ByVal strData As String,                             //
'//                       ByVal strMensagem As String) As Integer              //
'// Parametros:                                                                //
'//   [IN] - strNumBanco As String - Número do banco                           //
'//   [IN] - strValor As String - Valor do cheque                              //
'//   [IN] - strFavorecido As String - Nome do favorecido                      //
'//   [IN] - strCidade As String - Cidade                                      //
'//   [IN] - strData As String - Data do cheque                                //
'//   [IN] - strMensagem As String - Mensagem livre a ser impressa no cheque   //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ImprimeCheque(ByVal strNumBanco As String, ByVal strValor As String, _
                              ByVal strFavorecido As String, ByVal strCidade As String, _
                              ByVal strData As String, ByVal strMensagem As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_ImprimeCheque(strNumBanco, strValor, strFavorecido, strCidade, strData, strMensagem)
           
    ImprimeCheque = iRetorno
End Function

'//****************************************************************************//
'// Data: 01/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Destrição: Retorna o valor pago no último cupom fiscal                     //
'// Função: ValorPago(ByVal strValorPago As String) As Integer                 //
'// Parametros:                                                                //
'//   [OUT] - strValorPago as String - Valor total pago no último cupom fiscal //
'// Retorno:                                                                   //
'//   0: Erro de comunicação.                                                  //
'//   1: OK.                                                                   //
'//  -2: Parâmetro inválido na função.                                         //
'//  -4: O arquivo de inicialização Elgin.ini não foi encontrado no diretório  //
'//      de sistema do Windows.                                                //
'//  -5: Erro ao abrir a porta de comunicação.                                 //
'//  -8: Erro ao criar ou gravar o arquivo de retorno                          //
'//  -27: Status da impressora diferente de 6,0,0 (ACK, ST1 e ST2).            //
'//                                                                            //
'//****************************************************************************//
Public Function ValorPago(ByRef strValorPago As String) As Integer
    Dim iRetorno As Integer
    iRetorno = Elgin_ValorPagoUltimoCupom(strValorPago)
           
    ValorPago = iRetorno
End Function

'//****************************************************************************//
'// Data: 03/04/2008                                                           //
'// Desenvolvedor: Alexander Jeske                                             //
'//                                                                            //
'// Descrição: Gera os dados da MFD (Memória de Fita Detalhe)                  //
'//            em formato TXT ou RTF.                                          //
'// Parâmetros:                                                                //
'//   ArquivoOrigem: String com o nome do arquivo MFD que contém               //
'//        a origem dos dados MFD                                              //
'//   ArquivoDestino: String com o nome do arquivo que será gerado.            //
'//   TipoFormato: String com o tipo do formato de dados                       //
'//   TipoDownload: String com o tipo de download                              //
'//   ParametroInicial: String com a data ou o COO inicial.                    //
'//   ParametroFinal: String com a data ou o COO final.                        //
'//   UsuarioECF: String com o número de ordem do proprietário do ECF.         //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function FormatoDadosMFD(ByVal ArquivoOrigem As String, _
    ByVal ArquivoDestino As String, ByVal TipoFormato As String, _
    ByVal TipoDownload As String, ByVal ParametroInicial As String, _
    ByVal ParametroFinal As String, ByVal UsuarioECF As String) As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_FormatoDadosMFD(ArquivoOrigem, ArquivoDestino, TipoFormato, TipoDownload, ParametroInicial, ParametroFinal, UsuarioECF)
    FormatoDadosMFD = iRetorno
    
End Function

'//****************************************************************************//
'// Data: 07/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Aciona gaveta                                                   //
'// Função: AcionaGaveta() As Integer                                          //
'// Parâmetros:                                                                //
'//   -                                                                        //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function AcionaGaveta() As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_AcionaGaveta
    AcionaGaveta = iRetorno
    
End Function


'//****************************************************************************//
'// Data: 07/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Retorna os dados da última redução Z                            //
'// Função: DadosUltimaReducaoZ(ByRef strDadosReducao as String) As Integer    //
'// Parâmetros:                                                                //
'//   [OUT] strDadosReducao as String - retorna os dados da redução            //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function DadosUltimaReducaoZ(ByRef strDadosReducao As String) As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_DadosUltimaReducaoMFD(strDadosReducao)
    DadosUltimaReducaoZ = iRetorno
    
End Function

'//****************************************************************************//
'// Data: 07/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Retorna alguns status atuais do ECF                             //
'// Função: LeIndicadores(ByRef iIndicadores As Integer) As Integer            //
'// Parâmetros:                                                                //
'//   [OUT] iIndicadores as Integer - retorna um numero inteiro que compõe     //
'//                                 alguns status da impressora                //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function LeIndicadores(ByRef bMIT, bSemMFD, bRAM, bRelogio, bSemMF, _
                              bDiaFechado, bDiaAberto, bReducaoPendente, _
                              bSemPapel, bMecanismo, bDocAberto, bInscricoes, _
                              bCliche, bEmLinha, bMFDEsgotada As Boolean) As Integer
Dim iRetorno As Integer
    bMIT = False
    bSemMFD = False
    bRAM = False
    bRelogio = False
    bSemMF = False
    bDiaFechado = False
    bDiaAberto = False
    bReducaoPendente = False
    bSemPapel = False
    bMecanismo = False
    bDocAberto = False
    bInscricoes = False
    bCliche = False
    bEmLinha = False
    bMFDEsgotada = False
    
    iRetorno = Elgin_LeIndicadores(iIndicadores)
    
    If (iIndicadores And 1) Then
        bMIT = True
    End If
    
    If (iIndicadores And 2) Then
        bSemMFD = True
    End If
    
    If (iIndicadores And 4) Then
        bRAM = True
    End If
    
    If (iIndicadores And 8) Then
        bRelogio = True
    End If
    
    If (iIndicadores And 16) Then
        bSemMF = True
    End If
    
    If (iIndicadores And 32) Then
        bDiaFechado = True
    End If
    
    If (iIndicadores And 64) Then
        bDiaAberto = True
    End If
    
    If (iIndicadores And 128) Then
        bReducaoPendente = True
    End If
    
    If (iIndicadores And 256) Then
        bSemPapel = True
    End If
    
    If (iIndicadores And 512) Then
        bMecanismo = True
    End If
    
    If (iIndicadores And 1024) Then
        bDocAberto = True
    End If
    
    If (iIndicadores And 2048) Then
        bInscricoes = True
    End If
    
    If (iIndicadores And 4096) Then
        bCliche = True
    End If
    
    If (iIndicadores And 8192) Then
        bEmLinha = True
    End If
    
    If (iIndicadores And 16384) Then
        bMFDEsgotada = True
    End If
    
    LeIndicadores = iRetorno
    
End Function

'//****************************************************************************//
'// Data: 07/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Corta o papel passando o tipo do corte (Total ou Parcial)       //
'// Função: AcionaGilhotina(ByVal iTipoCorte As Integer) As Integer            //
'// Parâmetros:                                                                //
'//   [IN] iTipoCorte as Integer - informa o tipo do corte:                    //
'//                                 0 - corte total                            //
'//                                 1 - corte parcial                          //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function AcionaGilhotina(ByVal iTipoCorte As Integer) As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_AcionaGuilhotinaMFD(iTipoCorte)
    AcionaGilhotina = iRetorno
    
End Function


'//****************************************************************************//
'// Data: 07/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Corta o papel passando o tipo do corte (Total ou Parcial)       //
'// Função: AutenticaDocumento(ByVal strNumLinhas As String,                   //
'//                            ByVal strTexto As String) As Integer            //
'// Parâmetros:                                                                //
'//   [IN] strNumLinhas as String - informa o número de linhas saltadas para   //
'//                              iniciar a impressão do texto (Valor = 0 a 49) //
'//   [IN] strTexto as String - texto a ser impresso na autenticação           //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function AutenticaDocumento(ByVal strNumLinhas As String, ByVal strTexto As String) As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_AutenticacaoMFD(strNumLinhas, strTexto)
    AutenticaDocumento = iRetorno
    
End Function

'//****************************************************************************//
'// Data: 08/04/2008                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Le o nome do relatório gerencial referente ao código passado    //
'// Função: LeRelatorioGerencial(ByVal iCodigo As Integer,                     //
'//                              ByRef strDescricao As String) As Integer      //
'// Parâmetros:                                                                //
'//   [IN] iCodigo as Integer - código do relatório que deve ser lido          //
'//   [OUT] strDescricao as String - nome do relatório gerencial               //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function LeRelatorioGerencial(ByVal iCodigo As Integer, ByRef strDescricao As String) As Integer
Dim iRetorno As Integer

    iRetorno = Elgin_LeNomeRelatorioGerencial(iCodigo, strDescricao)
    LeRelatorioGerencial = iRetorno
    
End Function
'//****************************************************************************//
'// Data: 30/10/2009                                                           //
'// Desenvolvedor: Claudio Sampaio                                             //
'//                                                                            //
'// Descrição: Cadastra totalizadores não fiscais na impressora                //
'// Função: CadastraTotalizadorNaoFiscal(ByVal strCodigo As String,            //
'//                              ByVal strDescricao As String) As Integer      //
'// Parâmetros:                                                                //
'//   [IN] strCodigo as String - código do totalizador                         //
'//   [IN] strDescricao as String - nome do totalizador                        //
'// Retorno:                                                                   //
'//   0: indica erro na execução da função.                                    //
'//   1: indica que nenhum erro ocorreu.                                       //
'//  -1: Erro de execução da função.                                           //
'//  -2: Parâmetro inválido.                                                   //
'//  -8: Erro ao criar ou gravar o arquivo.                                    //
'//  -50: Número de série inválido.                                            //
'//                                                                            //
'//****************************************************************************//
Public Function CadastraTotalizadorNaoFiscal(ByVal strCodigo As String, ByVal strDescricao As String) As Integer
Dim iRetorno As Integer
    Dim strComando As String
    Dim strParametros As String
    strParametros = ""
    strComando = "DefineNaoFiscal"
    If strCodigo <> "" Then
        strParametros = "CodNaoFiscal=" + strCodigo
    End If
    If strDescricao <> "" Then
        If strParametros <> "" Then
            strParametros = strParametros + " "
        End If
        strParametros = strParametros + "NomeNaoFiscal=" + Chr(34) + strDescricao + Chr(34)
    End If
    
    iRetorno = Elgin_ExecutaComando(strComando, strParametros)
    CadastraTotalizadorNaoFiscal = iRetorno
    
End Function
