Attribute VB_Name = "declaracoes_dar_framework"
'---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
Public Darumaframework_indice As Integer
Public Darumaframework_vrTesteECF  As Variant

'Public iRetorno As Integer

'---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
Public iRetorno As Integer
Public Declare Sub Sleep Lib "kernel32.dll" (ByVal dwMilliseconds As Long)
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
 '================================ DECLARACOES DARUMA FRAMEWORK ================================'
    '===========                           IMPRESSORAS FISCAL                          ============'
 
    'Abertura de cupom fiscal
    Public Declare Function iCFAbrir_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal CPF As String, ByVal nome As String, ByVal Endereco As String) As Integer
    Public Declare Function iCFAbrirPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Registro de item
    Public Declare Function iCFVender_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Aliq As String, ByVal Qtd As String, ByVal PrecoUn As String, ByVal TipoDescAcresc As String, ByVal VlrDescAcresc As String, ByVal CodItem As String, ByVal Un As String, ByVal DescricaoItem As String) As Integer
    Public Declare Function iCFVenderSemDesc_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Aliq As String, ByVal Qtd As String, ByVal PrecoUn As String, ByVal CodItem As String, ByVal Un As String, ByVal DescricaoItem As String) As Integer
    Public Declare Function iCFVenderResumido_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Aliq As String, ByVal PrecoUn As String, ByVal CodItem As String, ByVal DescricaoItem As String) As Integer
                            
    'Desconto ou acrescimo  em item de cupom fiscal
    Public Declare Function iCFLancarAcrescimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String, ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer
    Public Declare Function iCFLancarDescontoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String, ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer
    Public Declare Function iCFLancarAcrescimoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer
    Public Declare Function iCFLancarDescontoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer

    'Cancelamento total de item em cupom fiscal
    Public Declare Function iCFCancelarUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCFCancelarItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal NumItem As String) As Integer

    'Cancelamento parcial de item em cupom fiscal
    Public Declare Function iCFCancelarItemParcial_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String, ByVal pszQuantidade As String) As Integer
    Public Declare Function iCFCancelarUltimoItemParcial_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszQuantidade As String) As Integer

    'Cancelamento de desconto em item
    Public Declare Function iCFCancelarDescontoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String) As Integer
    Public Declare Function iCFCancelarDescontoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Cancelamento de acrescimo em item
    Public Declare Function iCFCancelarAcrescimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String) As Integer
    Public Declare Function iCFCancelarAcrescimoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
     
    'Totalizacao de cupom fiscal
    Public Declare Function iCFTotalizarCupom_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal TipoDescAcresc As String, ByVal VlrDescAcresc As String) As Integer
    Public Declare Function iCFTotalizarCupomPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    
    'Cancelamento de desconto e acrescimo em subtotal de cupom fiscal
    Public Declare Function iCFCancelarDescontoSubtotal_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCFCancelarAcrescimoSubtotal_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
                            
    'Descricao do meios de pagamento de cupom fiscal
    Public Declare Function iCFEfetuarPagamentoPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCFEfetuarPagamentoFormatado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszValor As String) As Integer
    Public Declare Function iCFEfetuarPagamento_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszValor As String, ByVal pszInfoAdicional As String) As Integer

    'Encerramento de cupom fiscal
    Public Declare Function iCFEncerrarPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCFEncerrarConfigMsg_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszMensagem As String) As Integer
    Public Declare Function iCFEncerrar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCupomAdicional As String, ByVal pszMensagem As String) As Integer
    Public Declare Function iCFEncerrarResumido_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCFEmitirCupomAdicional_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Cancelamento de cupom fiscal
    Public Declare Function iCFCancelar_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Saldo a Pagar
    Public Declare Function rCFSaldoAPagar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String) As Integer

    'SubTotal
    Public Declare Function rCFSubTotal_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String) As Integer
    
    'Status Cupom Fiscal
    Public Declare Function rCFVerificarStatus_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cStatusCF As String, ByRef piStatusCF As Integer) As Integer
    Public Declare Function rCFVerificarStatusInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef piStatusCF As Integer) As Integer
    Public Declare Function rCFVerificarStatusStr_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cStatusCF As String) As Integer

    'Status Relatorio Gerencial
    Public Declare Function rRGVerificarStatus_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cStatusRG As String) As Integer
    
    'Identificar consumidor radape do Cupom fiscal
    Public Declare Function iCFIdentificarConsumidor_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNome As String, ByVal pszEndereco As String, ByVal pszDoc As String) As Integer

    'Cupom Mania
    
    Public Declare Function rCMEfetuarCalculo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszISS As String, ByVal pszICMS As String) As Integer

    'Lei de Olho no Imposto
    Public Declare Function rCFVrImposto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String, ByVal pszNCM As String) As Integer
    Public Declare Function confCFNCM_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNCM As String, ByVal pszTipoOrigem As String) As Integer
    
    'Bilhete de Passagem
    Public Declare Function iCFBPAbrir_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszOrigem As String, ByVal pszDestino As String, ByVal pszUFDestino As String, ByVal pszPercurso As String, ByVal pszPrestadora As String, ByVal pszPlataforma As String, ByVal pszPoltrona As String, ByVal pszModalidadetransp As String, ByVal pszCategoriaTransp As String, ByVal pszDataEmbarque As String, ByVal pszRGPassageiro As String, ByVal pszNomePassageiro As String, ByVal pszEnderecoPassageiro As String) As Integer
    Public Declare Function iCFBPVender_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszAliquota As String, ByVal pszValor As String, ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String, ByVal pszDescricao As String) As Integer
    Public Declare Function confCFBPProgramarUF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszUF As String) As Integer
                            
    'Download MemÃ³rias
    ' binario
    Public Declare Function rEfetuarDownloadMFD_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String, ByVal pszNomeArquivo As String) As Integer
    Public Declare Function rEfetuarDownloadMF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNomeArquivo As String) As Integer
    
    'Espelho MFD
    Public Declare Function rGerarEspelhoMFD_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer

    'Relatorios PAF-ECF
    'RelatÃ³rio PAF-ECF ON-line
    Public Declare Function rGerarMapaResumo_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function rGerarRelatorio_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRelatorio As String, ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarMFD_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarMF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarTDM_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarSPED_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarSINTEGRA_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function rGerarNFP_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    
    'RelatÃ³rio PAF-ECF Off-line
    Public Declare Function rGerarRelatorioOffline_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRelatorio As String, ByVal pszTipo As String, ByVal pszInicial As String, ByVal pszFinal As String, ByVal szArquivo_MF As String, ByVal szArquivo_MFD As String, ByVal szArquivo_INF As String) As Integer

    'EAD PAF-ECF
    Public Declare Function rAssinarRSA_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPathArquivo As String, ByVal pszChavePrivada As String, ByVal pszAssinaturaGerada As String) As Integer

    'MD5
    Public Declare Function rCalcularMD5_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPathArquivo As String, ByVal pszMD5GeradoHex As String, ByVal pszMD5GeradoAscii As String) As Integer

    'Buscar GT Codificado
    Public Declare Function rRetornarGTCodificado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszGT As String) As Integer

    'Verifica GT Codificado
    Public Declare Function rVerificarGTCodificado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszVerificaGT As String) As Integer
    
    'Buscar Serial Codificado
    Public Declare Function rRetornarNumeroSerieCodificado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszSerialCodificado As String) As Integer
    
    'Verificar serial codificado
    Public Declare Function rVerificarNumeroSerieCodificado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszSerialCriptografado As String) As Integer

    'Código Modelo Fiscal
    Public Declare Function rCodigoModeloFiscal_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCodigo As String) As Integer
    
    'Assinatura de Arquivos
    Public Declare Function eRSAAssinarArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPathArquivo As String, ByVal pszPathChave As String) As Integer
    Public Declare Function rRSAChavePublica_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPathChave As String, ByVal pszPublica As String, ByVal pszExpoente As String) As Integer
    
    'Modo PAF
    Public Declare Function confModoPAF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszModoPAF As String, ByVal pszChave As String, ByVal pszPath As String) As Integer
    Public Declare Function ePAFAtualizarGT_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNomeArquivo As String, ByVal pszChave As String, ByVal pszNumSerieECF As String, ByVal pszGT As String) As Integer
    Public Declare Function ePAFValidarDados_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNomeArquivo As String, ByVal pszChave As String, ByVal pszNumSerieECF As String, ByVal pszGT As String) As Integer
    Public Declare Function rLerArqRegistroPAF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCaminho As String, ByVal pszChave As String, ByVal pszReturn As String) As Integer
    Public Declare Function ePAFCadastrar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNomeArquivo As String, ByVal pszChave As String, ByVal pszNumSerie As String, ByVal pszGT As String) As Integer
    
    


    'Codigo de Barras
    Public Declare Function iImprimirCodigoBarras_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipo As String, ByVal pszLargura As String, ByVal pszAltura As String, ByVal pszImprTexto As String, ByVal pszCodigo As String, ByVal pszOrientacao As String, ByVal pszTextoLivre As String) As Integer

    '--- ECF - Relatorio Gerencial - Inicio ---
    Public Declare Function iRGAbrir_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNomeRG As String) As Integer
    Public Declare Function iRGAbrirIndice_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal iIndiceRG As Integer) As Integer
    Public Declare Function iRGAbrirPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iRGImprimirTexto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal psztexto As String) As Integer
    Public Declare Function iRGImprimirArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCaminho As String) As Integer
    Public Declare Function iRGFechar_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    
    '--- ECF - Relatorio Gerencial - Fim ---

    ' --- ECF - Comprovante de CCD - Inicio ---
    ' Abertura de comprovante de credito e debito
    Public Declare Function iCCDAbrir_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszParcelas As String, ByVal pszDocOrigem As String, ByVal pszValor As String, ByVal pszCPF As String, ByVal pszNome As String, ByVal pszEndereco As String) As Integer
    Public Declare Function iCCDAbrirSimplificado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszParcelas As String, ByVal pszDocOrigem As String, ByVal pszValor As String) As Integer
    Public Declare Function iCCDAbrirPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCCDSegundaVia_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    

    'Impressao de texto no comprovante de credito e debito
    Public Declare Function iCCDImprimirTexto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal psztexto As String) As Integer
    Public Declare Function iCCDImprimirArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszArqOrigem As String) As Integer
    'Fechamento de texto no comprovante de credito e debito
    Public Declare Function iCCDFechar_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    'Estorno de comprovante de credito e debito
    Public Declare Function iCCDAbrirEstorno_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCOO As String, ByVal pszCPF As String, ByVal pszNome As String, ByVal pszEndereco As String) As Integer
    Public Declare Function iCCDEstornarPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCCDEstornar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCOO As String, ByVal pszCPF As String, ByVal pszNome As String, ByVal pszEndereco As String) As Integer
    '--- ECF - Comprovante de CCD - Fim ---

    'MÃ©todos para TEF
    Public Declare Function iTEF_ImprimirResposta_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal szArquivo As String, ByVal bTravarTeclado As Boolean) As Integer
    Public Declare Function iTEF_ImprimirRespostaCartao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal szArquivo As String, ByVal bTravarTeclado As Boolean, ByVal szForma As String, ByVal szValor As String) As Integer
    Public Declare Function iTEF_Fechar_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function eTEF_EsperarArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal szArquivo As String, ByVal iTempo As Integer, ByVal bTravar As Boolean) As Integer
    Public Declare Function eTEF_TravarTeclado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal bTravar As Boolean) As Integer
    Public Declare Function eTEF_SetarFoco_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal szNomeTela As String) As Integer

    'ECF - Leitura Memoria Fiscal - Inicio ---
    Public Declare Function iMFLerSerial_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    Public Declare Function iMFLer_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszInicial As String, ByVal pszFinal As String) As Integer
    'ECF - Leitura Memoria Fiscal - Fim ---

    'ECF - Comprovante nÃ£o fiscal - Inicio ---
    'Abertura de comprovante nao fiscal
    Public Declare Function iCNFAbrir_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCPF As String, ByVal pszNome As String, ByVal pszEndereco As String) As Integer
    Public Declare Function iCNFAbrirPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
                                
    'Recebimento de itens
    Public Declare Function iCNFReceber_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As String, ByVal pszValor As String, ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer
    Public Declare Function iCNFReceberSemDesc_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As String, ByVal pszValor As String) As Integer

    'Cancelamento de item
    Public Declare Function iCNFCancelarItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String) As Integer
    Public Declare Function iCNFCancelarUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
                                
    'Cancelamento de acrescimo em item
    Public Declare Function iCNFCancelarAcrescimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String) As Integer
    Public Declare Function iCNFCancelarAcrescimoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Cancelamento de desconto em item
    Public Declare Function iCNFCancelarDescontoItem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumItem As String) As Integer
    Public Declare Function iCNFCancelarDescontoUltimoItem_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Totalizacao de CNF
    Public Declare Function iCNFTotalizarComprovante_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipoDescAcresc As String, ByVal pszValorDescAcresc As String) As Integer
    Public Declare Function iCNFTotalizarComprovantePadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Cancelamento de desconto e acrescimo em subtotal de CNF
    Public Declare Function iCNFCancelarAcrescimoSubtotal_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iCNFCancelarDescontoSubtotal_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    
    'Descricao do meios de pagamento de CNF
    Public Declare Function iCNFEfetuarPagamento_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszValor As String, ByVal pszInfoAdicional As String) As Integer
    Public Declare Function iCNFEfetuarPgtoFormatado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgto As String, ByVal pszValor As String) As Integer
    Public Declare Function iCNFEfetuarPagamentoPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Encerramento de CNF
    Public Declare Function iCNFEncerrar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszMensagem As String) As Integer
    Public Declare Function iCNFEncerrarPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer

    'Cancelamento de CNF
    Public Declare Function iCNFCancelar_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    'ECF - Comprovante nÃ£o fiscal - Fim ---

    'Cheque
    Public Declare Function eEjetarCheque_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iChequeImprimir_FS2100_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumeroBanco As Integer, ByVal pszCidade As String, ByVal pszData As String, ByVal pszNomeFavorecido As String, ByVal pszTextoFrente As String, ByVal pszValorCheque As Integer) As Integer
    Public Declare Function iImprimir_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumeroBanco As Integer, ByVal pszCidade As String, ByVal pszData As String, ByVal pszNomeFavorecido As String, ByVal pszTextoFrente As String, ByVal pszValorCheque As Integer) As Integer
    Public Declare Function iImprimirVerso_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal psztexto As Integer) As Integer
    Public Declare Function iImprimirVertical_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumeroBanco As String, ByVal pszCidade As String, ByVal pszData As String, ByVal pszNomeFavorecido As String, ByVal pszTextoFrente As String, ByVal pszValorCheque As String) As Integer
    Public Declare Function confCorrigirGeometria_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumeroBanco As String, ByVal pszDistValorNumerico As String, ByVal pszColunaValorNumerico As String, ByVal pszDistPrimExtenso As String, ByVal pszColunaPrimExtenso As String, ByVal pszDistSegExtenso As String, ByVal pszColunaSegExtenso As String, ByVal pszDistFavorecido As String, ByVal pszColunaFavorecido As String, ByVal pszDistCidade As String, ByVal pszColunaCidade As String, ByVal pszColunaDia As String, ByVal pszColunaMes As String, ByVal pszColunaAno As String, ByVal pszLinhaAutenticacao As String, ByVal pszColunaAutenticacao As String) As Integer
    Public Declare Function iAutenticar_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPosicao As String, ByVal psztexto As String) As Integer
    Public Declare Function iAtributo_CHEQUE_Daruma Lib "DarumaFrameWork.dll" (ByVal pszModo As String) As Integer
    
    
    Public Declare Function iEstornarPagamento_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszFormaPgtoEstornado As String, ByVal pszFormaPgtoEfetivado As String, ByVal pszValor As String, ByVal pszInfoAdicional As String) As Integer
    Public Declare Function iAcionarGuilhotina_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszTipoCorte As String) As Integer
    

    'WebService
    Public Declare Function eWsStatus_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef iRespostaWS As Integer) As Integer
    Public Declare Function eWsEnviarCupom_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCPF As String, ByVal pszNomeFantasia As String, ByVal pszIndiceSegmento As String, ByVal pszCCF As String, ByVal szData As String, ByVal pszHora As String, ByVal pszValor As String, ByVal pszISS As String, ByVal pszICMS As String, ByVal pszReservado As String, ByVal iSyncAssync As Integer, ByRef iRespostaWS As Integer) As Integer
    
    'Leitura X
    Public Declare Function iLeituraX_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function rLeituraX_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function rLeituraXCustomizada_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCaminho As String) As Integer

    'Sangria
    Public Declare Function iSangriaPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iSangria_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String, ByVal pszMensagem As String) As Integer

    'Suprimento
    Public Declare Function iSuprimentoPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function iSuprimento_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String, ByVal pszMensagem As String) As Integer

    'Reducao Z
    Public Declare Function iReducaoZ_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Inicial As String, ByVal Final As String) As Integer
   
    'Programação do ECF
    Public Declare Function confCadastrarPadrao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCadastrar As String, ByVal pszValor As String) As Integer
    Public Declare Function confCadastrar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCadastrar As String, ByVal pszValor As String, ByVal pszSeparador As String) As Integer
    Public Declare Function confIndiceCadastrar_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszCadastrar As String, ByVal pszValor As String, ByVal pszSeparador As String, ByVal pszIndice As String) As Integer
    
    Public Declare Function confHabilitarHorarioVerao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function confDesabilitarHorarioVerao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function confProgramarOperador_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String) As Integer
    Public Declare Function confProgramarIDLoja_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszValor As String) As Integer
    Public Declare Function confProgramarAvancoPapel_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszSepEntreLinhas As String, ByVal pszSepEntreDoc As String, ByVal pszLinhasGuilhotina As String, ByVal pszGuilhotina As String, ByVal pszImpClicheAntecipada As String) As Integer
    Public Declare Function confHabilitarModoPreVenda_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function confDesabilitarModoPreVenda_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function confProgramarHorarioVerao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal iValor As Integer) As Integer
   
    'Acionamento da Gaveta do ECF
    Public Declare Function iAbrirGaveta_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    
    'Beeps Impressora
    Public Declare Function eSinalSonoro_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNumeroBeep As String) As Integer
    
    'Status Gaveta
    Public Declare Function rStatusGaveta_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef iStatus As Integer) As Integer

    'Carregar Bitmap Promocional
    Public Declare Function eCarregarBitmapPromocional_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPathLogotipo As String, ByVal pszNumBitmap As String, ByVal pszOrientacao As String) As Integer

    
    'Relatório de configuração
    Public Declare Function iRelatorioConfiguracao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    
    'Funcoes - Retorno
    Public Declare Function rLerAliquotas_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cAliquotas As String) As Integer
    Public Declare Function rLerMeiosPagto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszMeiosPgto As String) As Integer
    Public Declare Function rLerRG_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRelatorios As String) As Integer
    Public Declare Function rLerCNF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszNaoFiscais As String) As Integer
    Public Declare Function rLerDecimais_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszDecimalQtde As String, ByVal pszDecimalValor As String, ByRef piDecimalQtde As Long, ByRef piDecimalValor As Long) As Integer
    Public Declare Function rLerDecimaisInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef piDecimalQtde As Long, ByRef piDecimalValor As Long) As Integer
    Public Declare Function rLerDecimaisStr_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszDecimalQtde As String, ByVal pszDecimalValor As String) As Integer
    
    Public Declare Function rDataHoraImpressora_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszData As String, ByVal pszHora As String) As Integer
    Public Declare Function rCompararDataHora_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef iDiferenca As Integer) As Integer
    Public Declare Function rVerificarImpressoraLigada_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function rInfoEstentida_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal NamelessParameter1 As Long, ByVal NamelessParameter2 As String) As Integer
    Public Declare Function rStatusImpressora_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszStatus As String) As Integer
    Public Declare Function rMinasLegal_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRetorno As String) As Integer
    Public Declare Function rTipoUltimoDocumentoInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRetorno As String) As Integer
    Public Declare Function rTipoUltimoDocumentoStr_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRetorno As String) As Integer
        
    Public Declare Function rConsultaStatusImpressoraStr_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As Integer, ByVal pszRetorno As String) As Integer
    Public Declare Function rConsultaStatusImpressoraInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As Long, ByRef pszRetorno As Long) As Integer
    Public Declare Function rStatusImpressoraInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal piStatusEcf As String) As Integer
    Public Declare Function rInfoEstentida1_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cInfoEx As String) As Integer
    Public Declare Function rInfoEstentida2_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cInfoEx As String) As Integer
    Public Declare Function rInfoEstentida3_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cInfoEx As String) As Integer
    Public Declare Function rInfoEstentida4_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cInfoEx As String) As Integer
    Public Declare Function rInfoEstentida5_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cInfoEx As String) As Integer
    
    Public Declare Function rVerificarReducaoZ_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal zPendente As String) As Integer
    Public Declare Function rStatusUltimoCmd_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszErro As String, ByVal pszAviso As String, ByRef piErro As Long, ByRef piAviso As Long) As Integer
    Public Declare Function rStatusUltimoCmdInt_ECF_Daruma Lib "DarumaFrameWork.dll" (ByRef piErro As Long, ByRef piAviso As Long) As Integer
    Public Declare Function rStatusUltimoCmdStr_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cErro As String, ByVal cAviso As String) As Integer
    Public Declare Function rRetornarInformacao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As String, ByVal pszRetornar As String) As Integer
    Public Declare Function rRetornarInformacaoSeparador_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszIndice As String, ByVal pszVSignificativo As String, ByVal pszRetornar As String) As Integer
    Public Declare Function rRetornarNumeroSerie_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszSerial As String, ByVal pszSerial As String) As Integer
    
    Public Declare Function rUltimoCMDEnviado_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszComando As String) As Integer
    Public Declare Function rCarregarNumeroSerie_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszSerial As String) As Integer
    Public Declare Function rInfoCNF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszRetorno As String) As Integer
    Public Declare Function rRetornarDadosReducaoZ_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszDados As String) As Integer
    Public Declare Function rRegistrarNumeroSerie_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function rStatusImpressoraBinario_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszStatus As String) As Integer
    Public Declare Function eRetornarAvisoErroUltimoCMD_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Str_Msg_NumAviso As String, ByVal Str_Msg_NumErro As String) As Integer
    Public Declare Function rRetornarVendaBruta_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Str_venda_bruta As String) As Integer
    Public Declare Function rRetornarVendaLiquida_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal Str_venda_bruta As String) As Integer
    
    'ECF - Funcoes Gerais - Fim ---

    'ECF - Especiais - Inicio ---
    Public Declare Function eAguardarCompactacao_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function eEnviarComando_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal cComando As String, ByVal iTamanhoComando As Integer, ByVal iType As Integer) As Integer
    Public Declare Function eRetornarAviso_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function eRetornarErro_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
    Public Declare Function eRetornarPortasCOM_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPortas As String) As Integer
    Public Declare Function eMemoriaFiscal_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszInicio As String, ByVal pszFinal As String, ByVal pszCompleta As Integer, ByVal pszTipo As String) As Integer
    'ECF - Especiais - Fim ---

    'ECF - Registro - Inicio ---
    
    Public Declare Function regRetornaValorChave_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sProduto As String, ByVal sChave As String, ByVal sValor As String) As Integer
    Public Declare Function regAlterarValor_Daruma Lib "DarumaFrameWork.dll" (ByVal pszChave As String, ByVal pszValor As String) As Integer
    Public Declare Function regCCDDocOrigem_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCCDFormaPgto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCCDLinhasTEF_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCCDParcelas_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCCDValor_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFFormaPgto_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFMensagemPromocional_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFQuantidade_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFTamanhoMinimoDescricao_ECF Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFTipoDescAcresc_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFUnidadeMedida_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFValorDescAcresc_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFCupomAdicional_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFCupomAdicionalDLLConfig_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
   
    Public Declare Function regChequeXLinha1_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regChequeXLinha2_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regChequeXLinha3_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regChequeYLinha1_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regChequeYLinha2_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regChequeYLinha3_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCompatStatusFuncao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regMaxFechamentoAutomatico_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFCupomMania Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFAguardarImpressao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regCFTamanhoMinimoDescricao_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFArquivoLeituraX_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFCaracterSeparador_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFAuditoria_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFReceberAvisoEmArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFReceberInfoEstendida_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFMaxFechamentoAutomatico_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regECFReceberErroEmArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function regAtocotepe_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro1 As String, ByVal pszParametro2 As String) As Integer
    Public Declare Function regSintegra_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro1 As String, ByVal pszParametro2 As String) As Integer
    Public Declare Function regECFReceberInfoEstendidaEmArquivo_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    Public Declare Function eDefinirModoRegistro_Daruma Lib "DarumaFrameWork.dll" (ByVal pszParametro As String) As Integer
    
     
    'ECF - Registro - Fim ---'


'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                           IMPRESSORAS DUAL                            ==========='


Public Declare Function iEnviarBMP_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stArqOrigem As String) As Integer
Public Declare Function iAcionarGaveta_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iImprimirArquivo_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stPath As String) As Integer
Public Declare Function eBuscarPortaVelocidade_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rStatusGuilhotina_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iConfigurarGuilhotina_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iHabilitar As Integer, ByVal iQtdeLinha As Integer) As Integer
Public Declare Function eGerarQrCodeArquivo_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stPath As String, ByVal stDados As String) As Integer
Public Declare Function iImprimirBMP_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stPath As String) As Integer
Public Declare Function rStatusGaveta_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByRef iStatusGaveta As Integer) As Integer
Public Declare Function rStatusDocumento_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rStatusImpressora_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function regVelocidade_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regTermica_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regTabulacao_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regPortaComunicacao_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regModoGaveta_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regLinhasGuilhotina_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regEnterFinal_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regAguardarProcesso_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function iImprimirTexto_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stTexto As String, ByVal iTam As Integer) As Integer
Public Declare Function iAutenticarDocumento_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stTexto As String, ByVal stLocal As String, ByVal stTimeOut As String) As Integer
Public Declare Function regCodePageAutomatico_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regZeroCortado_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function rConsultaStatusImpressora_DUAL_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal stIndice As String, ByVal stTipo As String, ByVal stRetorno As String) As Integer



'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                               TA2000                                  ==========='

Public Declare Function iEnviarDadosFormatados_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal szTexto As String, ByVal szRetorno As String) As Integer
Public Declare Function regPorta_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regAuditoria_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMensagemBoasVindasLinha1_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMensagemBoasVindasLinha2_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMarcadorOpcao_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMascara_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMascaraLetra_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMascaraNumero_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
Public Declare Function regMascaraEco_TA2000_Daruma Lib "DarumaFrameWork.dll" (ByVal stParametro As String) As Integer
                    
'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                               MIN-200                                 ==========='

Public Declare Function regLerApagar_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regPorta_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regThread_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regVelocidade_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regTempoAlertar_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regCaptionWinAPP_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function regBandejaInicio_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer

Public Declare Function eInicializar_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eTrocarBandeja_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eApagarSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iNumeroSms_apagar As Integer) As Integer
Public Declare Function eAtivarConexaoCsd_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eFinalizarChamadaCsd_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eRealizarChamadaCsd_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function eBuscarPortaVelocidade_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eReiniciar_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer

Public Declare Function rListarSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rListarSMSTelefone_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sTelefone As String) As Integer
Public Declare Function rNivelSinalRecebido_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rReceberSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sIndiceSMS As String, ByVal sNumFone As String, ByVal sData As String, ByVal sHora As String, ByVal sMsg As String) As Integer
Public Declare Function rReceberSmsIndice_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sIndiceSMS As String, ByVal sNumFone As String, ByVal sData As String, ByVal sHora As String, ByVal sMsg As String) As Integer
Public Declare Function rReceberTodosSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sIndiceSMS As String, ByVal sNumFone As String, ByVal sData As String, ByVal sHora As String, ByVal sStatus As String, ByVal sMsg As String) As Integer
Public Declare Function rRetornarIDSIM_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sIMEI As String) As Integer
Public Declare Function rRetornarImei_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sIMEI As String) As Integer
Public Declare Function rRetornarOperadora_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sOperadora As String) As Integer

Public Declare Function rInfoEstendida_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sOperadora As String) As Integer
Public Declare Function rTotalSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iTipoSMS As Integer, ByRef QuantSMS As Integer) As Integer
Public Declare Function rSmsIndices_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iTipoSMS As Integer, ByVal sSeparador As String, ByVal sIndiceSMS As String) As Integer
Public Declare Function rLerSmsConfirmacao_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iCodigoSms As Integer, ByVal pszSmsConfimacao As String) As Integer
Public Declare Function rReceberNotificacao_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal pszNumeroOperadora As String, ByVal pszRetorno As String) As Integer
Public Declare Function rRetornarNumeroChamada_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal pszNumero As String) As Integer
Public Declare Function rReceberDadosCsd_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer

Public Declare Function eConfigurarServidorGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eAtivarServidorGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eAguardarConexaoGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eConfigurarClienteGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eRealizarConexaoClienteGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rObterStatusConexaoGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function rObterIpConexaoGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal pszIpConexao As String) As Integer
Public Declare Function rReceberDadosGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal pszRespostaGPRS As String) As Integer
Public Declare Function tEnviarDadosGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal pszDados As String) As Integer
Public Declare Function eFinalizarConexaoGprs_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer

Public Declare Function tEnviarDadosCsd_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sParametro As String) As Integer
Public Declare Function tEnviarSms_MODEM_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal sNumeroTelefone As String, ByVal sMensagem As String) As Integer

'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                               GENERICO                                ==========='

Public Declare Function eAbrirSerial_Daruma Lib "DarumaFrameWork.dll" (ByVal pszPorta As String, ByVal pszVelocidade As String) As Integer
Public Declare Function eFecharSerial_Daruma Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function tEnviarDados_Daruma Lib "DarumaFrameWork.dll" (ByVal pszBytes As String, ByVal iTamBytes As Integer) As Integer
Public Declare Function rReceberDados_Daruma Lib "DarumaFrameWork.dll" (ByVal pszBufferEntrada As String) As Integer

'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                               Display TouchW@y                        ==========='

Public Declare Function iCursorLigar_DSP_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal piHabilitar As Integer) As Integer
Public Declare Function iCursorMover_DSP_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal iPosicoes As Integer) As Integer
Public Declare Function iCursorMoverAbaixo_DSP_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iCursorMoverAcima_DSP_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iCursorPosicionar_DSP_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal piX As Integer, ByVal piY As Integer) As Integer
Public Declare Function iLimpar_DSP_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal piLinha As Integer) As Integer
Public Declare Function iResetar_DSP_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iIniciarMsgPromo_DSP_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iEncerrarMsgPromo_DSP_DarumaFramework Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function iEnviarTexto_DSP_DarumaFramework Lib "DarumaFrameWork.dll" (ByVal psxTexto As String) As Integer

'================================DECLARACOES DARUMA FRAMEWORK ================================'
'===========                          DARUMAFRAMEWORK                              ==========='

Public Declare Function eVerificarVersaoDLL_Daruma Lib "DarumaFrameWork.dll" (ByVal sVersaoDLL As String) As Integer
Public Declare Function eDefinirProduto_Daruma Lib "DarumaFrameWork.dll" (ByVal sProduto As String) As Integer
Public Declare Function eBuscarPortaVelocidade_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eAcionarGuilhotina_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal sTipoCorte As String) As Integer
Public Declare Function eAbrirGaveta_ECF_Daruma Lib "DarumaFrameWork.dll" () As Integer
Public Declare Function eInterpretarRetorno_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal iErro As Integer, ByVal sMsg_Erro As String) As Integer
Public Declare Function eInterpretarErro_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal iErro As Integer, ByVal sMsg_Erro As String) As Integer
Public Declare Function eInterpretarAviso_ECF_Daruma Lib "DarumaFrameWork.dll" (ByVal iAviso As Integer, ByVal sMsg_Aviso As String) As Integer

'Declaracoes globais'===========

Public Function DarumaFramework_Mostrar_Retorno_ECF(Optional nTipoVerificacao As Integer) As Integer
On Error GoTo skdjskdj
    Dim int_Ret As Integer
    Dim Str_Msg_NumErro, Str_Msg_NumAviso As String
    Str_Msg_NumErro = Space(50)
    Str_Msg_NumAviso = Space(50)
    int_Ret = 0
    Int_NumErro = 0
    Int_NumAviso = 0
    
    'Retornos de Método

    If CStr(iRetorno) <> "1" Then

        Select Case iRetorno
            Case "0"
                Str_Msg_Retorno_Metodo = "[0] - Erro durante a execução"
            Case "-1"
                Str_Msg_Retorno_Metodo = "[-1] - Erro do Método"
            Case "-2"
                Str_Msg_Retorno_Metodo = "[-2] - Parâmetro incorreto"
            Case "-3"
                Str_Msg_Retorno_Metodo = "[-3] - Alíquota (Situação tributária) nÃo programada"
            Case "-4"
                Str_Msg_Retorno_Metodo = "[-4] - Chave do Registry nÃo encontrada"
            Case "-5"
                Str_Msg_Retorno_Metodo = "[-5] - Erro ao Abrir a porta de Comunicação"
            Case "-6"
                Str_Msg_Retorno_Metodo = "[-6] - Impressora Desligada"
            Case "-7"
                Str_Msg_Retorno_Metodo = "[-7] - Erro no Número do Banco"
            Case "-8"
                Str_Msg_Retorno_Metodo = "[-8] - Erro ao Gravar as informações no arquivo de Status ou de Retorno de Info"
            Case "-9"
                Str_Msg_Retorno_Metodo = "[-9] - Erro ao Fechar a porta de Comunicaçãoo"
            Case "10"
                Str_Msg_Retorno_Metodo = "[10] - Se o ECF nÃo tem forma de pagamento e nÃo permite cadastrar esta forma"
            Case "24"
                Str_Msg_Retorno_Metodo = "[24] - Forma de Pagamento nÃo Programada"
            Case "25"
                Str_Msg_Retorno_Metodo = "[25] - Totalizador nao ECF NÃo Vinculado nao Programado"
            Case "27"
                Str_Msg_Retorno_Metodo = "[27] - Foi Detectado Erro ou Warning na Impressora"
            Case "28"
                Str_Msg_Retorno_Metodo = "[28] - Time-Out"
            Case "40"
                Str_Msg_Retorno_Metodo = "[40] - Tag XML Inválida"
            Case "50"
                Str_Msg_Retorno_Metodo = "[50] - Problemas ao Criar Chave no Registry"
            Case "51"
                Str_Msg_Retorno_Metodo = "[51] - Erro ao Gravar LOG"
            Case "52"
                Str_Msg_Retorno_Metodo = "[52] - Erro ao abrir arquivo"
            Case "53"
                Str_Msg_Retorno_Metodo = "[53] - Fim de arquivo"
            Case "60"
                Str_Msg_Retorno_Metodo = "[60] - Erro na tag de formatacao DHTML"
            Case "90"
                Str_Msg_Retorno_Metodo = "[90] - Erro Configurar a Porta de Comunicação"
            Case "99"
                Str_Msg_Retorno_Metodo = "[99] - Parâmetro inválido ou ponteiro nulo de parâmetro"
            Case Else ' Se o Retorno ok
                Str_Msg_Retorno_Metodo = "[" + CStr(iRetorno) + "] - Retorno Desconhecido!"
        End Select


       'Verifico o status do ultimo comando e mostro o numero de erro e numero de aviso
       int_Ret = rStatusUltimoCmdInt_ECF_Daruma(Int_NumErro, Int_NumAviso)
            
       'Peço a interpretação do numero de erro e mostro na tela
        If (Int_NumErro <> 0) Then
        
           Select Case Int_NumErro

                Case "1"
                    Str_Msg_NumErro = "[1] - ECF com falha mecânica"
                Case " 2"
                    Str_Msg_NumErro = "[2] - MF não conectada"
                Case "3"
                    Str_Msg_NumErro = "[3] - MFD não conectada"
                Case "4"
                    Str_Msg_NumErro = "[4] - MFD esgotada"
                Case "5"
                    Str_Msg_NumErro = "[5] - Erro na comunicação com a MF"
                Case "6"
                    Str_Msg_NumErro = "[6] - Erro na comunicação com a MFD"
                Case "7"
                    Str_Msg_NumErro = "[7] - MF não inicializada"
                Case "8"
                    Str_Msg_NumErro = "[8] - MFD não inicializada"
                Case "9"
                    Str_Msg_NumErro = "[9] - MFD já inicializada"
                Case "10"
                    Str_Msg_NumErro = "[10] - MFD foi substituída"
                Case "11"
                    Str_Msg_NumErro = "[11] -  MFD já cadastrada"
                Case "12"
                    Str_Msg_NumErro = "[12] -  Erro na inicialização da MFD"
                Case "13"
                    Str_Msg_NumErro = "[13] -  Faltam parâmetros de inicialização na MF"
                Case "14"
                    Str_Msg_NumErro = "[14] -  Comando não suportado"
                Case "15"
                    Str_Msg_NumErro = "[15] -  Superaquecimento da cabeça de impressão"
                Case "16"
                    Str_Msg_NumErro = "[16] -  Perda de dados da MT"
                Case "17"
                    Str_Msg_NumErro = "[17] -  Operação habilitada apenas em MIT"
                Case "18"
                    Str_Msg_NumErro = "[18] -  Operação habilitada apenas em modo fiscal"
                Case "19"
                    Str_Msg_NumErro = "[19] -  Data inexistente "
                Case "20"
                    Str_Msg_NumErro = "[20] -  Data inferior ao do último documento"
                Case "21"
                    Str_Msg_NumErro = "[21] - Intervalo inconsistente"
                Case "22"
                    Str_Msg_NumErro = "[22] - Não existem dados"
                Case "23"
                    Str_Msg_NumErro = "[23] - Clichê de formato inválido"
                Case "24"
                    Str_Msg_NumErro = "[24] - Erro no verificador da comunicação"
                Case "25"
                    Str_Msg_NumErro = "[25] - Senha incorreta"
                Case "26"
                    Str_Msg_NumErro = "[26] - Número de decimais para quantidade inválido"
                Case "27"
                    Str_Msg_NumErro = "[27] - Número de decimais para valor unitário inválido"
                Case "28"
                    Str_Msg_NumErro = "[28] - Tipo de impressão de FD inválido"
                Case "29"
                    Str_Msg_NumErro = "[29] - Caracter não estampável"
                Case "30"
                    Str_Msg_NumErro = "[30] - Caracter não estampável ou em branco"
                Case "31"
                    Str_Msg_NumErro = "[31] - Caracteres não podem ser repetidos"
                Case "32"
                    Str_Msg_NumErro = "[32] - Limite de itens atingido"
                Case "33"
                    Str_Msg_NumErro = "[33] - Todos os totalizadores fiscais já estão programados"
                Case "34"
                    Str_Msg_NumErro = "[34] - Totalizador fiscal já programado"
                Case "35"
                    Str_Msg_NumErro = "[35] - Todos os totalizadores não fiscais já estão programados"
                Case "36"
                    Str_Msg_NumErro = "[36] - Totalizador não fiscal já programado"
                Case "37"
                    Str_Msg_NumErro = "[37] - Todos os relatórios gerenciais já estão programados"
                Case "38"
                    Str_Msg_NumErro = "[38] - Relatório gerencial já programado"
                Case "39"
                    Str_Msg_NumErro = "[39] - Meio de pagamento já programado"
                Case "40"
                    Str_Msg_NumErro = "[40] - Índice inválido"
                Case "41"
                    Str_Msg_NumErro = "[41] - Índice do meio de pagamento inválido"
                Case "42"
                    Str_Msg_NumErro = "[42] - Erro gravando número de decimais na MF"
                Case "43"
                    Str_Msg_NumErro = "[43] - Erro gravando moeda na MF"
                Case "44"
                    Str_Msg_NumErro = "[44] - Erro gravando símbolos de decodificação do GT na MF"
                Case "45"
                    Str_Msg_NumErro = "[45] - Erro gravando número de fabricação da MFD na MF"
                Case "46"
                    Str_Msg_NumErro = "[46] - Erro gravando usuário na MF"
                Case "47"
                    Str_Msg_NumErro = "[47] - Erro gravando GT do usuário anterior na MF"
                Case "48"
                    Str_Msg_NumErro = "[48] - Erro gravando registro de marcação na MF"
                Case "49"
                    Str_Msg_NumErro = "[49] - Erro gravando CRO na MF"
                Case "50"
                    Str_Msg_NumErro = "[50] - Erro gravando impressão de FD na MF"
                Case "51"
                    Str_Msg_NumErro = "[51] - Campo em branco ou zero não permitido"
                Case "52"
                    Str_Msg_NumErro = "[52] - Campo reservado a gravação da moeda na MF esgotado"
                Case "53"
                    Str_Msg_NumErro = "[53] - Campo reservado a gravação da tabela de GT na MF esgotado"
                Case "54"
                    Str_Msg_NumErro = "[54] - Campo reservado a gravação do NS da MFD na MF esgotado"
                Case "55"
                    Str_Msg_NumErro = "[55] - Campo reservado a gravação de usuário na MF esgotado"
                Case "56"
                    Str_Msg_NumErro = "[56] - CNPJ inválido"
                Case "57"
                    Str_Msg_NumErro = "[57] - CRZ e CRO em zero"
                Case "58"
                    Str_Msg_NumErro = "[58] - Intervalo invertido"
                Case "59"
                    Str_Msg_NumErro = "[59] - Utilize apenas 0 ou 1"
                Case "60"
                    Str_Msg_NumErro = "[60] - Configuração permitida apenas imediatamente a RZ"
                Case "61"
                    Str_Msg_NumErro = "[61] - Símbolo gráfico inválido"
                Case "62"
                    Str_Msg_NumErro = "[62] - Falta pelo menos 1 campo no nome da moeda para cheque"
                Case "63"
                    Str_Msg_NumErro = "[63] - Código supera o valor 255"
                Case "64"
                    Str_Msg_NumErro = "[64] - Utilize valores entre 25 e 80"
                Case "65"
                    Str_Msg_NumErro = "[65] - Utilize valores entre 1 e 15"
                Case "66"
                    Str_Msg_NumErro = "[66] - Utilize valores entre 0 e 7250"
                Case "67"
                    Str_Msg_NumErro = "[67] - Data informada não coincide com a data do ECF"
                Case "68"
                    Str_Msg_NumErro = "[68] - Deve ajustar o relógio"
                Case "69"
                    Str_Msg_NumErro = "[69] - Erro ao ajustar o relógio"
                Case "70"
                    Str_Msg_NumErro = "[70] - Capacidade da MF esgotada"
                Case "71"
                    Str_Msg_NumErro = "[71] - Versão do SB gravado na MF incorreta"
                Case "72"
                    Str_Msg_NumErro = "[72] - Fim do papel"
                Case "73"
                    Str_Msg_NumErro = "[73] - Nenhum usuário programado"
                Case "74"
                    Str_Msg_NumErro = "[74] - Utilize apenas dígitos numéricos"
                Case "75"
                    Str_Msg_NumErro = "[75] - Campo não pode estar em zero"
                Case "76"
                    Str_Msg_NumErro = "[76] - Campo não pode estar em branco"
                Case "77"
                    Str_Msg_NumErro = "[77] - Valor da operação não pode ser zero"
                Case "78"
                    Str_Msg_NumErro = "[78] - CF aberto"
                Case "79"
                    Str_Msg_NumErro = "[79] - CNF aberto"
                Case "80"
                    Str_Msg_NumErro = "[80] - CCD aberto"
                    
                     If nTipoVerificacao = 80 Then
                       DarumaFramework_Mostrar_Retorno_ECF = 80
                       Exit Function
                    End If
                    
                Case "81"
                    Str_Msg_NumErro = "[81] - RG aberto"
                    
                   
                       
                Case "82"
                    Str_Msg_NumErro = "[82] - CF não aberto"
                Case "83"
                    Str_Msg_NumErro = "[83] - CNF não aberto"
                    If nTipoVerificacao = 100 Then
                       DarumaFramework_Mostrar_Retorno_ECF = 100
                       Exit Function
                    End If
                Case "84"
                    Str_Msg_NumErro = "[84] - CCD não aberto"
                Case "85"
                    Str_Msg_NumErro = "[85] - RG não aberto"
                Case "86"
                    Str_Msg_NumErro = "[86] - CCD ou RG não aberto"
                Case "87"
                    Str_Msg_NumErro = "[87] - Documento já totalizado"
                Case "88"
                    Str_Msg_NumErro = "[88] - RZ do movimento anterior pendente"
                Case "89"
                    Str_Msg_NumErro = "[89] - Já emitiu RZ de hoje"
                Case "90"
                    Str_Msg_NumErro = "[90] - Totalizador sem alíquota programada"
                Case "91"
                    Str_Msg_NumErro = "[91] - Campo de código ausente"
                Case "92"
                    Str_Msg_NumErro = "[92] - Campo de descrição ausente"
                Case "93"
                    Str_Msg_NumErro = "[93] - VU ou quantidade em zero"
                Case "94"
                    Str_Msg_NumErro = "[94] - Item ainda não vendido"
                Case "95"
                    Str_Msg_NumErro = "[95] - Desconto ou acréscimo não pode ser zero"
                Case "96"
                    Str_Msg_NumErro = "[96] - Item já possui desconto ou acréscimo"
                Case "97"
                    Str_Msg_NumErro = "[97] - Item cancelado"
                Case "98"
                    Str_Msg_NumErro = "[98] - Operação inibida por configuração"
                Case "99"
                    Str_Msg_NumErro = "[99] - Opção não suportada"
                Case "100"
                    Str_Msg_NumErro = "[100] -  Desconto ou acréscimo supera valor bruto"
                Case "101"
                    Str_Msg_NumErro = "[101] -  Desconto ou acréscimo final de valor zero"
                Case "102"
                    Str_Msg_NumErro = "[102] -  Valor bruto zero"
                Case "103"
                    Str_Msg_NumErro = "[103] -  Overflow no valor do item"
                Case "104"
                    Str_Msg_NumErro = "[104] -  Overflou no valor do desconto ou acréscimo"
                Case "105"
                    Str_Msg_NumErro = "[105] -  Overflow na capacidade do documento"
                Case "106"
                    Str_Msg_NumErro = "[106] -  Overflow na capacidade do totalizador"
                Case "107"
                    Str_Msg_NumErro = "[107] -  Item não possui desconto"
                Case "108"
                    Str_Msg_NumErro = "[108] -  Item já possui desconto"
                Case "109"
                    Str_Msg_NumErro = "[109] -  Quantidade possui mais de 2 decimais"
                Case "110"
                    Str_Msg_NumErro = "[110] -  Valor unitário possui mais de 2 decimais"
                Case "111"
                    Str_Msg_NumErro = "[111] -  Quantidade a cancelar deve ser inferior a total"
                Case "112"
                    Str_Msg_NumErro = "[112] -  Campo de descrição deste item não mais presente na MT"
                Case "113"
                    Str_Msg_NumErro = "[113] -  Subtotal não possui desconto ou acréscimo"
                Case "114"
                    Str_Msg_NumErro = "[114] -  Não em fase de totalização"
                Case "115"
                    Str_Msg_NumErro = "[115] -  Não em fase de venda ou totalização"
                Case "116"
                    Str_Msg_NumErro = "[116] -  Mais de 1 desconto ou acréscimo não permitido"
                Case "117"
                    Str_Msg_NumErro = "[117] -  Valor do desconto ou acréscimo supera subtotal"
                Case "118"
                    Str_Msg_NumErro = "[118] -  Meio de pagamento não programado"
                Case "119"
                    Str_Msg_NumErro = "[119] -  Não em fase de pagamento ou totalização"
                Case "120"
                    Str_Msg_NumErro = "[120] -  Não em fase de finalização de documento"
                Case "121"
                    Str_Msg_NumErro = "[121] -  Já emitiu mais CCDs que poderia estornar"
                Case "122"
                    Str_Msg_NumErro = "[122] -  Último documento não é cancelável"
                Case "123"
                    Str_Msg_NumErro = "[123] -  Estorne CCDs"
                Case "124"
                    Str_Msg_NumErro = "[124] -  Último documento não foi CF"
                Case "125"
                    Str_Msg_NumErro = "[125] -  Último documento não foi CNF"
                Case "126"
                    Str_Msg_NumErro = "[126] -  Não pode cancelar"
                Case "127"
                    Str_Msg_NumErro = "[127] -  Pagamento não mais na MT"
                Case "128"
                    Str_Msg_NumErro = "[128] -  Já emitiu CCD deste pagamento"
                Case "129"
                    Str_Msg_NumErro = "[129] -  RG não programado"
                Case "130"
                    Str_Msg_NumErro = "[130] -  CNF não programado"
                Case "131"
                    Str_Msg_NumErro = "[131] -  Cópia não disponível"
                Case "132"
                    Str_Msg_NumErro = "[132] -  Já emitiu segunda via"
                Case "133"
                    Str_Msg_NumErro = "[133] -  Já emitiu reimpressão"
                Case "134"
                    Str_Msg_NumErro = "[134] -  Informações sobre o pagamento não disponíveis"
                Case "135"
                    Str_Msg_NumErro = "[135] -  Já emitiu todas as parcelas"
                Case "136"
                    Str_Msg_NumErro = "[136] -  Parcelamento somente na sequência"
                Case "137"
                    Str_Msg_NumErro = "[137] -  CCD não encontrado"
                Case "138"
                    Str_Msg_NumErro = "[138] -  Não pode utilizar SANGRIA ou SUPRIMENTO"
                Case "139"
                    Str_Msg_NumErro = "[139] -  Pagamento não admite CCD"
                Case "140"
                    Str_Msg_NumErro = "[140] -  Relógio inoperante"
                Case "141"
                    Str_Msg_NumErro = "[141] -  Usuário sem CNPJ"
                Case "142"
                    Str_Msg_NumErro = "[142] -  Usuário sem IM"
                Case "143"
                    Str_Msg_NumErro = "[143] -  Não se passou 1 hora após o fechamento do último documento"
                Case "144"
                    Str_Msg_NumErro = "[144] -  ECF OFF LINE"
                Case "145"
                    Str_Msg_NumErro = "[145] -  Documento em emissão"
                Case "146"
                    Str_Msg_NumErro = "[146] -  COO não coincide"
                Case "147"
                    Str_Msg_NumErro = "[147] -  Erro na autenticação"
                Case "148"
                    Str_Msg_NumErro = "[148] -  Erro na impressão de cheque"
                Case "149"
                    Str_Msg_NumErro = "[149] -  Data não pertence ao século XXI"
                Case "150"
                    Str_Msg_NumErro = "[150] -  Usuário já programado"
                Case "151"
                    Str_Msg_NumErro = "[151] -  Descrição do pagamento já utilizada"
                Case "152"
                    Str_Msg_NumErro = "[152] -  Descrição do totalizador já utilizada"
                Case "153"
                    Str_Msg_NumErro = "[153] -  Descrição do RG já utilizada"
                Case "154"
                    Str_Msg_NumErro = "[154] -  Já tem desconto após acréscimo ( ou vice versa )"
                Case "155"
                    Str_Msg_NumErro = "[155] -  Já programou 15 totalizadores para ICMS"
                Case "156"
                    Str_Msg_NumErro = "[156] -  Já programou 15 totalizadores para ISS"
                Case "157"
                    Str_Msg_NumErro = "[157] -  MFD com problemas"
                Case "158"
                    Str_Msg_NumErro = "[158] -  Razão social excede 48 caracteres"
                Case "159"
                    Str_Msg_NumErro = "[159] -  Nome fantasia excede 48 caracteres"
                Case "160"
                    Str_Msg_NumErro = "[160] -  Endereço excede 120 caracteres"
                Case "161"
                    Str_Msg_NumErro = "[161] -  Identificação do programa aplicativo ausente"
                Case "162"
                    Str_Msg_NumErro = "[162] -  Valor de desconto supera valor acumulado em totalizador"
                Case "163"
                    Str_Msg_NumErro = "[163] -  Número de parcelas no pagamento não pode exceder 24"
                Case "164"
                    Str_Msg_NumErro = "[164] -  MFD não cadastrada"
                Case "165"
                    Str_Msg_NumErro = "[165] -  Excedeu limite de impressão de FD ( capacidade na MF esgotada )"
                Case "166"
                    Str_Msg_NumErro = "[166] -  Efetivado é igual ao estornado"
                Case "167"
                    Str_Msg_NumErro = "[167] -  Símbolo da moeda já programado"
                Case "168"
                    Str_Msg_NumErro = "[168] -  UF inválida"
                Case "169"
                    Str_Msg_NumErro = "[169] -  UF já programada"
                Case "170"
                    Str_Msg_NumErro = "[170] -  Erro gravando UF"
                Case "171"
                    Str_Msg_NumErro = "[171] - Leitor CMC-7 não instalado"
                Case "172"
                    Str_Msg_NumErro = "[172] -  Erro de leitura do código CMC-7"
                Case "173"
                    Str_Msg_NumErro = "[173] -  Autenticação não permitida"
                Case "174 "
                    Str_Msg_NumErro = "[174] -  Operação somente com mecanismo matricial de impacto"
                Case "175"
                    Str_Msg_NumErro = "[175] -  Coordenadas de cheque inválidas"
                Case "176"
                    Str_Msg_NumErro = "[176] -  Impressão do verso do cheque somente após a impressão da frente"
                Case "177"
                    Str_Msg_NumErro = "[177] -  Indice do bitmap inválido"
                Case "178"
                    Str_Msg_NumErro = "[178] -  Bitmap de tamanho inválido"
                Case "179"
                    Str_Msg_NumErro = "[179] -  Última RZ a mais de 30 dias. Comando de RZ deve informar data correta"
                Case "184"
                    Str_Msg_NumErro = "[184] -  Parâmetro só pode ser “A” ou “T”"
                Case "185"
                    Str_Msg_NumErro = "[185] -  Falta unidade doproduto"
                Case "186"
                    Str_Msg_NumErro = "[186] -  Velocidade não permitida"
                Case "187"
                    Str_Msg_NumErro = "[187] -  Código repetido"
                Case "188"
                    Str_Msg_NumErro = "[188] -  Fora dos limites"
                Case "189"
                    Str_Msg_NumErro = "[189] -  Já identificou o consumidor"
                Case "190"
                    Str_Msg_NumErro = "[190] -  Número de Fabricação incorreto"
                Case "191"
                    Str_Msg_NumErro = "[191] -  Informação disponível não corresponde a MF informada"
                Case "192"
                    Str_Msg_NumErro = "[192] -  MF já em uso"
                Case "193"
                    Str_Msg_NumErro = "[193] -  Falha não recuperável durante a operação"
                Case "194"
                    Str_Msg_NumErro = "[194] -  Opção inválida"
                Case "195"
                    Str_Msg_NumErro = "[195] -  Parâmetros inválidos"
                Case "196"
                    Str_Msg_NumErro = "[196] -  Caracter HEXA inválido"
                Case "197"
                    Str_Msg_NumErro = "[197] -  Valor insuficiente de pagamento"
                Case "198"
                    Str_Msg_NumErro = "[198] -  IE inválido"
                Case "199"
                    Str_Msg_NumErro = "[199] -  IM inválido"
                Case "301"
                    Str_Msg_NumErro = "[301] -  CFBP Inibido"
                Case "302"
                    Str_Msg_NumErro = "[302] -  Modalidade de Transporte inválida"
                Case "303"
                    Str_Msg_NumErro = "[303] -  Categoria de Transporte inválida"
                Case "304"
                    Str_Msg_NumErro = "[304] -  UF incompatível"
                Case "305"
                    Str_Msg_NumErro = "[305] -  Comando disponível apenas em CF genérico"
                Case "400"
                    Str_Msg_NumErro = "[400] -  Chave não carregada"
                Case "401"
                    Str_Msg_NumErro = "[401] -  Chave inválida"
                Case "402"
                    Str_Msg_NumErro = "[402] -  Erro na decodificação"
                Case "403"
                    Str_Msg_NumErro = "[403] -  Erro na codificação"
                Case Else ' Se o NumErro desconhecido
                    Str_Msg_NumErro = "[" + Str_Msg_NumErro + "] - Erro Desconhecido!"
            End Select
       
        Else
        'Se Erro = 0
            Str_Msg_NumErro = "[0] - Sem Erro"
        End If
    
       'solicito a interpretação do numero de aviso e mostro na tela
        If (Int_NumAviso <> 0) Then
        
            Select Case Int_NumAviso
            
                Case "1"
                    Str_Msg_NumAviso = "[1] - Papel Acabando"
                Case "2"
                     Str_Msg_NumAviso = "[2] - Tampa aberta"
                Case "3"
                    Str_Msg_NumAviso = "[4] - Bateria fraca"
                Case "4"
                    Str_Msg_NumAviso = "[40] - Compactando"
                Case Else ' Se o NumAviso desconhecido
                    Str_Msg_NumAviso = "[" + Str_Msg_NumAviso + "] - Aviso Desconhecido!"
            End Select
        Else
        'Se Aviso = 0 (ok)
            Str_Msg_NumAviso = "[0] - Sem Aviso"
        End If
                
       If nTipoVerificacao = 0 Then
            MsgBox "Retorno do Metodo = " + Str_Msg_Retorno_Metodo & vbcrlk & _
            "Num.Erro = " & Str_Msg_NumErro & vbCrLf & _
            "Num.Aviso = " + Str_Msg_NumAviso, vbInformation, "Daruma Framework"
       End If
       
      
    Else 'SE RETORNO = 1 (OK)

        'FR_MostraAvisoErro.Show
        'FR_MostraAvisoErro.lblRetorno.Caption = "Retorno do Metodo = [1] - Operação realizada com sucesso"
        'FR_MostraAvisoErro.lblErro.Caption = "Num.Erro = " + "[0] Sem Erros"
        'FR_MostraAvisoErro.lblAviso.Caption = "Num.Aviso = " + "[0] Sem Avisos"

      
    End If
    
    
Exit Function
skdjskdj:
MsgBox Err.Description

End Function


Function DarumaFramework_VerificarImpLigada() As Boolean
On Error GoTo skdjskdj
Dim bRet As Boolean
Dim iRetorno  As Integer

iRetorno = rVerificarImpressoraLigada_ECF_Daruma()

If iRetorno = 1 Then
    bRet = True
End If

DarumaFramework_VerificarImpLigada = bRet
        
Exit Function
skdjskdj:
MsgBox Err.Description
        
End Function


Function DarumaFrameoork_CancelamentoCupomNoMeio() As Integer
On Error GoTo dfjdkfjdk

         nRetCancelamento = 0
         nNaoConseguiCancelar = 0
         While nRetCancelamento <> 1
               nRetCancelamento = iCFCancelar_ECF_Daruma()
               If nRetCancelamento <> 1 Then
                  If MsgBox("Não foi possivel cancelar o CUPOM FISCAL. Favor ligar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                     nRetCancelamento = 1
                     nNaoConseguiCancelar = 1
                  End If
                End If
        Wend
        If nNaoConseguiCancelar = 1 Then
           nRetCancelamento = 0
        End If
        DarumaFrameoork_CancelamentoCupomNoMeio = nRetCancelamento
Exit Function
dfjdkfjdk:
MsgBox Err.Description
Resume Next

End Function

Function DarumaFramework_IniciarStatus() As Boolean
On Error GoTo sdjskjdsk

    Darumaframework_vrTesteECF = Array( _
    "1|e|1|Em MIT (Ligado com o jumper aberto)|Modo Fiscal", _
    "2|e|1|MF esgotada ou em erro irrecuperável|MF Disponível", _
    "3|e|1|MFDE esgotada ou em erro irrecuperável|MFDE Disponível", _
    "4|m|0|Dia fiscal não aberto|Em jornada fiscal", _
    "5|e|1|Já emitiu RZ não pendente hoje|Ainda não emitiu RZ hoje (com dia fiscal aberto)", _
    "6|e|1|RZ do dia anterior pendente|Não há RZ pendente", _
    "8|e|1|Bobina de papel ausente|Bobina de papel presente", _
    "11|e|1|ECF Off Line|ECF On Line", _
    "12|e|1|Algum documento aberto|Nenhum documento aberto", _
    "13|e|1|Aguardando papel|Papel carregado (bobina)", _
    "17|e|1|Tampa aberta|Tampa fechada", _
    "18|e|1|Tampa de cabeça térmica aberta|Tampa de cabeça térmica fechada")
    
    DarumaFramework_IniciarStatus = True
Exit Function
sdjskjdsk:
MsgBox Err.Description
End Function

Function DarumaFramework_VerificarStatus(Optional nIndiceTeste As Integer) As String
On Error GoTo skdjsk
If nIndiceTeste > 0 Then
    Darumaframework_indice = nIndiceTeste
End If
If IsEmpty(Darumaframework_vrTesteECF) Then
    'If UBound(Darumaframework_vrTesteECF) < 0 Then
       If Not DarumaFramework_IniciarStatus() Then
           DarumaFramework_VerificarStatus = ""
           Exit Function
       End If
   ' End If
End If

If Darumaframework_indice <= UBound(Darumaframework_vrTesteECF) Then
    Dim clRetorno As New Collection
    Dim nIndice As Integer
    Dim iRetorno As Long
    
    
    szStatus = Space(150)
    
    Dim vrDadosTeste As Variant
    
    vrDadosTeste = Split(Darumaframework_vrTesteECF(Darumaframework_indice), "|")
        
    nIndice = vrDadosTeste(0)
    
    rConsultaStatusImpressoraInt_ECF_Daruma nIndice, iRetorno
    
If LTrim(RTrim(CStr(iRetorno))) = vrDadosTeste(2) Then
        DarumaFramework_VerificarStatus = vrDadosTeste(3) & "-(" & vrDadosTeste(1) & ")"
    Else
        DarumaFramework_VerificarStatus = vrDadosTeste(4)
    End If
    
    Darumaframework_indice = Darumaframework_indice + 1
    
Else
    Darumaframework_indice = 0
    DarumaFramework_VerificarStatus = "TERMINOU"
End If

Exit Function
skdjsk:
MsgBox Err.Description
 DarumaFramework_VerificarStatus = "ERRO"
End Function


Function Darumaframework_DataMovimentoECF() As String
On Error GoTo skdjskj

Dim strRetorno As String

strRetorno = Space(8)

rRetornarInformacao_ECF_Daruma "70", strRetorno
If Len(Trim(strRetorno)) = 8 Then
    Darumaframework_DataMovimentoECF = FormatarStringEmData(strRetorno, "dd/mm/aaaaa", "/")
End If
 Exit Function
skdjskj:
 MsgBox Err.Description
End Function

Function Darumaframework_COO_ATUAL_ECF() As String
On Error GoTo skdjskj

Dim strRetorno As String

strRetorno = Space(6)

rRetornarInformacao_ECF_Daruma "26", strRetorno
If Len(Trim(strRetorno)) = 6 Then
    Darumaframework_COO_ATUAL_ECF = strRetorno
End If
 Exit Function
skdjskj:
 MsgBox Err.Description
End Function

Function Darumaframework_NumeroSerieECF() As String
On Error GoTo skdjskj

Dim strRetorno As String

strRetorno = Space(21)

rRetornarInformacao_ECF_Daruma "78", strRetorno
If Len(Trim(strRetorno)) = 21 Then
    Darumaframework_NumeroSerieECF = strRetorno
End If
 Exit Function
skdjskj:
 MsgBox Err.Description
End Function


