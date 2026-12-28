Attribute VB_Name = "sweda"



' Funções de Inicialização
Public Declare Function ECF_AlteraSimboloMoeda Lib "CONVECF.DLL" (ByVal SimboloMoeda As String) As Integer

       
Public Declare Function ECF_ProgramaAliquota Lib "CONVECF.DLL" (ByVal aliquota As String, ByVal ICMS_ISS As Integer) As Integer

Public Declare Function ECF_ProgramaHorarioVerao Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_NomeiaDepartamento Lib "CONVECF.DLL" (ByVal indice As Integer, ByVal Departamento As String) As Integer

Public Declare Function ECF_NomeiaTotalizadorNaoSujeitoIcms Lib "CONVECF.DLL" (ByVal indice As Integer, ByVal Totalizador As String) As Integer

Public Declare Function ECF_ProgramaArredondamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ProgramaTruncamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LinhasEntreCupons Lib "CONVECF.DLL" (ByVal Linhas As Integer) As Integer

Public Declare Function ECF_EspacoEntreLinhas Lib "CONVECF.DLL" (ByVal Dots As Integer) As Integer

Public Declare Function ECF_ForcaImpactoAgulhas Lib "CONVECF.DLL" (ByVal ForcaImpacto As Integer) As Integer

' Funções do Cupom Fiscal
Public Declare Function ECF_AbreCupom Lib "CONVECF.DLL" (ByVal CGC_CPF As String) As Integer

Public Declare Function ECF_VendeItem Lib "CONVECF.DLL" (ByVal codigo As String, ByVal descricao As String, ByVal aliquota As String, ByVal TpQuant As String, ByVal Quantidade As String, ByVal CasasDecimais As Integer, ByVal ValorUnitario As String, ByVal TipoDesconto As String, ByVal Desconto As String) As Integer

Public Declare Function ECF_CancelaItemAnterior Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_CancelaItemGenerico Lib "CONVECF.DLL" (ByVal NumeroItem As String) As Integer

Public Declare Function ECF_CancelaCupom Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_FechaCupomResumido Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal mensagem As String) As Integer


Public Declare Function ECF_FechaCupom Lib "CONVECF.DLL" (ByVal FormaPag As String, ByVal DiscAcre As String, ByVal TipoDescAcre As String, ByVal ValAcreDesc As String, ByVal valorpago As String, ByVal mensagem As String) As Integer

Public Declare Function ECF_VendeItemDepartamento Lib "CONVECF.DLL" (ByVal codigo As String, ByVal descricao As String, ByVal aliquota As String, ByVal ValorUnitario As String, ByVal Quantidade As String, ByVal Acrescimo As String, ByVal Desconto As String, ByVal IndiceDepartamento As String, ByVal UnidadeMedida As String) As Integer

Public Declare Function ECF_AumentaDescricaoItem Lib "CONVECF.DLL" (ByVal descricao As String) As Integer


Public Declare Function ECF_UsaUnidadeMedida Lib "CONVECF.DLL" (ByVal UnidadeMedida As String) As Integer

Public Declare Function ECF_EstornoFormasPagamento Lib "CONVECF.DLL" (ByVal FormaOrigem As String, ByVal FormaDestino As String, ByVal valor As String) As Integer

Public Declare Function ECF_IniciaFechamentoCupom Lib "CONVECF.DLL" (ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimoDesconto As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamento Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal ValorFormaPagamento As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamentoDescricaoForma Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal ValorFormaPagamento As String, ByVal DescricaoOpcional As String) As Integer

Public Declare Function ECF_TerminaFechamentoCupom Lib "CONVECF.DLL" (ByVal mensagem As String) As Integer

' Funções dos Relatórios Fiscais
Public Declare Function ECF_LeituraX Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeituraXSerial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ReducaoZ Lib "CONVECF.DLL" (ByVal Data As String, ByVal Hora As String) As Integer

Public Declare Function ECF_RelatorioGerencial Lib "CONVECF.DLL" (ByVal cTexto As String) As Integer

Public Declare Function ECF_RelatorioGerencialTEF Lib "CONVECF.DLL" (ByVal cTexto As String) As Integer


Public Declare Function ECF_FechaRelatorioGerencial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeituraMemoriaFiscalData Lib "CONVECF.DLL" (ByVal cDataInicial As String, ByVal cDataFinal As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalReducao Lib "CONVECF.DLL" (ByVal cReducaoInicial As String, ByVal cReducaoFinal As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalSerialData Lib "CONVECF.DLL" (ByVal cDataInicial As String, ByVal cDataFinal As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalSerialReducao Lib "CONVECF.DLL" (ByVal cReducaoInicial As String, ByVal cReducaoFinal As String) As Integer

' Funções das Operações Não Fiscais
Public Declare Function ECF_RecebimentoNaoFiscal Lib "CONVECF.DLL" (ByVal IndiceTotalizador As String, ByVal valor As String, ByVal FormaPagamento As String) As Integer

Public Declare Function ECF_AbreComprovanteNaoFiscalVinculado Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal valor As String, ByVal NumeroCupom As String) As Integer

Public Declare Function ECF_UsaComprovanteNaoFiscalVinculado Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_UsaComprovanteNaoFiscalVinculadoTEF Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_FechaComprovanteNaoFiscalVinculado Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_Sangria Lib "CONVECF.DLL" (ByVal valor As String) As Integer

Public Declare Function ECF_Suprimento Lib "CONVECF.DLL" (ByVal valor As String, ByVal FormaPagamento As String) As Integer

' Funções de Informação da Impressora
Public Declare Function ECF_NumeroSerie Lib "CONVECF.DLL" (ByVal NumeroSerie As String) As Integer

Public Declare Function ECF_SubTotal Lib "CONVECF.DLL" (ByVal SubTotal As String) As Integer

Public Declare Function ECF_NumeroCupom Lib "CONVECF.DLL" (ByVal NumeroCupom As String) As Integer

Public Declare Function ECF_VersaoFirmware Lib "CONVECF.DLL" (ByVal VersaoFirmware As String) As Integer

Public Declare Function ECF_CGC_IE Lib "CONVECF.DLL" (ByVal CGC As String, ByVal IE As String) As Integer

Public Declare Function ECF_GrandeTotal Lib "CONVECF.DLL" (ByVal GrandeTotal As String) As Integer

Public Declare Function ECF_Cancelamentos Lib "CONVECF.DLL" (ByVal ValorCancelamentos As String) As Integer

Public Declare Function ECF_Descontos Lib "CONVECF.DLL" (ByVal ValorDescontos As String) As Integer

Public Declare Function ECF_NumeroOperacoesNaoFiscais Lib "CONVECF.DLL" (ByVal NumeroOperacoes As String) As Integer

Public Declare Function ECF_NumeroCuponsCancelados Lib "CONVECF.DLL" (ByVal NumeroCancelamentos As String) As Integer

Public Declare Function ECF_NumeroIntervencoes Lib "CONVECF.DLL" (ByVal NumeroIntervencoes As String) As Integer

Public Declare Function ECF_NumeroReducoes Lib "CONVECF.DLL" (ByVal NumeroReducoes As String) As Integer

Public Declare Function ECF_NumeroSubstituicoesProprietario Lib "CONVECF.DLL" (ByVal NumeroSubstituicoes As String) As Integer

Public Declare Function ECF_UltimoItemVendido Lib "CONVECF.DLL" (ByVal NumeroItem As String) As Integer

Public Declare Function ECF_ClicheProprietario Lib "CONVECF.DLL" (ByVal Cliche As String) As Integer

Public Declare Function ECF_NumeroCaixa Lib "CONVECF.DLL" (ByVal NumeroCaixa As String) As Integer

Public Declare Function ECF_NumeroLoja Lib "CONVECF.DLL" (ByVal NumeroLoja As String) As Integer

Public Declare Function ECF_SimboloMoeda Lib "CONVECF.DLL" (ByVal SimboloMoeda As String) As Integer

Public Declare Function ECF_MinutosLigada Lib "CONVECF.DLL" (ByVal Minutos As String) As Integer

Public Declare Function ECF_MinutosImprimindo Lib "CONVECF.DLL" (ByVal Minutos As String) As Integer

Public Declare Function ECF_VerificaModoOperacao Lib "CONVECF.DLL" (ByVal modo As String) As Integer

Public Declare Function ECF_VerificaEpromConectada Lib "CONVECF.DLL" (ByVal Flag As String) As Integer

Public Declare Function ECF_FlagsFiscais Lib "CONVECF.DLL" (ByRef Flag As Integer) As Integer

Public Declare Function ECF_ValorPagoUltimoCupom Lib "CONVECF.DLL" (ByVal ValorCupom As String) As Integer

Public Declare Function ECF_DataHoraImpressora Lib "CONVECF.DLL" (ByVal Data As String, ByVal Hora As String) As Integer

Public Declare Function ECF_ContadoresTotalizadoresNaoFiscais Lib "CONVECF.DLL" (ByVal Contadores As String) As Integer

Public Declare Function ECF_VerificaTotalizadoresNaoFiscais Lib "CONVECF.DLL" (ByVal Totalizadores As String) As Integer

Public Declare Function ECF_DataHoraReducao Lib "CONVECF.DLL" (ByVal Data As String, ByVal Hora As String) As Integer

Public Declare Function ECF_DataMovimento Lib "CONVECF.DLL" (ByVal Data As String) As Integer

Public Declare Function ECF_VerificaTruncamento Lib "CONVECF.DLL" (ByVal Flag As String) As Integer

Public Declare Function ECF_Acrescimos Lib "CONVECF.DLL" (ByVal ValorAcrescimos As String) As Integer

Public Declare Function ECF_ContadorBilhetePassagem Lib "CONVECF.DLL" (ByVal ContadorPassagem As String) As Integer

Public Declare Function ECF_VerificaAliquotasIss Lib "CONVECF.DLL" (ByVal AliquotasIss As String) As Integer

Public Declare Function ECF_VerificaFormasPagamento Lib "CONVECF.DLL" (ByVal formas As String) As Integer

Public Declare Function ECF_VerificaRecebimentoNaoFiscal Lib "CONVECF.DLL" (ByVal Recebimentos As String) As Integer

Public Declare Function ECF_VerificaDepartamentos Lib "CONVECF.DLL" (ByVal Departamentos As String) As Integer

Public Declare Function ECF_VerificaTipoImpressora Lib "CONVECF.DLL" (ByRef TipoImpressora As String) As Integer

Public Declare Function ECF_VerificaTotalizadoresParciais Lib "CONVECF.DLL" (ByVal cTotalizadores As String) As Integer

Public Declare Function ECF_RetornoAliquotas Lib "CONVECF.DLL" (ByVal cAliquotas As String) As Integer

Public Declare Function ECF_DadosUltimaReducao Lib "CONVECF.DLL" (ByVal DadosReducao As String) As Integer

Public Declare Function ECF_MonitoramentoPapel Lib "CONVECF.DLL" (ByRef Linhas As String) As Integer

Public Declare Function ECF_ValorFormaPagamento Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal valor As String) As Integer

Public Declare Function ECF_ValorTotalizadorNaoFiscal Lib "CONVECF.DLL" (ByVal Totalizador As String, ByVal valor As String) As Integer

' Funções de Autenticação
Public Declare Function ECF_Autenticacao Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ProgramaCaracterAutenticacao Lib "CONVECF.DLL" (ByVal Parametros As String) As Integer

' Funções de Gaveta de Dinheiro
Public Declare Function ECF_AcionaGaveta Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaEstadoGaveta Lib "CONVECF.DLL" (ByRef EstadoGaveta As Integer) As Integer

' Funções de Impressão de Cheques
Public Declare Function ECF_ProgramaMoedaSingular Lib "CONVECF.DLL" (ByVal MoedaSingular As String) As Integer

Public Declare Function ECF_ProgramaMoedaPlural Lib "CONVECF.DLL" (ByVal MoedaPlural As String) As Integer

Public Declare Function ECF_CancelaImpressaoCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaStatusCheque Lib "CONVECF.DLL" (ByRef StatusCheque As Integer) As Integer

Public Declare Function ECF_ImprimeCheque Lib "CONVECF.DLL" (ByVal banco As String, ByVal valor As String, ByVal Favorecido As String, ByVal cidade As String, ByVal Data As String, ByVal mensagem As String) As Integer

Public Declare Function ECF_IncluiCidadeFavorecido Lib "CONVECF.DLL" (ByVal cidade As String, ByVal Favorecido As String) As Integer

' Funções de Bilhete de Passagem
Public Declare Function ECF_AbreBilhetePassagem Lib "CONVECF.DLL" (ByVal ImprimeValorFinal As String, ByVal ImprimeEnfatizado As String, ByVal LocalEmbarque As String, ByVal destino As String, ByVal Linha As String, ByVal Prefixo As String, ByVal Agente As String, ByVal Agencia As String, ByVal Data As String, ByVal Hora As String, ByVal Poltrona As String, ByVal Plataforma As String) As Integer

' Outras Funções
Public Declare Function ECF_ResetaImpressora Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AbrePortaSerial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaEstadoImpressora Lib "CONVECF.DLL" (ByRef ACK As Integer, ByRef ST1 As Integer, ByRef ST2 As Integer) As Integer

Public Declare Function ECF_RetornoImpressora Lib "CONVECF.DLL" (ByRef ACK As Integer, ByRef ST1 As Integer, ByRef ST2 As Integer) As Integer

Public Declare Function ECF_FechaPortaSerial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaImpressoraLigada Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_MapaResumo Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_RelatorioTipo60Analitico Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_RelatorioTipo60Mestre Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImprimeConfiguracoesImpressora Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImprimeDepartamentos Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AberturaDoDia Lib "CONVECF.DLL" (ByVal valor As String, ByVal FormaPagamento As String) As Integer

Public Declare Function ECF_FechamentoDoDia Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImpressaoCarne Lib "CONVECF.DLL" (ByVal TITULO As String, ByVal Percelas As String, ByVal datas As Integer, ByVal Quantidade As Integer, ByVal texto As String, ByVal cliente As String, ByVal RG_CPF As String, ByVal Cupom As String, ByVal Vias As Integer, ByVal Assina As Integer) As Integer

Public Declare Function ECF_InfoBalanca Lib "CONVECF.DLL" (ByVal Porta As String, ByVal Modelo As Integer, ByVal Peso As String, ByVal PrecoKilo As String, ByVal Total As String) As Integer

Public Declare Function ECF_DadosSintegra Lib "CONVECF.DLL" (ByVal dataInicial As String, ByVal DataFinal As String) As Integer

Public Declare Function ECF_IniciaModoTEF Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_FinalizaModoTEF Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VersaoDll Lib "CONVECF.DLL" (ByVal Versao As String) As Integer

Public Declare Function ECF_RegistrosTipo60 Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeArquivoRetorno Lib "CONVECF.DLL" (ByVal Retorno As String) As Integer

' Funções da Impressora Fiscal MFD
Public Declare Function ECF_AbreCupomMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer

Public Declare Function ECF_CancelaCupomMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer


Public Declare Function ECF_ProgramaFormaPagamentoMFD Lib "CONVECF.DLL" (ByVal FormaPagto As String, ByVal OperacaoTef As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamentoMFD Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal ValorFormaPagamento As String, ByVal parcelas As String, ByVal DescricaoFormaPagto As String) As Integer

Public Declare Function ECF_CupomAdicionalMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AcrescimoDescontoItemMFD Lib "CONVECF.DLL" (ByVal item As String, ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimoDesconto As String) As Integer

Public Declare Function ECF_NomeiaRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal indice As String, ByVal descricao As String) As Integer

Public Declare Function ECF_AutenticacaoMFD Lib "CONVECF.DLL" (ByVal Linhas As String, ByVal texto As String) As Integer

Public Declare Function ECF_AbreComprovanteNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal valor As String, ByVal NumeroCupom As String, ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer

Public Declare Function ECF_ReimpressaoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AbreRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer

Public Declare Function ECF_EfetuaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal IndiceTotalizador As String, ByVal ValorRecebimento As String) As Integer

Public Declare Function ECF_IniciaFechamentoRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimo As String, ByVal ValorDesconto As String) As Integer

Public Declare Function ECF_FechaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal mensagem As String) As Integer

Public Declare Function ECF_CancelaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer

Public Declare Function ECF_AbreRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal indice As String) As Integer

Public Declare Function ECF_UsaRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_UsaRelatorioGerencialMFDTEF Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_SegundaViaNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_EstornoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal endereco As String) As Integer

Public Declare Function ECF_NumeroSerieMFD Lib "CONVECF.DLL" (ByVal NumeroSerie As String) As Integer

Public Declare Function ECF_VersaoFirmwareMFD Lib "CONVECF.DLL" (ByVal VersaoFirmware As String) As Integer

Public Declare Function ECF_CNPJMFD Lib "CONVECF.DLL" (ByVal CNPJ As String) As Integer

Public Declare Function ECF_InscricaoEstadualMFD Lib "CONVECF.DLL" (ByVal InscricaoEstadual As String) As Integer

Public Declare Function ECF_InscricaoMunicipalMFD Lib "CONVECF.DLL" (ByVal InscricaoMunicipal As String) As Integer

Public Declare Function ECF_TempoOperacionalMFD Lib "CONVECF.DLL" (ByVal TempoOperacional As String) As Integer

Public Declare Function ECF_MinutosEmitindoDocumentosFiscaisMFD Lib "CONVECF.DLL" (ByVal Minutos As String) As Integer

Public Declare Function ECF_ContadoresTotalizadoresNaoFiscaisMFD Lib "CONVECF.DLL" (ByVal Contadores As String) As Integer

Public Declare Function ECF_VerificaTotalizadoresNaoFiscaisMFD Lib "CONVECF.DLL" (ByVal Totalizadores As String) As Integer

Public Declare Function ECF_VerificaFormasPagamentoMFD Lib "CONVECF.DLL" (ByVal FormasPagamento As String) As Integer

Public Declare Function ECF_VerificaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal Recebimentos As String) As Integer

Public Declare Function ECF_VerificaRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal Relatorios As String) As Integer

Public Declare Function ECF_ContadorComprovantesCreditoMFD Lib "CONVECF.DLL" (ByVal Comprovantes As String) As Integer

Public Declare Function ECF_ContadorOperacoesNaoFiscaisCanceladasMFD Lib "CONVECF.DLL" (ByVal OperacoesCanceladas As String) As Integer

Public Declare Function ECF_ContadorRelatoriosGerenciaisMFD Lib "CONVECF.DLL" (ByVal Relatorios As String) As Integer

Public Declare Function ECF_ContadorCupomFiscalMFD Lib "CONVECF.DLL" (ByVal CuponsEmitidos As String) As Integer

Public Declare Function ECF_ContadorFitaDetalheMFD Lib "CONVECF.DLL" (ByVal ContadorFita As String) As Integer

Public Declare Function ECF_ComprovantesNaoFiscaisNaoEmitidosMFD Lib "CONVECF.DLL" (ByVal Comprovantes As String) As Integer

Public Declare Function ECF_NumeroSerieMemoriaMFD Lib "CONVECF.DLL" (ByVal NumeroSerieMFD As String) As Integer

Public Declare Function ECF_ReducoesRestantesMFD Lib "CONVECF.DLL" (ByVal Reducoes As String) As Integer

Public Declare Function ECF_MarcaModeloTipoMFD Lib "CONVECF.DLL" (ByVal Marca As String, ByVal Modelo As String, ByVal TIPO As String) As Integer

Public Declare Function ECF_VerificaTotalizadoresParciaisMFD Lib "CONVECF.DLL" (ByVal Totalizadores As String) As Integer

Public Declare Function ECF_DadosUltimaReducaoMFD Lib "CONVECF.DLL" (ByVal DadosReducao As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalDataMFD Lib "CONVECF.DLL" (ByVal dataInicial As String, ByVal DataFinal As String, ByVal FlagLeitura As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalReducaoMFD Lib "CONVECF.DLL" (ByVal ReducaoInicial As String, ByVal ReducaoFinal As String, ByVal FlagLeitura As String) As Integer

Public Declare Function ECF_LeituraMemoriaFiscalSerialDataMFD Lib "CONVECF.DLL" (ByVal dataInicial As String, ByVal DataFinal As String, ByVal FlagLeitura As String) As Integer


Public Declare Function ECF_LeituraMemoriaFiscalSerialReducaoMFD Lib "CONVECF.DLL" (ByVal ReducaoInicial As String, ByVal ReducaoFinal As String, ByVal FlagLeitura As String) As Integer

Public Declare Function ECF_LeituraChequeMFD Lib "CONVECF.DLL" (ByVal CodigoCMC7 As String) As Integer

Public Declare Function ECF_ImprimeChequeMFD Lib "CONVECF.DLL" (ByVal NumeroBanco As String, ByVal valor As String, ByVal Favorecido As String, ByVal cidade As String, ByVal Data As String, ByVal mensagem As String, ByVal ImpressaoVerso As String, ByVal Linhas As String) As Integer

Public Declare Function ECF_HabilitaDesabilitaRetornoEstendidoMFD Lib "CONVECF.DLL" (ByVal FlagRetorno As String) As Integer

Public Declare Function ECF_RetornoImpressoraMFD Lib "CONVECF.DLL" (ByRef ACK As Integer, ByRef ST1 As Integer, ByRef ST2 As Integer, ByRef ST3 As Integer) As Integer

Public Declare Function ECF_AbreBilhetePassagemMFD Lib "CONVECF.DLL" (ByVal Embarque As String, ByVal destino As String, ByVal Linha As String, ByVal Agencia As String, ByVal Data As String, ByVal Hora As String, ByVal Poltrona As String, ByVal Plataforma As String, ByVal TipoPassagem As String, ByVal RGCLIENTE As String, ByVal NomeCliente As String, ByVal EnderecoCliente As String, ByVal UFDetino As String) As Integer

Public Declare Function ECF_CancelaAcrescimoDescontoItemMFD Lib "CONVECF.DLL" (ByVal cFlag As String, ByVal cItem As String) As Integer

Public Declare Function ECF_SubTotalizaCupomMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_SubTotalizaRecebimentoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_TotalLivreMFD Lib "CONVECF.DLL" (ByVal cMemoriaLivre As String) As Integer

Public Declare Function ECF_TamanhoTotalMFD Lib "CONVECF.DLL" (ByVal cTamMFD As String) As Integer

Public Declare Function ECF_AcrescimoDescontoSubtotalRecebimentoMFD Lib "CONVECF.DLL" (ByVal cFlag As String, ByVal cTipo As String, ByVal cValor As String) As Integer

Public Declare Function ECF_AcrescimoDescontoSubtotalMFD Lib "CONVECF.DLL" (ByVal cFlag As String, ByVal cTipo As String, ByVal cValor As String) As Integer

Public Declare Function ECF_CancelaAcrescimoDescontoSubtotalMFD Lib "CONVECF.DLL" (ByVal cFlag As String) As Integer

Public Declare Function ECF_CancelaAcrescimoDescontoSubtotalRecebimentoMFD Lib "CONVECF.DLL" (ByVal cFlag As String) As Integer

Public Declare Function ECF_TotalizaCupomMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_TotalizaRecebimentoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_PercentualLivreMFD Lib "CONVECF.DLL" (ByVal cMemoriaLivre As String) As Integer

Public Declare Function ECF_DataHoraUltimoDocumentoMFD Lib "CONVECF.DLL" (ByVal cDataHora As String) As Integer

Public Declare Function ECF_MapaResumoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_RelatorioTipo60AnaliticoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ValorFormaPagamentoMFD Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal valor As String) As Integer

Public Declare Function ECF_ValorTotalizadorNaoFiscalMFD Lib "CONVECF.DLL" (ByVal Totalizador As String, ByVal valor As String) As Integer

Public Declare Function ECF_MarcaModeloTipoImpressoraMFD Lib "CONVECF.DLL" (ByVal Marca As String, ByVal Modelo As String, ByVal TIPO As String) As Integer

Public Declare Function ECF_VerificaEstadoImpressoraMFD Lib "CONVECF.DLL" (ByRef ACK As Integer, ByRef ST1 As Integer, ByRef ST2 As Integer, ByRef ST3 As Integer) As Integer

Public Declare Function ECF_IniciaFechamentoCupomMFD Lib "CONVECF.DLL" (ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimo As String, ByVal ValorDesconto As String) As Integer


Public Declare Function ECF_RelatorioSintegraMFD Lib "CONVECF.DLL" (ByVal Relatorios As Integer, ByVal Arquivo As String, ByVal Mes As String, ByVal cAno As String, ByVal RazaoSocial As String, ByVal endereco As String, ByVal Numero As String, ByVal Complemento As String, ByVal Bairro As String, ByVal cidade As String, ByVal CEP As String, ByVal Telefone As String, ByVal Fax As String, ByVal Contato As String) As Integer

Public Declare Function ECF_GeraRelatorioSintegraMFD Lib "CONVECF.DLL" (ByVal Relatorios As Integer, ByVal ArquivoOrigem As String, ByVal ArquivoDestino As String, ByVal Mes As String, ByVal cAno As String, ByVal RazaoSocial As String, ByVal endereco As String, ByVal Numero As String, ByVal Complemento As String, ByVal Bairro As String, ByVal cidade As String, ByVal CEP As String, ByVal Telefone As String, ByVal Fax As String, ByVal Contato As String) As Integer

Public Declare Function ECF_CancelaItemNaoFiscalMFD Lib "CONVECF.DLL" (ByVal NumeroItem As String) As Integer

Public Declare Function ECF_AcrescimoItemNaoFiscalMFD Lib "CONVECF.DLL" (ByVal NumeroItem As String, ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimoDesconto As String) As Integer

Public Declare Function ECF_CancelaAcrescimoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal NumeroItem As String, ByVal AcrescimoDesconto As String) As Integer

Public Declare Function ECF_TerminaFechamentoCupomCodigoBarrasMFD Lib "CONVECF.DLL" (ByVal cMensagem As String, ByVal cTipoCodigo As String, ByVal cCodigo As String, ByVal iAltura As Integer, ByVal iLargura As Integer, ByVal iPosicaoCaracteres As Integer, ByVal iFonte As Integer, ByVal iMargem As Integer, ByVal iCorrecaoErros As Integer, ByVal iColunas As Integer) As Integer

Public Declare Function ECF_ImprimeClicheMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImprimeInformacaoChequeMFD Lib "CONVECF.DLL" (ByVal Posicao As Integer, ByVal Linhas As Integer, ByVal mensagem As String) As Integer

Public Declare Function ECF_DownloadMF Lib "CONVECF.DLL" (ByVal Arquivo As String) As Integer

Public Declare Function ECF_DownloadMFD Lib "CONVECF.DLL" (ByVal Arquivo As String, ByVal TipoDownload As String, ByVal ParametroInicial As String, ByVal ParametroFinal As String, ByVal UsuarioECF As String) As Integer

Public Declare Function ECF_FormatoDadosMFD Lib "CONVECF.DLL" (ByVal ArquivoOrigem As String, ByVal ArquivoDestino As String, ByVal TipoFormato As String, ByVal TipoDownload As String, ByVal ParametroInicial As String, ByVal ParametroFinal As String, ByVal UsuarioECF As String) As Integer

Public Declare Function ECF_AtivaDesativaVendaUmaLinhaMFD Lib "CONVECF.DLL" (ByVal iFlag As Integer) As Integer

Public Declare Function ECF_AtivaDesativaAlinhamentoEsquerdaMFD Lib "CONVECF.DLL" (ByVal iFlag As Integer) As Integer

Public Declare Function ECF_AtivaDesativaCorteProximoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AtivaDesativaTratamentoONOFFLineMFD Lib "CONVECF.DLL" (ByVal iFlag As Integer) As Integer

Public Declare Function ECF_StatusEstendidoMFD Lib "CONVECF.DLL" (ByRef iStatus As Integer) As Integer

Public Declare Function ECF_VerificaFlagCorteMFD Lib "CONVECF.DLL" (ByRef iFlag As Integer) As Integer

Public Declare Function ECF_TempoRestanteComprovanteMFD Lib "CONVECF.DLL" (ByVal cTempo As String) As Integer

Public Declare Function ECF_UFProprietarioMFD Lib "CONVECF.DLL" (ByVal cUF As String) As Integer

Public Declare Function ECF_GrandeTotalUltimaReducaoMFD Lib "CONVECF.DLL" (ByVal cGT As String) As Integer

Public Declare Function ECF_DataMovimentoUltimaReducaoMFD Lib "CONVECF.DLL" (ByVal cdata As String) As Integer

Public Declare Function ECF_SubTotalComprovanteNaoFiscalMFD Lib "CONVECF.DLL" (ByVal cSubTotal As String) As Integer

Public Declare Function ECF_InicioFimCOOsMFD Lib "CONVECF.DLL" (ByVal cCOOIni As String, ByVal cCOOFim As String) As Integer


Public Declare Function ECF_InicioFimGTsMFD Lib "CONVECF.DLL" (ByVal cGTIni As String, ByVal cGTFim As String) As Integer

' Função para Configuração dos Códigos de Barras
Public Declare Function ECF_ConfiguraCodigoBarrasMFD Lib "CONVECF.DLL" (ByVal Altura As Integer, ByVal Largura As Integer, ByVal PosicaoCaracteres As Integer, ByVal Fonte As Integer, ByVal Margem As Integer) As Integer

' Funções para Impressão dos Códigos de Barras
Public Declare Function ECF_CodigoBarrasUPCAMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasUPCEMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasEAN13MFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasEAN8MFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE39MFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE93MFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE128MFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasITFMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODABARMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasISBNMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasMSIMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasPLESSEYMFD Lib "CONVECF.DLL" (ByVal codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasPDF417MFD Lib "CONVECF.DLL" (ByVal NivelCorrecaoErros As Integer, ByVal Altura As Integer, ByVal Largura As Integer, ByVal Colunas As Integer, ByVal codigo As String) As Integer



' Novas Funções

Public Declare Function ECF_VendeItemTresDecimais Lib "CONVECF.DLL" (ByVal codigo As String, ByVal nome As String, ByVal aliquota As String, ByVal quant As String, ByVal valor As String, ByVal tipoacrdesc As String, ByVal perc As String) As Integer

Public Declare Function ECF_IdentificaConsumidor Lib "CONVECF.DLL" (ByVal nomei As String, ByVal endi As String, ByVal cpfi As String) As Integer

Public Declare Function ECF_EmitirCupomAdicional Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_AbreRelatorioGerencial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_EnviarTextoCNF Lib "CONVECF.DLL" (ByVal cTexto As String) As Integer


Public Declare Function ECF_AbreRecebimentoNaoFiscal Lib "CONVECF.DLL" (ByVal indice As String, ByVal tipoacred As String, ByVal acredesci As String, ByVal receb As String, ByVal texto As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamentoNaoFiscal Lib "CONVECF.DLL" (ByVal legenda As String, ByVal valor As String, ByVal texto As String) As Integer

Public Declare Function ECF_FundoCaixa Lib "CONVECF.DLL" (ByVal valor As String, ByVal legenda As String) As Integer

Public Declare Function ECF_ReducaoZAjustaDataHora Lib "CONVECF.DLL" (ByVal cdata As String, ByVal chora As String) As Integer

Public Declare Function ECF_VerificaDocAutenticacao Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AutenticacaoStr Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_ProgramaFormasPagamento Lib "CONVECF.DLL" (ByVal Modal As String) As Integer

Public Declare Function ECF_ProgramaOperador Lib "CONVECF.DLL" (ByVal oper As String) As Integer

Public Declare Function ECF_CfgFechaAutomaticoCupom Lib "CONVECF.DLL" (ByVal fac As String) As Integer

Public Declare Function ECF_CfgRedZAutomatico Lib "CONVECF.DLL" (ByVal zauto As String) As Integer

Public Declare Function ECF_CfgHorarioVerao Lib "CONVECF.DLL" (ByVal verao As String) As Integer

Public Declare Function ECF_CfgCupomAdicional Lib "CONVECF.DLL" (ByVal adicional As String) As Integer

Public Declare Function ECF_Registry Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_Registry_AlteraRegistry Lib "CONVECF.DLL" (ByVal chave As String, ByVal valori As String) As Integer

Public Declare Function ECF_Registry_Path Lib "CONVECF.DLL" (ByVal path As String) As Integer

Public Declare Function ECF_Registry_PathMFD Lib "CONVECF.DLL" (ByVal path As String) As Integer

Public Declare Function ECF_Registry_ZAutomatica Lib "CONVECF.DLL" (ByVal zauto As String) As Integer

Public Declare Function ECF_Registry_Verao Lib "CONVECF.DLL" (ByVal verao As String) As Integer

Public Declare Function ECF_Registry_Log Lib "CONVECF.DLL" (ByVal log As String) As Integer

Public Declare Function ECF_Registry_AplMensagem1 Lib "CONVECF.DLL" (ByVal apl As String) As Integer

Public Declare Function ECF_Registry_AplMensagem2 Lib "CONVECF.DLL" (ByVal apl As String) As Integer


Public Declare Function ECF_Registry_Default Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_Registry_RetornaValor Lib "CONVECF.DLL" (ByVal ecf As String, ByVal chave As String, ByVal valor As String) As Integer

Public Declare Function ECF_StatusCupomFiscal Lib "CONVECF.DLL" (ByVal cupa As String) As Integer

Public Declare Function ECF_StatusRelatorioGerencial Lib "CONVECF.DLL" (ByVal rela As String) As Integer

Public Declare Function ECF_StatusComprovanteNaoFiscalVinculado Lib "CONVECF.DLL" (ByVal vinc As String) As Integer

Public Declare Function ECF_StatusComprovanteNaoFiscalNaoVinculado Lib "CONVECF.DLL" (ByVal nvinc As String) As Integer

Public Declare Function ECF_VerificaModeloEcf Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaHorarioVerao Lib "CONVECF.DLL" (ByVal verao As String) As Integer

Public Declare Function ECF_VerificaZPendente Lib "CONVECF.DLL" (ByVal zpen As String) As Integer

Public Declare Function ECF_VerificaDiaAberto Lib "CONVECF.DLL" (ByVal diaa As String) As Integer

Public Declare Function ECF_VerificaDescricaoFormasPagamento Lib "CONVECF.DLL" (ByVal formas As String) As Integer

Public Declare Function ECF_VerificaFormasPagamentoEx Lib "CONVECF.DLL" (ByVal FormasPagamento As String) As Integer


Public Declare Function ECF_VerificaTotalizadoresNaoFiscaisEx Lib "CONVECF.DLL" (ByVal Recebimento As String) As Integer

Public Declare Function ECF_ClicheProprietarioEx Lib "CONVECF.DLL" (ByVal ClicheProprietario As String) As Integer

Public Declare Function ECF_RegistraNumeroSerie Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaNumeroSerie Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_COO Lib "CONVECF.DLL" (ByVal COOi As String, ByVal COOf As String) As Integer

Public Declare Function ECF_LerAliquotasComIndice Lib "CONVECF.DLL" (ByVal taxas As String) As Integer

Public Declare Function ECF_VendaBruta Lib "CONVECF.DLL" (ByVal vbruta As String) As Integer

Public Declare Function ECF_UltimaFormaPagamento Lib "CONVECF.DLL" (ByVal nome As String, ByVal valor As String) As Integer

Public Declare Function ECF_PalavraStatus Lib "CONVECF.DLL" (ByVal status As String) As Integer

Public Declare Function ECF_PalavraStatusBinario Lib "CONVECF.DLL" (ByVal status As String) As Integer

Public Declare Function ECF_RetornaErroExtendido Lib "CONVECF.DLL" (ByVal status As String) As Integer

Public Declare Function ECF_RetornaAcrescimoNF Lib "CONVECF.DLL" (ByVal acnf As String) As Integer

Public Declare Function ECF_RetornaCFCancelados Lib "CONVECF.DLL" (ByVal cfc As String) As Integer

Public Declare Function ECF_RetornaCNFCancelados Lib "CONVECF.DLL" (ByVal nfc As String) As Integer

Public Declare Function ECF_RetornaCLX Lib "CONVECF.DLL" (ByVal clx As String) As Integer

Public Declare Function ECF_RetornaCNFNV Lib "CONVECF.DLL" (ByVal Recebimento As String) As Integer

Public Declare Function ECF_RetornaCNFV Lib "CONVECF.DLL" (ByVal Vinculado As String) As Integer

Public Declare Function ECF_RetornaCOO Lib "CONVECF.DLL" (ByVal COO As String) As Integer

Public Declare Function ECF_RetornaCRO Lib "CONVECF.DLL" (ByVal cro As String) As Integer

Public Declare Function ECF_RetornaCRZ Lib "CONVECF.DLL" (ByVal crz As String) As Integer

Public Declare Function ECF_RetornaCRZRestante Lib "CONVECF.DLL" (ByVal sRed As String) As Integer

Public Declare Function ECF_RetornaCancelamentoNF Lib "CONVECF.DLL" (ByVal cnf As String) As Integer

Public Declare Function ECF_RetornaDescontoNF Lib "CONVECF.DLL" (ByVal dnf As String) As Integer

Public Declare Function ECF_RetornaGNF Lib "CONVECF.DLL" (ByVal gnf As String) As Integer

Public Declare Function ECF_RetornaTempoImprimindo Lib "CONVECF.DLL" (ByVal MinutosImprimindo) As Integer

Public Declare Function ECF_RetornaTempoLigado Lib "CONVECF.DLL" (ByVal MinutosLigada) As Integer

Public Declare Function ECF_RetornaTotalPagamentos Lib "CONVECF.DLL" (ByVal FormasPagamento As String) As Integer

Public Declare Function ECF_RetornaTroco Lib "CONVECF.DLL" (ByVal troco As String) As Integer

Public Declare Function ECF_RetornaRegistradoresNaoFiscais Lib "CONVECF.DLL" (ByVal rnf As String) As Integer

Public Declare Function ECF_RetornaRegistradoresFiscais Lib "CONVECF.DLL" (ByVal rf As String) As Integer

Public Declare Function ECF_RetornaValorComprovanteNaoFiscal Lib "CONVECF.DLL" (ByVal indice As String, ByVal valor As String) As Integer

Public Declare Function ECF_RetornaIndiceComprovanteNaoFiscal Lib "CONVECF.DLL" (ByVal nome As String, ByVal indice As String) As Integer

Public Declare Function ECF_CasasDecimaisProgramada Lib "CONVECF.DLL" (ByVal dval As String, ByVal dqt As String) As Integer

Public Declare Function ECF_TempoEsperaCheque Lib "CONVECF.DLL" (ByVal segundos As String) As Integer

Public Declare Function ECF_StatusCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImprimirCheque Lib "CONVECF.DLL" (ByVal banco As String, ByVal cidade As String, ByVal cdata As String, ByVal nominal As String, ByVal valor As String, ByVal pos As String) As Integer

Public Declare Function ECF_ImprimirVersoCheque Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_LiberarCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeituraCodigoMICR Lib "CONVECF.DLL" (ByVal cmc7 As String) As Integer

Public Declare Function ECF_CancelarCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ProgramarLeiauteCheque Lib "CONVECF.DLL" (ByVal banco As String, ByVal geometria As String) As Integer

Public Declare Function ECF_LeituraLeiautesCheques Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_DescontoSobreItemVendido Lib "CONVECF.DLL" (ByVal item As String, ByVal tipodesc As String, ByVal valor As String) As Integer

Public Declare Function ECF_AcrescimosICMSISS Lib "CONVECF.DLL" (ByVal vaicms As String, ByVal vaiss As String) As Integer

Public Declare Function ECF_CancelamentosICMSISS Lib "CONVECF.DLL" (ByVal vcicms As String, ByVal vciss As String) As Integer

Public Declare Function ECF_DescontosICMSISS Lib "CONVECF.DLL" (ByVal vdicms As String, ByVal vdiss As String) As Integer

Public Declare Function ECF_LeituraInformacaoUltimoDoc Lib "CONVECF.DLL" (ByVal PAR1 As String, ByVal PAR2 As String) As Integer

Public Declare Function ECF_VerificaRelatorioGerencialProgMFD Lib "CONVECF.DLL" (ByVal sRG As String) As Integer

Public Declare Function ECF_SegundaViaCNFV Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_CancelamentoCNFV Lib "CONVECF.DLL" (ByVal ignorado As String) As Integer


Public Declare Function ECF_TEF_ImprimirRespostaCartao Lib "CONVECF.DLL" (ByVal path As String, ByVal forma As String, ByVal trava As String, ByVal valor As String) As Integer

Public Declare Function ECF_TEF_ImprimirResposta Lib "CONVECF.DLL" (ByVal path As String, ByVal forma As String, ByVal trava As String) As Integer

Public Declare Function ECF_TEF_FechaRelatorio Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_TEF_EsperarArquivo Lib "CONVECF.DLL" (ByVal path As String, ByVal segundos As String, ByVal trava As String) As Integer

Public Declare Function ECF_TEF_TravarTeclado Lib "CONVECF.DLL" (ByVal trava As String) As Integer

Public Declare Function ECF_ApagaTabelaNomesNaoFiscais Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaNomesFormasdePagamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaAliquotas Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaNomesRelatoriosGerenciais Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ArquivoSintegra2004MFD Lib "CONVECF.DLL" (ByVal itipo As Integer, ByVal cArquivo As String, ByVal cMes As String, ByVal cAno As String, ByVal cMesf As String, ByVal cAnof As String, ByVal cRazaoSocial As String, ByVal cEndereco As String, ByVal cNumero As String, ByVal cComplemento As String, ByVal cBairro As String, ByVal cCidade As String, ByVal cUF As String, ByVal cCEP As String, ByVal cTelefone As String, ByVal cFax As String, ByVal cContato As String) As Integer


Public Declare Function ECF_LigaDesligaJanelas Lib "CONVECF.DLL" (ByVal impressora As String, ByVal resto As String) As Integer


'Novas Funções


Public Declare Function ECF_EnviarLogotipoCliche Lib "CONVECF.DLL" (ByVal path As String) As Integer


Public Declare Function ECF_GravarLogotipoCliche Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_ExcluirLogotipoCliche Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_ProgramarParametrosDiversos Lib "CONVECF.DLL" (ByVal ecf As String, ByVal loja As String, ByVal extra As String, ByVal qt As String, ByVal iss As String) As Integer


Public Declare Function ECF_ProgramarCliche Lib "CONVECF.DLL" (ByVal razao As String, ByVal fantasia As String, ByVal endereco As String) As Integer


Public Declare Function ECF_RetornaTipoEcf Lib "CONVECF.DLL" (ByVal TIPO As String) As Integer


Public Declare Function ECF_TabelaMercadoriasServicos3404 Lib "CONVECF.DLL" (ByVal destino As String, ByVal inicio As String, ByVal fim As String) As Integer


Public Declare Function ECF_ProgramarTotalizadoresNaoTributados Lib "CONVECF.DLL" (ByVal f As String, ByVal i As String, ByVal n As String, ByVal fs As String, ByVal iss As String, ByVal ns As String) As Integer


Public Declare Function ECF_ReproduzirMemoriaFiscalMFD Lib "CONVECF.DLL" (ByVal TIPO As String, ByVal fxai As String, ByVal fxaf As String, ByVal asc As String, ByVal bin As String) As Integer


Public Declare Function ECF_GeraRFD Lib "CONVECF.DLL" (ByVal area As String) As Integer


Public Declare Function ECF_GeraRegistrosCAT52MFD Lib "CONVECF.DLL" (ByVal pathbin As String, ByVal datas As String) As Integer


Public Declare Function ECF_ConfigurarECF Lib "CONVECF.DLL" (ByVal gui As String, ByVal velo As String, ByVal modo As String, ByVal beep As String) As Integer


Public Declare Function ECF_DataHoraGravacaoUsuarioSWBasicoMFAdicional Lib "CONVECF.DLL" (ByVal datusu As String, ByVal datsof As String, ByVal Ind As String) As Integer


Public Declare Function ECF_FlagsFiscais3MFD Lib "CONVECF.DLL" (ByRef Flag As Integer) As Integer


Function TesteSweda()
            
End Function

