Attribute VB_Name = "ModulosSweda"
' Funções de Inicialização
Public Declare Function ECF_AlteraSimboloMoeda Lib "CONVECF.DLL" (ByVal SimboloMoeda As String) As Integer

       
Public Declare Function ECF_ProgramaAliquota Lib "CONVECF.DLL" (ByVal Aliquota As String, ByVal ICMS_ISS As Integer) As Integer

Public Declare Function ECF_ProgramaHorarioVerao Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_NomeiaDepartamento Lib "CONVECF.DLL" (ByVal Indice As Integer, ByVal Departamento As String) As Integer

Public Declare Function ECF_NomeiaTotalizadorNaoSujeitoIcms Lib "CONVECF.DLL" (ByVal Indice As Integer, ByVal Totalizador As String) As Integer

Public Declare Function ECF_ProgramaArredondamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ProgramaTruncamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LinhasEntreCupons Lib "CONVECF.DLL" (ByVal Linhas As Integer) As Integer

Public Declare Function ECF_EspacoEntreLinhas Lib "CONVECF.DLL" (ByVal Dots As Integer) As Integer

Public Declare Function ECF_ForcaImpactoAgulhas Lib "CONVECF.DLL" (ByVal ForcaImpacto As Integer) As Integer

' Funções do Cupom Fiscal
Public Declare Function ECF_AbreCupom Lib "CONVECF.DLL" (ByVal CGC_CPF As String) As Integer

Public Declare Function ECF_VendeItem Lib "CONVECF.DLL" (ByVal Codigo As String, ByVal descricao As String, ByVal Aliquota As String, ByVal TpQuant As String, ByVal Quantidade As String, ByVal CasasDecimais As Integer, ByVal ValorUnitario As String, ByVal TipoDesconto As String, ByVal Desconto As String) As Integer

Public Declare Function ECF_CancelaItemAnterior Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_CancelaItemGenerico Lib "CONVECF.DLL" (ByVal NumeroItem As String) As Integer

Public Declare Function ECF_CancelaCupom Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_FechaCupomResumido Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal mensagem As String) As Integer


Public Declare Function ECF_FechaCupom Lib "CONVECF.DLL" (ByVal FormaPag As String, ByVal DiscAcre As String, ByVal TipoDescAcre As String, ByVal ValAcreDesc As String, ByVal valorpago As String, ByVal mensagem As String) As Integer

Public Declare Function ECF_VendeItemDepartamento Lib "CONVECF.DLL" (ByVal Codigo As String, ByVal descricao As String, ByVal Aliquota As String, ByVal ValorUnitario As String, ByVal Quantidade As String, ByVal Acrescimo As String, ByVal Desconto As String, ByVal IndiceDepartamento As String, ByVal UnidadeMedida As String) As Integer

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

Public Declare Function ECF_VerificaModoOperacao Lib "CONVECF.DLL" (ByVal Modo As String) As Integer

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

Public Declare Function ECF_ProgramaCaracterAutenticacao Lib "CONVECF.DLL" (ByVal parametros As String) As Integer

' Funções de Gaveta de Dinheiro
Public Declare Function ECF_AcionaGaveta Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaEstadoGaveta Lib "CONVECF.DLL" (ByRef EstadoGaveta As Integer) As Integer

' Funções de Impressão de Cheques
Public Declare Function ECF_ProgramaMoedaSingular Lib "CONVECF.DLL" (ByVal MoedaSingular As String) As Integer

Public Declare Function ECF_ProgramaMoedaPlural Lib "CONVECF.DLL" (ByVal MoedaPlural As String) As Integer

Public Declare Function ECF_CancelaImpressaoCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VerificaStatusCheque Lib "CONVECF.DLL" (ByRef StatusCheque As Integer) As Integer

Public Declare Function ECF_ImprimeCheque Lib "CONVECF.DLL" (ByVal Banco As String, ByVal valor As String, ByVal Favorecido As String, ByVal Cidade As String, ByVal Data As String, ByVal mensagem As String) As Integer

Public Declare Function ECF_IncluiCidadeFavorecido Lib "CONVECF.DLL" (ByVal Cidade As String, ByVal Favorecido As String) As Integer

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

Public Declare Function ECF_ImpressaoCarne Lib "CONVECF.DLL" (ByVal TITULO As String, ByVal Percelas As String, ByVal datas As Integer, ByVal Quantidade As Integer, ByVal texto As String, ByVal cliente As String, ByVal RG_CPF As String, ByVal cupom As String, ByVal vias As Integer, ByVal assina As Integer) As Integer

Public Declare Function ECF_InfoBalanca Lib "CONVECF.DLL" (ByVal Porta As String, ByVal Modelo As Integer, ByVal Peso As String, ByVal precoKilo As String, ByVal Total As String) As Integer

Public Declare Function ECF_DadosSintegra Lib "CONVECF.DLL" (ByVal dataInicial As String, ByVal DataFinal As String) As Integer

Public Declare Function ECF_IniciaModoTEF Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_FinalizaModoTEF Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_VersaoDll Lib "CONVECF.DLL" (ByVal Versao As String) As Integer

Public Declare Function ECF_RegistrosTipo60 Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeArquivoRetorno Lib "CONVECF.DLL" (ByVal retorno As String) As Integer

' Funções da Impressora Fiscal MFD
Public Declare Function ECF_AbreCupomMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer

Public Declare Function ECF_CancelaCupomMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer


Public Declare Function ECF_ProgramaFormaPagamentoMFD Lib "CONVECF.DLL" (ByVal FormaPagto As String, ByVal OperacaoTef As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamentoMFD Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal ValorFormaPagamento As String, ByVal parcelas As String, ByVal DescricaoFormaPagto As String) As Integer

Public Declare Function ECF_CupomAdicionalMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AcrescimoDescontoItemMFD Lib "CONVECF.DLL" (ByVal Item As String, ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimoDesconto As String) As Integer

Public Declare Function ECF_NomeiaRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal Indice As String, ByVal descricao As String) As Integer

Public Declare Function ECF_AutenticacaoMFD Lib "CONVECF.DLL" (ByVal Linhas As String, ByVal texto As String) As Integer

Public Declare Function ECF_AbreComprovanteNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal FormaPagamento As String, ByVal valor As String, ByVal NumeroCupom As String, ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer

Public Declare Function ECF_ReimpressaoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_AbreRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer

Public Declare Function ECF_EfetuaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal IndiceTotalizador As String, ByVal ValorRecebimento As String) As Integer

Public Declare Function ECF_IniciaFechamentoRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal AcrescimoDesconto As String, ByVal TipoAcrescimoDesconto As String, ByVal ValorAcrescimo As String, ByVal ValorDesconto As String) As Integer

Public Declare Function ECF_FechaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal mensagem As String) As Integer

Public Declare Function ECF_CancelaRecebimentoNaoFiscalMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer

Public Declare Function ECF_AbreRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal Indice As String) As Integer

Public Declare Function ECF_UsaRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_UsaRelatorioGerencialMFDTEF Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_SegundaViaNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_EstornoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal nome As String, ByVal Endereco As String) As Integer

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

Public Declare Function ECF_ImprimeChequeMFD Lib "CONVECF.DLL" (ByVal NumeroBanco As String, ByVal valor As String, ByVal Favorecido As String, ByVal Cidade As String, ByVal Data As String, ByVal mensagem As String, ByVal ImpressaoVerso As String, ByVal Linhas As String) As Integer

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


Public Declare Function ECF_RelatorioSintegraMFD Lib "CONVECF.DLL" (ByVal Relatorios As Integer, ByVal Arquivo As String, ByVal Mes As String, ByVal cAno As String, ByVal RazaoSocial As String, ByVal Endereco As String, ByVal Numero As String, ByVal Complemento As String, ByVal Bairro As String, ByVal Cidade As String, ByVal CEP As String, ByVal Telefone As String, ByVal Fax As String, ByVal Contato As String) As Integer

Public Declare Function ECF_GeraRelatorioSintegraMFD Lib "CONVECF.DLL" (ByVal Relatorios As Integer, ByVal ArquivoOrigem As String, ByVal ArquivoDestino As String, ByVal Mes As String, ByVal cAno As String, ByVal RazaoSocial As String, ByVal Endereco As String, ByVal Numero As String, ByVal Complemento As String, ByVal Bairro As String, ByVal Cidade As String, ByVal CEP As String, ByVal Telefone As String, ByVal Fax As String, ByVal Contato As String) As Integer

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

Public Declare Function ECF_DataMovimentoUltimaReducaoMFD Lib "CONVECF.DLL" (ByVal cData As String) As Integer

Public Declare Function ECF_SubTotalComprovanteNaoFiscalMFD Lib "CONVECF.DLL" (ByVal cSubTotal As String) As Integer

Public Declare Function ECF_InicioFimCOOsMFD Lib "CONVECF.DLL" (ByVal cCOOIni As String, ByVal cCOOFim As String) As Integer


Public Declare Function ECF_InicioFimGTsMFD Lib "CONVECF.DLL" (ByVal cGTIni As String, ByVal cGTFim As String) As Integer

' Função para Configuração dos Códigos de Barras
Public Declare Function ECF_ConfiguraCodigoBarrasMFD Lib "CONVECF.DLL" (ByVal Altura As Integer, ByVal Largura As Integer, ByVal PosicaoCaracteres As Integer, ByVal Fonte As Integer, ByVal Margem As Integer) As Integer

' Funções para Impressão dos Códigos de Barras
Public Declare Function ECF_CodigoBarrasUPCAMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasUPCEMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasEAN13MFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasEAN8MFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE39MFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE93MFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODE128MFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasITFMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasCODABARMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasISBNMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasMSIMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasPLESSEYMFD Lib "CONVECF.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ECF_CodigoBarrasPDF417MFD Lib "CONVECF.DLL" (ByVal NivelCorrecaoErros As Integer, ByVal Altura As Integer, ByVal Largura As Integer, ByVal Colunas As Integer, ByVal Codigo As String) As Integer



' Novas Funções

Public Declare Function ECF_VendeItemTresDecimais Lib "CONVECF.DLL" (ByVal Codigo As String, ByVal nome As String, ByVal Aliquota As String, ByVal quant As String, ByVal valor As String, ByVal tipoacrdesc As String, ByVal perc As String) As Integer

Public Declare Function ECF_IdentificaConsumidor Lib "CONVECF.DLL" (ByVal nomei As String, ByVal endi As String, ByVal cpfi As String) As Integer

Public Declare Function ECF_EmitirCupomAdicional Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_AbreRelatorioGerencial Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_EnviarTextoCNF Lib "CONVECF.DLL" (ByVal cTexto As String) As Integer


Public Declare Function ECF_AbreRecebimentoNaoFiscal Lib "CONVECF.DLL" (ByVal Indice As String, ByVal tipoacred As String, ByVal acredesci As String, ByVal receb As String, ByVal texto As String) As Integer

Public Declare Function ECF_EfetuaFormaPagamentoNaoFiscal Lib "CONVECF.DLL" (ByVal legenda As String, ByVal valor As String, ByVal texto As String) As Integer

Public Declare Function ECF_FundoCaixa Lib "CONVECF.DLL" (ByVal valor As String, ByVal legenda As String) As Integer

Public Declare Function ECF_ReducaoZAjustaDataHora Lib "CONVECF.DLL" (ByVal cData As String, ByVal chora As String) As Integer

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

Public Declare Function ECF_Registry_Path Lib "CONVECF.DLL" (ByVal Path As String) As Integer

Public Declare Function ECF_Registry_PathMFD Lib "CONVECF.DLL" (ByVal Path As String) As Integer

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

Public Declare Function ECF_RetornaCRZ Lib "CONVECF.DLL" (ByVal CRZ As String) As Integer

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

Public Declare Function ECF_RetornaValorComprovanteNaoFiscal Lib "CONVECF.DLL" (ByVal Indice As String, ByVal valor As String) As Integer

Public Declare Function ECF_RetornaIndiceComprovanteNaoFiscal Lib "CONVECF.DLL" (ByVal nome As String, ByVal Indice As String) As Integer

Public Declare Function ECF_CasasDecimaisProgramada Lib "CONVECF.DLL" (ByVal dval As String, ByVal dqt As String) As Integer

Public Declare Function ECF_TempoEsperaCheque Lib "CONVECF.DLL" (ByVal segundos As String) As Integer

Public Declare Function ECF_StatusCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ImprimirCheque Lib "CONVECF.DLL" (ByVal Banco As String, ByVal Cidade As String, ByVal cData As String, ByVal nominal As String, ByVal valor As String, ByVal Pos As String) As Integer

Public Declare Function ECF_ImprimirVersoCheque Lib "CONVECF.DLL" (ByVal texto As String) As Integer

Public Declare Function ECF_LiberarCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_LeituraCodigoMICR Lib "CONVECF.DLL" (ByVal cmc7 As String) As Integer

Public Declare Function ECF_CancelarCheque Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ProgramarLeiauteCheque Lib "CONVECF.DLL" (ByVal Banco As String, ByVal geometria As String) As Integer

Public Declare Function ECF_LeituraLeiautesCheques Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_DescontoSobreItemVendido Lib "CONVECF.DLL" (ByVal Item As String, ByVal tipodesc As String, ByVal valor As String) As Integer

Public Declare Function ECF_AcrescimosICMSISS Lib "CONVECF.DLL" (ByVal vaicms As String, ByVal vaiss As String) As Integer

Public Declare Function ECF_CancelamentosICMSISS Lib "CONVECF.DLL" (ByVal vcicms As String, ByVal vciss As String) As Integer

Public Declare Function ECF_DescontosICMSISS Lib "CONVECF.DLL" (ByVal vdicms As String, ByVal vdiss As String) As Integer

Public Declare Function ECF_LeituraInformacaoUltimoDoc Lib "CONVECF.DLL" (ByVal cPar1 As String, ByVal cPar2 As String) As Integer

Public Declare Function ECF_VerificaRelatorioGerencialProgMFD Lib "CONVECF.DLL" (ByVal sRG As String) As Integer

Public Declare Function ECF_SegundaViaCNFV Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_CancelamentoCNFV Lib "CONVECF.DLL" (ByVal ignorado As String) As Integer


Public Declare Function ECF_TEF_ImprimirRespostaCartao Lib "CONVECF.DLL" (ByVal Path As String, ByVal Forma As String, ByVal trava As String, ByVal valor As String) As Integer

Public Declare Function ECF_TEF_ImprimirResposta Lib "CONVECF.DLL" (ByVal Path As String, ByVal Forma As String, ByVal trava As String) As Integer

Public Declare Function ECF_TEF_FechaRelatorio Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_TEF_EsperarArquivo Lib "CONVECF.DLL" (ByVal Path As String, ByVal segundos As String, ByVal trava As String) As Integer

Public Declare Function ECF_TEF_TravarTeclado Lib "CONVECF.DLL" (ByVal trava As String) As Integer

Public Declare Function ECF_ApagaTabelaNomesNaoFiscais Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaNomesFormasdePagamento Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaAliquotas Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ApagaTabelaNomesRelatoriosGerenciais Lib "CONVECF.DLL" () As Integer

Public Declare Function ECF_ArquivoSintegra2004MFD Lib "CONVECF.DLL" (ByVal itipo As Integer, ByVal cArquivo As String, ByVal cMes As String, ByVal cAno As String, ByVal cMesf As String, ByVal cAnof As String, ByVal cRazaoSocial As String, ByVal cEndereco As String, ByVal cNumero As String, ByVal cComplemento As String, ByVal cBairro As String, ByVal cCidade As String, ByVal cUF As String, ByVal cCEP As String, ByVal cTelefone As String, ByVal cFax As String, ByVal cContato As String) As Integer


Public Declare Function ECF_LigaDesligaJanelas Lib "CONVECF.DLL" (ByVal impressora As String, ByVal Resto As String) As Integer


'Novas Funções


Public Declare Function ECF_EnviarLogotipoCliche Lib "CONVECF.DLL" (ByVal Path As String) As Integer


Public Declare Function ECF_GravarLogotipoCliche Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_ExcluirLogotipoCliche Lib "CONVECF.DLL" () As Integer


Public Declare Function ECF_ProgramarParametrosDiversos Lib "CONVECF.DLL" (ByVal ecf As String, ByVal loja As String, ByVal extra As String, ByVal qt As String, ByVal iss As String) As Integer


Public Declare Function ECF_ProgramarCliche Lib "CONVECF.DLL" (ByVal razao As String, ByVal fantasia As String, ByVal Endereco As String) As Integer


Public Declare Function ECF_RetornaTipoEcf Lib "CONVECF.DLL" (ByVal TIPO As String) As Integer


Public Declare Function ECF_TabelaMercadoriasServicos3404 Lib "CONVECF.DLL" (ByVal destino As String, ByVal inicio As String, ByVal fim As String) As Integer


Public Declare Function ECF_ProgramarTotalizadoresNaoTributados Lib "CONVECF.DLL" (ByVal f As String, ByVal i As String, ByVal N As String, ByVal fs As String, ByVal iss As String, ByVal ns As String) As Integer


Public Declare Function ECF_ReproduzirMemoriaFiscalMFD Lib "CONVECF.DLL" (ByVal TIPO As String, ByVal fxai As String, ByVal fxaf As String, ByVal asc As String, ByVal bin As String) As Integer


Public Declare Function ECF_GeraRFD Lib "CONVECF.DLL" (ByVal area As String) As Integer


Public Declare Function ECF_GeraRegistrosCAT52MFD Lib "CONVECF.DLL" (ByVal pathbin As String, ByVal datas As String) As Integer


Public Declare Function ECF_ConfigurarECF Lib "CONVECF.DLL" (ByVal gui As String, ByVal velo As String, ByVal Modo As String, ByVal beep As String) As Integer


Public Declare Function ECF_DataHoraGravacaoUsuarioSWBasicoMFAdicional Lib "CONVECF.DLL" (ByVal datusu As String, ByVal datsof As String, ByVal Ind As String) As Integer


Public Declare Function ECF_FlagsFiscais3MFD Lib "CONVECF.DLL" (ByRef Flag As Integer) As Integer

Function VerSeAImpressoraSweedaEstaLigada() As Boolean
On Error GoTo dkjfdkdjk

Dim lImpressoraLigada  As Boolean
Dim lFicaNoLaco  As Boolean

lImpressoraLigada = True
lFicaNoLaco = True

While lFicaNoLaco
    If ECF_VerificaImpressoraLigada() <> 1 Then
       If MsgBox("Impressora não esta ligada. Favor verificar. Deseja tentar novamente a impressão ?", vbYesNo + vbExclamation, "DinnamuS TEF") = vbNo Then
          lFicaNoLaco = False
          lImpressoraLigada = False
       End If
    Else
        lFicaNoLaco = False
    End If
Wend

VerSeAImpressoraSweedaEstaLigada = lImpressoraLigada

Exit Function
dkjfdkdjk:
MsgBox Err.Description
Resume Next
End Function



Public Function VerificaRetornoImpressora_Sweda(Label As String, RetornoBematech As String, TituloJanela As String, UtilizaMensagem As Boolean) As Integer
On Error GoTo skdjskj
    Dim ACK As Integer
    Dim ST1 As Integer
    Dim ST2 As Integer
    Dim ST3 As Integer
    
    Dim RetornaMensagem As Integer
    Dim StringRetorno As String
    Dim ValorRetorno As String
    Dim RetornoStatus As Integer
    Dim mensagem As String
    
    VerificaRetornoImpressora_Sweda = 0
    
    If RetornoBematech = 0 Then
        If UtilizaMensagem Then
          MsgBox "Erro de comunicação com a impressora.", vbOKOnly + vbCritical, TituloJanela
        End If
        Exit Function
    
    ElseIf RetornoBematech = 1 Or RetornoBematech = -27 Then
        If RetornoEstendidoHabilitado = True Then
            RetornoStatus = ECF_RetornoImpressoraMFD(ACK, ST1, ST2, ST3)
            ValorRetorno = Str(ACK) & "," & Str(ST1) & "," & Str(ST2) & "," & Str(ST3)
        
        Else
            RetornoStatus = ECF_RetornoImpressora(ACK, ST1, ST2)
            ValorRetorno = Str(ACK) & "," & Str(ST1) & "," & Str(ST2)
        End If
        
        
        If Label <> "" And RetornoFuncao <> "" Then
            RetornaMensagem = 1
        End If
        
        If ACK = 21 And UtilizaMensagem Then
            MsgBox "Status da Impressora: 21" & vbCr & vbLf & "Comando não executado", vbOKOnly + vbInformation, TituloJanela
            Exit Function
        End If
        
        If (ST1 <> 0 Or ST2 <> 0) Then
                If (ST1 >= 128) Then
                    StringRetorno = "Fim de Papel" & vbCr
                    VerificaRetornoImpressora_Sweda = 4
                    ST1 = ST1 - 128
                End If
                
                If (ST1 >= 64) Then
                    StringRetorno = StringRetorno & "Pouco Papel" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 64
                End If
                
                If (ST1 >= 32) Then
                    StringRetorno = StringRetorno & "Erro no relógio" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 32
                End If
                
                If (ST1 >= 16) Then
                    StringRetorno = StringRetorno & "Impressora em erro" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 16
                End If
                    
                If (ST1 >= 8) Then
                    StringRetorno = StringRetorno & "Primeiro dado do comando não foi Esc" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 8
                End If
                
                If (ST1 >= 4) Then
                    StringRetorno = StringRetorno & "Comando inexistente" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 4
                End If
                    
                If (ST1 >= 2) Then
                    StringRetorno = StringRetorno & "Cupom fiscal aberto" & vbCr
                    VerificaRetornoImpressora_Sweda = 2
                    ST1 = ST1 - 2
                End If
                
                If (ST1 >= 1) Then
                    StringRetorno = StringRetorno & "Número de parâmetros inválido no comando" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST1 = ST1 - 1
                End If
                    
                If (ST2 >= 128) Then
                    StringRetorno = "Tipo de Parâmetro de comando inválido" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 128
                End If
                
                If (ST2 >= 64) Then
                    StringRetorno = StringRetorno & "Memória fiscal lotada" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 64
                End If
                
                If (ST2 >= 32) Then
                    StringRetorno = StringRetorno & "Erro na CMOS" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 32
                End If
                
                If (ST2 >= 16) Then
                    StringRetorno = StringRetorno & "Alíquota não programada" & vbCr
                    VerificaRetornoImpressora_Sweda = 3
                    ST2 = ST2 - 16
                End If
                    
                If (ST2 >= 8) Then
                    StringRetorno = StringRetorno & "Capacidade de alíquota programáveis lotada" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 8
                End If
                
                If (ST2 >= 4) Then
                    StringRetorno = StringRetorno & "Cancelamento não permitido" & vbCr
                    ST2 = ST2 - 4
                End If
                    
                If (ST2 >= 2) Then
                    StringRetorno = StringRetorno & "CGC/IE do proprietário não programados" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 2
                End If
                
                If (ST2 >= 1) Then
                    StringRetorno = StringRetorno & "Comando não executado" & vbCr
                    VerificaRetornoImpressora_Sweda = 99
                    ST2 = ST2 - 1
                End If
                
                If RetornaMensagem Then
                    mensagem = "Status da Impressora: " & ValorRetorno & _
                           vbCr & vbLf & StringRetorno & vbCr & vbLf & _
                           Label & RetornoFuncao
                Else
                    mensagem = "Status da Impressora: " & ValorRetorno & _
                       vbCr & vbLf & StringRetorno
                End If
                
                If UtilizaMensagem Then
                    MsgBox mensagem, vbOKOnly + vbInformation, TituloJanela
                End If
                
                Exit Function
                
        End If 'fim do ST1 <> 0 and ST2 <> 0
        
        If RetornaMensagem Then
            mensagem = Label & RetornoFuncao
        End If
        
        If mensagem <> "" And UtilizaMensagem Then
            MsgBox mensagem, vbOKOnly + vbInformation, TituloJanela
        End If
        
        VerificaRetornoImpressora_Sweda = 1
        
        Exit Function
    
    ElseIf RetornoBematech < 0 Then
        VerificaRetornoImpressora_Sweda = RetornoBematech
        If RetornoBematech = -1 Then
            If UtilizaMensagem Then
                MsgBox "Erro de execução da função.", vbOKOnly + vbCritical, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -2 Then
            If UtilizaMensagem Then
                MsgBox "Parâmetro inválido na função.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -3 Then
            If UtilizaMensagem Then
                MsgBox "Alíquota não programada.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -4 Then
            If UtilizaMensagem Then
                MsgBox "O arquivo de inicialização BemaFI32.ini não foi encontrado no diretório default. " + vbCr + "Por favor, copie esse arquivo para o diretório de sistema do Windows." + vbCr + "Se for o Windows 95 ou 98 é o diretório 'System' se for o Windows NT é o diretório 'System32'.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -5 Then
            If UtilizaMensagem Then
                MsgBox "Erro ao abrir a porta de comunicação.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -6 Then
            If UtilizaMensagem Then
                MsgBox "Impressora desligada ou cabo de comunicação desconectado.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -7 Then
            If UtilizaMensagem Then
                MsgBox "Banco não encontrado no arquivo BemaFI32.ini.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -8 Then
            If UtilizaMensagem Then
                MsgBox "Erro ao criar ou gravar no arquivo status.txt ou retorno.txt.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
            
        ElseIf RetornoBematech = -18 Then
            If UtilizaMensagem Then
                MsgBox "Não foi possível abrir arquivo INTPOS.001 !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
            
        ElseIf RetornoBematech = -19 Then
            If UtilizaMensagem Then
                MsgBox "Parâmetro diferentes !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -20 Then
            If UtilizaMensagem Then
                MsgBox "Transação cancelada pelo Operador !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
            
        ElseIf RetornoBematech = -21 Then
            If UtilizaMensagem Then
                MsgBox "A Transação não foi aprovada !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
            
        ElseIf RetornoBematech = -22 Then
            If UtilizaMensagem Then
                MsgBox "Não foi possível terminal a Impressão !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
            
        ElseIf RetornoBematech = -23 Then
            If UtilizaMensagem Then
                MsgBox "Não foi possível terminal a Operação !", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -24 Then
            If UtilizaMensagem Then
                MsgBox "Forma de pagamento não programada.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -25 Then
            If UtilizaMensagem Then
                MsgBox "Totalizador não fiscal não programado.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -26 Then
            If UtilizaMensagem Then
                MsgBox "Transação já realizada.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        
        ElseIf RetornoBematech = -28 Then
            If UtilizaMensagem Then
                MsgBox "Não há dados para serem impressos.", vbOKOnly + vbExclamation, TituloJanela
            End If
            Exit Function
        End If
    End If
    
    VerificaRetornoImpressora_Sweda = 1
    
Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

Public Function VerificaCupomSwedaAberto() As Boolean
On Error GoTo dkjfdkdjk
    
Dim FlagFiscal As Integer
Dim DescricaoFlagFiscal As String
    
    VerificaCupomSwedaAberto = True
    
    FlagFiscal = 0
    
    retorno = ECF_FlagsFiscais(FlagFiscal)
    
    If (AnalisaFlagsFiscais(FlagFiscal) = 1) Then
        VerificaCupomSwedaAberto = True
        FlagFiscal = 0
        Exit Function
    End If
    
    VerificaCupomSwedaAberto = False

Exit Function
dkjfdkdjk:
MsgBox Err.Description
Resume Next
End Function

Function CancelamentoCupomSwedaNoMeio() As Integer
On Error GoTo dfjdkfjdk

         nRetCancelamento = 0
         nNaoConseguiCancelar = 0
         While nRetCancelamento <> 1
               RetornoBematech = ECF_CancelaCupomMFD("", "", "")
               Call VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Cancelamento de Cupom Fiscal", False)
               nRetCancelamento = RetornoBematech
               If nRetCancelamento < 1 Then
                  If MsgBox("Não foi possivel cancelar o CUPOM FISCAL. Favor ligar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                     nRetCancelamento = 1
                     nNaoConseguiCancelar = 1
                  End If
                End If
        Wend
        If nNaoConseguiCancelar = 1 Then
           nRetCancelamento = 0
        End If
        CancelamentoCupomSwedaNoMeio = nRetCancelamento
Exit Function
dfjdkfjdk:
MsgBox Err.Description
Resume Next

End Function


Function SWEDA_Mensagens() As Collection
On Error GoTo askdjskj
'Abre Porta
Dim clRetorno As New Collection
Dim dataMovim As String
dataMovim = Space(12)
ECF_PalavraStatus (dataMovim)

Set clRetorno = TratrarStatus_Sweda(dataMovim)

Set SWEDA_Mensagens = clRetorno

Exit Function
askdjskj:
MsgBox Err.Description

End Function

Function TratrarStatus_Sweda(cRetorno As String) As Collection
On Error GoTo skdjskjdk

Dim clRetorno As New Collection
Dim clRetornoFuncao As New Collection
Dim cLetra As String
Dim cBinario As String
Dim clRepostasPossiveis As New Collection
Set clRepostasPossiveis = MontaRepostasBit_Sweda()

For i = 1 To Len(cRetorno)
    cLetra = Mid(cRetorno, i, 1)
    cBinario = DecimalToBinary(ConverterHexParaDecimal(cLetra))
    Set clRetorno = TratarRepostasBit_Sweda(clRepostasPossiveis, CInt(i), cBinario)
    For j = 1 To clRetorno.Count
        clRetornoFuncao.Add clRetorno(j)
    Next
Next

Set TratrarStatus_Sweda = clRetornoFuncao
Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Function ConverterHexParaDecimal(cHex As String) As String
On Error GoTo kdfjdkj

Dim nDecimal As Double

nDecimal = Val("&H" & cHex)

ConverterHexParaDecimal = nDecimal

Exit Function
kdfjdkj:
MsgBox Err.Description

End Function
Function DecimalToBinary(StrNumber As String)
On Error GoTo kdjskjd

Dim q
Dim d
Dim r
Dim N

Dim GetValue As String

N = StrNumber
'N |d_
'r  q

'q.d+r=N
'***********
'*r=N-(q.d)*
'***********
d = 2


Do While N >= d
q = Int(N / d)
r = N - (q * d)

N = q

GetValue = GetValue & r

Loop

DecimalToBinary = StrReverse(GetValue & q)
If StrNumber = 1 Then DecimalToBinary = 1

Exit Function
kdjskjd:
MsgBox Err.Description

End Function
Function TratarRepostasBit_Sweda(clRepostasPossiveis As Collection, nNumeroBit As Integer, cBit As String) As Collection
On Error GoTo skdjskj
Dim cResposta As String
Dim clRetorno As New Collection
 
For i = 1 To Len(cBit)
    If Mid(cBit, i, 1) = "1" Then
        cResposta = ProcurarReposta_Sweda(clRepostasPossiveis, "S" & nNumeroBit & "_B" & Len(cBit) - i)
        If Len(Trim(cResposta)) > 0 Then
           clRetorno.Add cResposta
        End If
    End If
Next

Set TratarRepostasBit_Sweda = clRetorno
Exit Function
skdjskj:
MsgBox Err.Description

End Function


Function MontaRepostasBit_Sweda() As Collection
On Error GoTo skdjskj
Dim clRespostas As New Collection

clRespostas.Add "Gaveta aberta.", "S1_B3"
clRespostas.Add "ECF com erro[#]", "S1_B2"
clRespostas.Add "Sem documento para autenticar", "S1_B1"
clRespostas.Add "Fim de papel[#]", "S1_B0"

clRespostas.Add "ECF ligado", "S2_B3"
clRespostas.Add "REDUÇÃO Z pendente[#]", "S2_B1"
clRespostas.Add "Papel acabando", "S2_B0"

clRespostas.Add "ECF em operação", "S3_B3"
clRespostas.Add "Sensor de autenticação habilitado", "S3_B2"
clRespostas.Add "Guilhotina habilitada", "S3_B1"
clRespostas.Add "Fechamento automático de cupom habilitado", "S3_B0"

clRespostas.Add "Relatório Gerencial aberto", "S4_B3"
clRespostas.Add "Cupom Fiscal Aberto", "S4_B2"

clRespostas.Add "Intervenção Técnica – MIT[#]", "S5_B3"
clRespostas.Add "ECF com defeito[#]", "S5_B2"

clRespostas.Add "Programação na próxima REDUÇÃO Z (exceto alíquotas)", "S6_B3"
clRespostas.Add "LEITURA X do início do dia já emitida", "S6_B2"
clRespostas.Add "REDUÇÃO Z já emitida – Dia encerrado[#]", "S6_B1"
clRespostas.Add "Fim de papel[#]", "S6_B0"

clRespostas.Add "Erro de MF[#]", "S10_B3"
clRespostas.Add "Erro de MF[#]", "S10_B2"
clRespostas.Add "Erro de relógio[#]", "S10_B1"


Set MontaRepostasBit_Sweda = clRespostas

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function ProcurarReposta_Sweda(clRepostas As Collection, cIndice As String) As String
On Error GoTo skdjskj
Dim cResposta As String

cResposta = clRepostas(cIndice)

ProcurarReposta_Sweda = cResposta
Exit Function
skdjskj:

End Function


Function DataMovimento_Sweda() As String
On Error GoTo skdjskj
Dim cResposta As String
cResposta = Space(6)
ECF_AbrePortaSerial

ECF_DataMovimento cResposta

ECF_FechaPortaSerial


DataMovimento_Sweda = cResposta
Exit Function
skdjskj:
End Function
