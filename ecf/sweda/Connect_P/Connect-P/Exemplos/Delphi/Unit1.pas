


type PTECFSweda = ^TECFSweda
TEventoMensagemC = procedure (ECF PTECFSweda Texto PChar Extensao As Integer) stdcall

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 1. FUNÇÕES DE INICIALIZAÇÃO APLICAÇÃO/INTERFACE

function SWEDA_CriarInterface (Buffer Pointer = nil Size Integer = 0 EventoMensagem TEventoMensagemC = nil) As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_ConectarECF (Opcao As Integer = 0) As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_ConectarAplicativo(Identificacao PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_DesconectarAplicativo() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_VersaoInterface As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_IdentificarOperadorCaixa(Identificacao PChar) As Integer stdcall external DLL_SWEDA_CONNECT


////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 2. FUNÇÕES PARA EMISSÃO DE DOCUMENTOS

// a. Cupom Fiscal
function SWEDA_AbrirCupomFiscal() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_RegistrarItem (Quantidade PChar Codigo PChar ValorUnitario PChar UnidadeMedida PChar SituacaoTributaria PChar Descricao PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_EmitirCupomAdicional() As Integer stdcall external DLL_SWEDA_CONNECT

// b. Operações Não-Fiscais
function SWEDA_AbrirComprovanteNaoFiscal() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_RegistrarOperacaoNaoFiscal(Denominacao PChar Total PChar) As Integer stdcall external DLL_SWEDA_CONNECT

// c. Registros de vEnd Typea (Cupom Fiscal ou Comprovante de Operações Não-Fiscais)
function SWEDA_RegistrarConsumidor(CNPJ PChar = nil Nome PChar = nil Endereco PChar = nil Rodape As Byte = false) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo PChar Item As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AplicarDescontoSobreItem (ValorDesconto PChar Item As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CancelarItem (Item As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProcurarItem (Codigo PChar Quantidade PChar = nil) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_RegistrarPagamento (IndiceMeio As Integer Quantia PChar Texto PChar = nil) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AplicarDescontoSubtotal (ValorDesconto PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_TotalizarDocumento() As Integer stdcall external DLL_SWEDA_CONNECT

// d. Cancelamento e Estorno de Pagamento
function SWEDA_CancelarDocumento() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_EmitirEstornoPagamento (MeioEstornado As Integer ValorEstornado PChar MeioEfetivado As Integer ValorEfetivado PChar) As Integer stdcall external DLL_SWEDA_CONNECT

// e. Comprovante de Crédito ou Débito
function SWEDA_AbrirCCD (IndiceMeio As Integer ValorOperacao PChar Parcelas As Integer = 1) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AbrirReimpressaoCCD() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AbrirCCDEstorno(CDC PChar = nil) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AbrirReimpressaoCCDEstorno() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ReimprimirDocumento() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_EmitirSegundaVia() As Integer stdcall external DLL_SWEDA_CONNECT

// f. Relatório Gerencial
function SWEDA_AbrirRelatorioGerencial (Titulo PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ImprimirCodigoBarras (TipoCodigo As Integer Codigo PChar Alinhamento As Integer Altura As Integer Magnitude As Integer PosicaoHRI As Integer FonteHRI As Integer MargemEsquerda As Integer) As Integer stdcall external DLL_SWEDA_CONNECT

// g. Impressão de texto não-fiscal
function SWEDA_ImprimirTextoNaoFiscal (Texto PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ImprimirArquivoTexto (ArquivoOrigem PChar) As Integer stdcall external DLL_SWEDA_CONNECT

// h. Encerrar a emissão
function SWEDA_FecharDocumento(MensagemSuplementar PChar = nil Opcoes As Integer = 2) As Integer stdcall external DLL_SWEDA_CONNECT

// i. Leitura de Parâmetros
function SWEDA_EmitirLeituraParametros() As Integer stdcall external DLL_SWEDA_CONNECT

// j. Documentos Fiscais
function SWEDA_EmitirLeituraX() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial PChar SelecaoFinal PChar LeituraCompleta As Byte = true) As Integer stdcall external DLL_SWEDA_CONNECT
procedure SWEDA_CancelarEmissaoLMF() stdcall external DLL_SWEDA_CONNECT
function SWEDA_ImprimirFitaDetalhe (SelecaoInicial PChar SelecaoFinal PChar) As Integer stdcall external DLL_SWEDA_CONNECT

// k. Redução Z
function SWEDA_EmitirReducaoZ(Data PChar = nil Horario PChar = nil HorarioVerao As Integer = -1) As Integer stdcall external DLL_SWEDA_CONNECT

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 4. FUNÇÕES DE RELÓGIO, AUTENTICAÇÃO, CHEQUE, CMC7, GAVETA E OUTRAS

function SWEDA_AjustarRelogioTempoReal(Data PChar Horario PChar HorarioVerao As Integer = -1) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_HabilitarHorarioVerao() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_DesabilitarHorarioVerao() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AtualizarDataHorario() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_PreencherCheque (Banco PChar Valor PChar Favorecido PChar = nil Municipio PChar = nil Data PChar = nil MoedaSingular PChar = nil MoedaPlural PChar = nil Rodape PChar = nil Verso PChar = nil Opcoes As Integer = 0 Timeout Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CancelarPreenchimentoCheque() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarLeiauteCheque (Leiaute TIFSLeiauteCheque) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ZerarLeiautesCheque (CarregarDefaults As Byte = true) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ReconhecimentoCaracteresMagneticos (Fonte As Integer Opcoes As Integer Timeout Integer = 10000 Resultado Pointer = nil Extensao As Integer = SizeOf (TMICR)) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CancelarMICR() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_Autenticar(Texto PChar Opcoes As Integer = 0 Logotipo Pointer = nil TempoEspera Integer = 10000) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AbrirGaveta() As Integer stdcall external DLL_SWEDA_CONNECT

////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 5. FUNÇÕES PARA PROGRAMAÇÃO DE PARÂMETROS DO ECF

// a. Função para programação dos parâmetros do ECF
function SWEDA_ProgramarParametrosECF (Parametros Pointer Opcoes As Integer) As Byte stdcall external DLL_SWEDA_CONNECT

// b. Funções para criação, leitura e programação de parâmetros através do arquivo de configuração
function SWEDA_GravarArquivoConfiguracao(Parametros Pointer NomeArquivo PChar = nil) As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_AtualizarArquivoConfiguracao() As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_LerArquivoConfiguracao(NomeArquivo PChar Parametros Pointer Extensao As Integer = SizeOf (TParametros)) As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_CarregarArquivoConfiguracao(NomeArquivo PChar Opcoes As Integer) As Byte stdcall external DLL_SWEDA_CONNECT

// c. Funções para programação específica e inclusões
function SWEDA_ProgramarParametrosOperacionais(CasaAdicional As Byte DescontoISSQN As Byte) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarParametrosCabecalhoRodape (Loja PChar Caixa PChar LegEnd TypeaCNPJ PChar = nil LegEnd TypeaIE PChar = nil LegEnd TypeaIM PChar = nil) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarCliche(RazaoSocial PChar NomeFantasia PChar Endereco PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarAliquotas (Lista Pointer) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_InserirAliquota (Aliquota PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarRelatoriosGerenciais (Lista Pointer) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_InserirRelatorioGerencial (Titulo PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarMeiosPagamento (Lista Pointer) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_InserirMeioPagamento (Denominacao PChar Classificacao As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarOperacoesNF (Lista Pointer) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_InserirONF (Denominacao PChar Tipo As Integer = As Integer ('+')) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ProgramarTotalizadoresNaoTributados(nF As Integer nI As Integer nN As Integer nFS As Integer nIS As Integer nNS As Integer) As Integer stdcall external DLL_SWEDA_CONNECT

function SWEDA_ImprimirLogotipoUsuario(Logotipo Pointer = nil) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_GravarLogotipoUsuario() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ExcluirLogotipoUsuario() As Integer stdcall external DLL_SWEDA_CONNECT


////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 6. FUNÇÕES AUXILIARES

// a. Funções para gravação de leituras fiscais em arquivo
function SWEDA_GravarLeituraX(ArquivoSaida PChar Opcoes As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida PChar SelecaoInicial PChar SelecaoFinal PChar Completa As Byte = true Opcoes As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_GravarLeituraParametros(ArquivoSaida PChar Opcoes As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_GravarFitaDetalhe (ArquivoSaida PChar SelecaoInicial PChar SelecaoFinal PChar Opcoes As Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT

// b. Funções para captura de leituras fiscais on-line
function SWEDA_CapturarLeituraX(Opcoes As Integer = 0 Buffer Pointer = nil BufferSize Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial PChar SelecaoFinal PChar = nil Completa As Byte = true Opcoes As Integer = 0 Buffer Pointer = nil BufferSize Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CapturarLeituraParametros(Opcoes As Integer = 0 Buffer Pointer = nil BufferSize Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_CapturarFitaDetalhe (SelecaoInicial PChar SelecaoFinal PChar = nil Opcoes As Integer = 0 Buffer Pointer = nil BufferSize Integer = 0) As Integer stdcall external DLL_SWEDA_CONNECT
procedure SWEDA_InterromperCaptura() stdcall external DLL_SWEDA_CONNECT

// 7. FUNÇÕES DIVERSAS
function SWEDA_ObterConsumoMFD() Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ObterPercentualConsumoMFD() Integer stdcall external DLL_SWEDA_CONNECT

function SWEDA_AcionarGuilhotina() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_AvancarPapelBobina() As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ECFLigado() As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_ExecutarComandoFiscal (Comando PChar) As Integer stdcall external DLL_SWEDA_CONNECT
function SWEDA_ObterStatusECF (Selecao PChar) As Integer stdcall external DLL_SWEDA_CONNECT

// Logotipos
function SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo PChar LogotipoAutenticacao Pointer = nil Extensao As Integer = SizeOf (TLogotipoAutenticacao)) As Byte stdcall external DLL_SWEDA_CONNECT
function SWEDA_AbrirArquivoLogotipoUsuario (Arquivo PChar LogotipoUsuario Pointer = nil Extensao As Integer = SizeOf (TLogotipoUsuario)) As Byte stdcall external DLL_SWEDA_CONNECT

implementation

End Type.





unit Connect

interface

const

// Diretório da DLL
DLL_SWEDA_CONNECT = '..\..\SWECF.DLL'

// Opções de controle/janela
opMostrarJanela = 0
opOcultarJanela = (1 shl 11)
opSegundoPlano = (1 shl 12)
opMaximizarJanela = 0
opMinimizarJanela = (1 shl 13)
opSemOpcaoCancelamento = (1 shl 14)
opConfirmarInterrupcao = (1 shl 15)

// Opções específicas das funções de captura
opSomenteText = 0 // Default
opWindowsCodePage = 0 // Default
opRichTextFormat = (1 shl 0)
opCodePage860 = (1 shl 1)
opCapturar = (1 shl 2)
opGravar = ((1 shl 3) or opCapturar)
opAnexar = (1 shl 4)

// Opções da função de preenchimento de cheque
opChancela = (1 shl 0)
opCruzamento = (1 shl 1)
opOrdemVersoFrente = (1 shl 2)

// Opções da função de reconhecimento de caracteres magnéticos
opLeituraPreenchimento = (1 shl 0)

// Opções da função de programação do ECF
opRedefinirParametrosECF = (1 shl 0)
opConfigurarInterface = (1 shl 1)
opEmitirListagemParametros = (1 shl 2)
opConexao = (1 shl 3)

// Opções da função de autenticação
opSuprimirLogotipo = (1 shl 0)


