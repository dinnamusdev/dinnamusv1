unit UnitTConnectP;

interface

uses UnitTSWMFD, forms, windows, SysUtils;

const

// Diretório da DLL
DLL_SWEDA_CONNECT           = 'SWTECF.DLL';

// Opções de controle/janela

opMostrarJanela             = 0;
opOcultarJanela             = (1 shl 11);
opSegundoPlano              = (1 shl 12);
opMaximizarJanela           = 0;
opMinimizarJanela           = (1 shl 13);
opSemOpcaoCancelamento      = (1 shl 14);
opConfirmarInterrupcao      = (1 shl 15);

// Opções específicas das funções de captura
opSomenteText               = 0;            // Default
opWindowsCodePage           = 0;            // Default
opRichTextFormat            = (1 shl 0);
opCodePage860               = (1 shl 1);
opCapturar                  = (1 shl 2);
opGravar                    = ((1 shl 3) or opCapturar);
opAnexar                    = (1 shl 4);

// Opções da função de preenchimento de cheque
opChancela                  = (1 shl 0);
opCruzamento                = (1 shl 1);
opOrdemVersoFrente          = (1 shl 2);

// Opções da função de reconhecimento de caracteres magnéticos
opLeituraPreenchimento      = (1 shl 0);

// Opções da função de programação do ECF
opRedefinirParametrosECF    = (1 shl 0);
opConfigurarInterface       = (1 shl 1);
opEmitirListagemParametros  = (1 shl 2);
opConexao                   = (1 shl 3);

// Opções da função de autenticação
opSuprimirLogotipo          = (1 shl 0);


type

TItem = packed record
   Numero             : SmallInt;
   Codigo             : array [0..20] of Char;
   Quantidade         : array [0..10] of Char;
   Acrescimo          : array [0..21] of Char;
   Desconto           : array [0..21] of Char;
   Total              : array [0..21] of Char;
end;

TIFSCodigo = packed record
   Codigo             : SmallInt;
   Descricao          : PChar;
end;

TIFSEstado = packed record
     ZAtrasada,
     SemMovimento,
     GavetaAberta,
     PoucoPapel,
     FimPapel,
     ImpressoraEmErro,
     ChequeInserido,
     PreenchimentoChequePendente,
     MICRPendente                 : Boolean;
     FaseCupom                    : Word;
     JP1,
     MensagemImpressora,
     ChequePronto                 : Boolean;
     Reserva                      : array [0..19] of Char;
end;

// Logotipos
TLogotipoAutenticacao = packed record
   Arquivo                     : array [0..511] of Char;
   Texto                       : array [0..200] of Char;
end;

TLogotipoUsuario = packed record
    Arquivo        : array [0..511] of Char;
    Imagem         : packed record
       Bitmap      : array [0..143] of array [0..29] of Byte;
       Largura     : SmallInt;
       Altura      : SmallInt;
       CS          : Word;
    end;
end;

// TEF
TCCD = packed record
    Valor           : array [0..21] of Char;

    MP : packed record
        Indice      : Word;
        Denominacao : PChar;
    end;

    Parcelas    : Word;
    Parcela     : Word;
    CDC         : array [0..6] of Char;
    Via         : Word;
    Reimpresso  : Boolean;
    Estado      : Word;

    Vinculado   : packed record
       Tipo        : Word;
       COO         : array [0..6] of Char;
    end;
end;

TTEF = packed record
   NaoEmitido     : TCCD;
   NaoEstornado   : TCCD;
   Emitido        : TCCD;
   CCD            : array [0..15] of TCCD;
   Transacoes     : Word;
   Emitidos       : Word;
   NaoEmitidos    : Word;
   Estornados     : Word;
end;

TCoordenada = packed record
   X     : Word;
   Y     : Word;
end;

// Cheque
TIFSLeiauteCheque = packed record
   Codigo      : Word;
   Valor       : TCoordenada;
   Extenso     : array [0..1] of TCoordenada;
   Favorecido  : TCoordenada;
   Dia         : TCoordenada;
   ColunaAno   : SmallInt;
   Rodape      : TCoordenada;
   Largura     : SmallInt;
   DigitosAno  : SmallInt;
   Banco       : array [0..25] of Char;
   Origem      : Boolean;
end;

TCheque = packed record
   Favorecido     : array [0..80] of Char;
   Municipio      : array [0..50] of Char;
   Leiaute        : packed record
      Itens       : Word;
      Item        : array [1..100] of TIFSLeiauteCheque;
   end;
end;

TMICR = packed record
   Fonte          : Word;
   Opcoes         : Word;
   Timeout        : Integer;
   Resultado      : array [0..119] of Char;
   Erro           : TIFSCodigo;
end;

// Conjunto de contadores fiscais
TContadores = packed record
   CRO,
   CRZ,
   GNF,
   GRG,
   CCF,
   CFD,
   COO,
   CDC,
   NCN,
   NFC,
   CFC         : array[0..6] of Char;
   CON         : array [1..31] of array[0..6] of Char;
   CER         : array [1..31] of array[0..6] of Char;
end;

// Conjunto de totalizadores fiscais
TTotalizadores = packed record
   GT          : array[0..27] of Char;
   VB          : array[0..21] of Char;
   VLS         : array[0..21] of Char;
   VBS         : array[0..21] of Char;
   VLT         : array[0..21] of Char;
   VBT         : array[0..21] of Char;
   T           : array[1..16] of array[0..21] of Char;
   AT          : array[0..21] of Char;
   DT          : array[0..21] of Char;
   CT          : array[0..21] of Char;
   F           : array[1..3] of array[0..21] of Char;
   N           : array[1..3] of array[0..21] of Char;
   I           : array[1..3] of array[0..21] of Char;
   S           : array[1..16] of array[0..21] of Char;
   _AS          : array[0..21] of Char;
   DS          : array[0..21] of Char;
   CS          : array[0..21] of Char;
   FS          : array[1..3] of array[0..21] of Char;
   NS          : array[1..3] of array[0..21] of Char;
   _IS         : array[1..3] of array[0..21] of Char;
   VLNF        : array[0..21] of Char;
   VBNF        : array[0..21] of Char;
   DNF         : array[0..21] of Char;
   ANF         : array[0..21] of Char;
   CNF         : array[0..21] of Char;
   ONF         : array[1..31] of array[0..21] of Char;
   MP          : array[1..21] of array[0..21] of Char;
   Troco       : array[0..21] of Char;
end;

TFirmware = packed record
   Versao      : array[0..8] of Char;
   Data        : array[0..10] of Char;
   Horario     : array[0..9] of Char;
end;

TRelogio = packed record
   Data        : array[0..10] of Char;
   Horario     : array[0..9] of Char;
   Verao       : Boolean;
   Defeito     : TIFSCodigo;
end;

TFonte = packed record
   Altura    : Word;
   Largura   : Word;
end;

TImpressora = packed record
   Marca                      : array[0..12] of Char;
   Modelo                     : array[0..10] of Char;
   Tipo                       : array[0..10] of Char;
   Velocidade                 : Integer;
   DensidadeX                 : Word;
   DensidadeY                 : Word;
   Defeito                    : TIFSCodigo;
   AreaImpressao              : Word;

   ImprimeCodigoBarras,
   ImprimeUPCA,
   ImprimeUPCE,
   ImprimeEAN13,
   ImprimeEAN8,
   ImprimeCODE39,
   ImprimeITF,
   ImprimeCODEBAR,
   ImprimePDF417,

   ReconheceCaracterMagnetico,
   ReconheceCMC7,
   ReconheceE13B,

   Guilhotina,
   PreencheCheques,
   EndossaCheques,
   AutenticaDocumentos,
   ImprimeLogotipoUsuario     : Boolean;

   Fonte                      : array [0..7] of TFonte;
   FontePadrao                : TFonte;
end;

TCodificacaoGT = packed record
   Caracteres        : array [0..10] of Char;
   Data              : array [0..10] of Char;
   Horario           : array [0..9] of Char;
end;

TUsuario = packed record
   CNPJ              : array [0..20] of Char;
   IE                : array [0..20] of Char;
   IM                : array [0..20] of Char;
   SimboloMoeda      : array [0..4] of Char;
   Centavos          : Boolean;
   Numero            : Word;
   MFD               : packed record
      NumeroSerial   : array [0..20] of Char;
   end;
   GT                : array [0..27] of Char;
   CRO               : array [0..6] of Char;
   Gravacao          : packed record
      Data           : array [0..10] of Char;
      Horario        : array [0..9] of Char;
   end;
end;

TCliche = packed record
   RazaoSocial        : array [0..70] of Char;
   NomeFantasia       : array [0..70] of Char;
   Endereco           : array [0..280] of Char;
end;

TEquipamento = packed record
   Marca              : array [0..20] of Char;
   Modelo             : array [0..20] of Char;
   Tipo               : array [0..7] of Char;
   NumeroSerie        : array [0..21] of Char;
   SoftwareBasico     : TFirmware;
   Defeito            : TIFSCodigo;
end;

TConguracaoIF = packed record
   CortadorAutomatico  : Word;          // 1=ativa 2=inativa 3=não instalada
   COM1                : packed record
      Velocidade         : Integer;                // 1=9600 2=19200 3=38400 4=57600 5=115200
      ControleFluxo      : Word;        // 1=DTR/DSR 2=XOn/XOff
   end;
   ProtocoloPadrao     : Word;          // 1=STX, 2=ESC.
end;


TMemoriaFiscal = packed record
   Versao              : array [0..3] of Char;
   NumeroSerial        : array [0..21] of Char;
   Berco               : Char;
   GTi                 : array [0..27] of Char;
   CROi                : array [0..6] of Char;
   CRZi                : array [0..6] of Char;
   Modelo              : array [0..20] of Char;
   Inicializacao       : packed record
      Data             : array [0..10] of Char;
      Horario          : array [0..9] of Char;
   end;
   MFD                 : packed record
      Itens            : Word;
      Item             : array[0..9] of packed record
         Usuario       : Word;
         NumeroSerial  : array[0..21] of Char;
         Data          : array[0..10] of Char;
         Horario       : array[0..9] of Char;
      end;
   end;

   SoftwareBasico      : packed record
      Itens            : Word;
      Item             : array [0..9] of TFirmware;
   end;

   CodificacaoGT       : packed record
      Itens            : Word;
      Item             : array [0..11] of TCodificacaoGT;
   end;

   Usuario             : packed record
      Itens            : Word;
      Item             : array [0..11] of TUsuario;
   end;
   Defeito             : TIFSCodigo;
end;


TMFD = packed record
   Versao              : array [0..3] of Char;
   NumeroSerial        : array [0..21] of Char;
   Data                : array [0..10] of Char;
   Horario             : array [0..9] of Char;
   ECF                 : packed record
      Modelo           : array [0..20] of Char;
      NumeroSerie      : array [0..21] of Char;
   end;
   CNPJ                : array [0..20] of Char;
   IE                  : array [0..20] of Char;
   IM                  : array [0..20] of Char;
   Instalacao          : packed record
      Data             : array [0..10] of Char;
      Horario          : array [0..9] of Char;
   end;
   Capacidade          : Integer;
   Consumo             : Integer;
   Defeito             : TIFSCodigo;
end;

TArquivoINI = packed record
      NSC                     : array [0..49] of Char;
      Terminal                : array [0..511] of Char;
      ArquivoOk               : Boolean;
      Log                     : array [0..301] of Char;
      Comunicacao             : packed record
         Porta                : Smallint;
         Velocidade           : Integer;
      end;
      Caixa                   : array [0..10] of Char;
      NumeroSerie             : array [0..20] of Char;
      ArquivoConfiguracao     : array [0..511] of Char;
      DiretorioSweda          : array [0..259] of Char;
end;

///////////////////////////////////////////////////////////////////////////////
// Parametrização

// Indicadores
TIndicadores = packed record
   Operador       : array [0..49] of Char;
end;

// Lista de meios de pagamento
TListaMP = packed record
   Itens               : Word;
   Item                : array [1..21] of packed record
      Classificacao    : Byte;
      Denominacao      : array [0..20] of Char;
   end;
end;

// Lista de títulos para emissão de Relatório Gerencial
TListaRG = packed record
   Itens               : Word;
   Item                : array [1..31] of packed record
      Titulo           : array [0..25] of Char;
   end;
end;

// Lista de operações não fiscais
TListaONF = packed record
   Itens               : Word;
   Item                : array [1..31] of packed record
      Sinal            : Char;
      Denominacao      : array [0..20] of Char;
   end;
end;

// Lista de alíquotas
TListaAliquotas = packed record
   Itens               : Word;
   Item                : array [1..40] of array [0..7] of Char;
end;


// Conjunto de Parâmetros do ECF
TParametros = packed record
   CNPJ                    : array [0..20] of Char;
   IE                      : array [0..20] of Char;
   IM                      : array [0..20] of Char;
   SimboloMoeda            : array [0..4] of Char;
   Centavos                : Boolean;
   Cliche                  : TCliche;
   T                       : TListaAliquotas;
   S                       : TListaAliquotas;
   MP                      : TListaMP;
   ONF                     : TListaONF;
   RG                      : TListaRG;
   nF,
   nI,
   nN,
   nFS,
   nIS,
   nNS                     : Word;
   Loja                    : array [0..9] of Char;
   Caixa                   : array [0..9] of Char;
   CasaDecimalAdicional    : Boolean;
   DescontoISSQNHabilitado : Boolean;
   CasasDecimaisQuantidade : Smallint;
   Moeda                   : array [0..1] of array [0..25] of Char;
   LogotipoUsuario         : TLogotipoUsuario;
   LogotipoAutenticacao    : TLogotipoAutenticacao;
   Cheque                  : TCheque;
   Estabelecimento         : TDadosEstabelecimento;
   LegendaCNPJ             : array [0..10] of Char;
   LegendaIE               : array [0..10] of Char;
   LegendaIM               : array [0..10] of Char;
   CodificadoresGT         : array [0..10] of Char;
   RazaoSocial             : array [0..70] of Char;
   NomeFantasia            : array [0..70] of Char;
   Endereco                : array [0..280] of Char;
end;

///////////////////////////////////////////////////////////////////////////////
// Venda

TVenda = packed record
   Documento                : Word;                    
   Fase                     : Word;
   COO                      : array [0..6] of Char;
   VendaBruta               : array [0..21] of Char;
   Total                    : array [0..21] of Char;
   NaoRecebido              : array [0..21] of Char;
   Soma                     : array [0..21] of Char;
   Troco                    : array [0..21] of Char;

   UltimoItem               : packed record
      Numero                : Word;
      Codigo                : array [0..20] of Char;
      Quantidade            : array [0..10] of Char;
      Total                 : array [0..21] of Char;
   end;

   UltimoAcrescimo          : packed record
      Item                  : Word;
      Valor                 : array [0..21] of Char;
   end;

   UltimoDesconto           : packed record
      Item                  : Word;
      Valor                 : array [0..21] of Char;
   end;

   UltimoCancelamento       : packed record
      Item                  : Word;
   end;

   UltimoRecebimento        : packed record
      Classificacao         : Word;
      Indice                : Word;
      Valor                 : array [0..21] of Char;
      Meio                  : PChar;
   end;

   AcrescimoSubtotal        : array [0..21] of Char;
   DescontoSubtotal         : array [0..21] of Char;
   Acrescimos               : array [0..21] of Char;
   Descontos                : array [0..21] of Char;
   Cancelamentos            : array [0..21] of Char;

   Autenticacao             : packed record
      Valor                 : array [0..21] of Char;
      Percentual            : array [0..4] of Char;
      Numero                : Word;
      Origem                : Word;
      Operacao              : Word;
   end;

   MP                       : array [1..21] of packed record
      Total                 : array [0..21] of Char;
      Denominacao           : PChar;
   end;

   Itens                    : Word;
   Item                     : array [1..300] of TItem;
end;

TIFSMensagem = packed record
   Codigo             : SmallInt;
   Descricao          : PChar;
   Tipo               : Char;
   Sulfixo            : PChar;
   Dados              : PChar;
   Mensagem           : array [0..1999] of Char;
end;

TOperacao = packed record

   Comando            : packed record
      Numero          : Word;
      Proposito       : PChar;
      Sintaxe         : array[0..1200] of Char;
      Argumentos      : Pchar;
      Retorno         : array[0..2000] of Char;
      Adicional       : Pchar;
   end;

   ID                 : Word;
   Descricao          : PChar;
   Sequencial         : Integer;
   Indeferida         : Boolean;
   ComandoTransmitido : Boolean;
   ErroInterno        : Boolean;
   Erro               : TIFSCodigo;
   Documento          : TIFSCodigo;
   Modo               : Word;
   Estado             : TIFSEstado;
end;


TECFSweda = packed record
   Estado                       : TIFSEstado;
   Mensagem                     : TIFSMensagem;
   Tarefa                       : TIFSCodigo;
   Documento                    : TIFSCodigo;
   Modo                         : Word;
   Controle                     : Byte;
   Operacional                  : Boolean;
   ConfiguracaoECF              : SmallInt;
   Progresso                    : SmallInt;
   UltimaReducao,
   Movimento,
   UltimoReinicio,
   UltimoDocumento              : packed record
      Data                      : array[0..10] of Char;
      Horario                   : array[0..9] of Char;
   end;
   MICR                         : TMICR;
   DipSwitch                    : array [0..15] of Char;
   IDAplicativo                 : array [0..199] of Char;
   Indicadores                  : TIndicadores;
   MPProgramados,
   CapacidadeMP,
   ONFsProgramadas,
   CapacidadeONFs,
   RGsProgramados,
   CapacidadeRGs,
   AliquotasICMSProgramadas,
   CapacidadeAliquotasICMS,
   AliquotasISSQNProgramadas,
   CapacidadeAliquotasISSQN     : Word;
   SemUsuario,
   SemCliche,
   SemCodificacaoGT,
   SemCaixa,
   SemParametrosOperacionais    : Boolean;
   Sintaxe                      : Char;
   INI                          : TArquivoINI;
   Terminal                     : array [0..511] of Char;
   ArquivoInicializacao         : array [0..511] of Char;
   ArquivoConfiguracao          : array [0..511] of Char;
   ArquivoCFGPadrao             : Boolean;
   ECF                          : TEquipamento;
   Configuracao                 : TConguracaoIF;
   MF                           : TMemoriaFiscal;
   MFD                          : TMFD;
   Relogio                      : TRelogio;
   Venda                        : TVenda;
   TEF                          : TTEF;
   Impressora                   : TImpressora;
   Contadores                   : TContadores;
   Totalizadores                : TTotalizadores;
   Parametros                   : TParametros;
   Operacao                     : TOperacao;
end;

// Dados registrados na MF a cada redução Z

TTotalizador = packed record
   Legenda          : array [0..7]  of Char;
   ValorAcumulado   : array [0..27]  of Char;
end;

type PTTotalizador = ^TTotalizador;

TInfoRZMF = packed record

// Dados de identificação do equipamento/ECF
   Marca               : array [0..20] of Char;
   Modelo              : array [0..20] of Char;
   Tipo                : array [0..7]  of Char;
   FAB                 : array [0..21] of Char;
   ECF                 : array [0..3]  of Char;
   MFD                 : array [0..20] of Char;

// Dados de identificação do usuário
   CNPJ                : array [0..20] of Char;
   IE                  : array [0..20] of Char;
   IM                  : array [0..20] of Char;

// Dados da redução inicial...
   Moeda               : array [0..4]  of Char;
   Centavos            : Boolean;
   CRZ                 : array [0..4]  of Char;
   Data                : array [0..10]  of Char;
   Horario             : array [0..9]  of Char;
   COO                 : array [0..6]  of Char;
   Dia                 : array [0..10]  of Char;
   COOi                : array [0..6]  of Char;
   CRO                 : array [0..4]  of Char;
   SequencialUsuario   : Smallint;

// Dados da redução final...
   RZf                 : packed record
      CRZ                 : array [0..4] of Char;
      Data                : array [0..10] of Char;
      Horario             : array [0..9] of Char;
      COO                 : array [0..6] of Char;
      Dia                 : array [0..10] of Char;
      COOi                : array [0..6] of Char;
      CRO                 : array [0..4] of Char;
   end;

   VLICMS     : array [0..27] of Char;  // Venda Líquida de ICMS
   VBICMS     : array [0..27] of Char;  // Venda Bruta de ICMS
   VLISSQN    : array [0..27] of Char;  // Venda Líquida de ISSQN
   VBISSQN    : array [0..27] of Char;  // Venda Bruta de ISSQN

// Totalizadores (Classificado)
   GT                  : TTotalizador;                   // Totalizador Geral
   DT                  : TTotalizador;                   // Descontos ICMS
   AT                  : TTotalizador;                   // Acréscimos ICMS
   CT                  : TTotalizador;                   // Cancelamentos ICMS
   F                   : array [0..2]  of TTotalizador;  // Substuição Tributária ICMS
   I                   : array [0..2]  of TTotalizador;  // Isêntos ICMS
   N                   : array [0..2]  of TTotalizador;  // Não-Tributados ICMS
   T                   : array [0..19] of TTotalizador;  // Totalizadores de ICMS com carta tributária vinculada

// ISSQN
   DS                  : TTotalizador;                   // Descontos ISSQN
   _AS                 : TTotalizador;                   // Acréscimos ISSQN
   CS                  : TTotalizador;                   // Cancelamento ISSQN
   FS                  : array [0..2]  of TTotalizador;  // Substuição Tributária ISSQN
   _IS                 : array [0..2]  of TTotalizador;  // Isêntos ISSQN
   NS                  : array [0..2]  of TTotalizador;  // Não-Tributados ISSQN
   S                   : array [0..19] of TTotalizador;  // Totalizadores de ISSQN com carta tributária vinculada

   VB                  : TTotalizador;                   // Venda Bruta Diária
   _ON                 : TTotalizador;                   // Total de Operações Não Fiscais
   Outros              : array [0..9] of TTotalizador;   // Reservado para futuras implementações

// Totalizadores (Lista)
   Totalizador         : array [0..76] of PTTotalizador; // Lista sequencial de totalizadores
   Totalizadores       : Smallint;                       // Número de itens
end;


type PTECFSweda = ^TECFSweda;
TEventoMensagemC = procedure (ECF : PTECFSweda; Texto : PChar; Extensao : Word); stdcall;


// Classe Sweda Connect P

type TConnectP = packed class
   public

      Estado                       : TIFSEstado;
      Mensagem                     : TIFSMensagem;
      Tarefa                       : TIFSCodigo;
      Documento                    : TIFSCodigo;
      Modo                         : Word;
      Controle                     : Byte;
      Operacional                  : Boolean;
      ConfiguracaoECF              : SmallInt;
      Progresso                    : SmallInt;
      UltimaReducao,
      Movimento,
      UltimoReinicio,
      UltimoDocumento              : packed record
        Data                      : array[0..10] of Char;
        Horario                   : array[0..9] of Char;
      end;
      MICR                         : TMICR;
      DipSwitch                    : array [0..15] of Char;
      IDAplicativo                 : array [0..199] of Char;
      Indicadores                  : TIndicadores;
      MPProgramados,
      CapacidadeMP,
      ONFsProgramadas,
      CapacidadeONFs,
      RGsProgramados,
      CapacidadeRGs,
      AliquotasICMSProgramadas,
      CapacidadeAliquotasICMS,
      AliquotasISSQNProgramadas,
      CapacidadeAliquotasISSQN     : Word;
      SemUsuario,
      SemCliche,
      SemCodificacaoGT,
      SemCaixa,
      SemParametrosOperacionais    : Boolean;
      Sintaxe                      : Char;
      INI                          : TArquivoINI;
      Terminal                     : array [0..511] of Char;
      ArquivoInicializacao         : array [0..511] of Char;
      ArquivoConfiguracao          : array [0..511] of Char;
      ArquivoCFGPadrao             : Boolean;
      ECF                          : TEquipamento;
      Configuracao                 : TConguracaoIF;
      MF                           : TMemoriaFiscal;
      MFD                          : TMFD;
      Relogio                      : TRelogio;
      Venda                        : TVenda;
      TEF                          : TTEF;
      Impressora                   : TImpressora;
      Contadores                   : TContadores;
      Totalizadores                : TTotalizadores;
      Parametros                   : TParametros;
      Operacao                     : TOperacao;

      SWEDA_ConectarECF                         : function (Opcao : Word = 0) : Boolean; stdcall;
      SWEDA_DesconectarAplicativo               : function () : SmallInt; stdcall;
      SWEDA_VersaoInterface                     : function () : Word; stdcall;
      SWEDA_AbrirCupomFiscal                    : function () : SmallInt; stdcall;
      SWEDA_EmitirCupomAdicional                : function () : SmallInt; stdcall;
      SWEDA_AbrirComprovanteNaoFiscal           : function () : SmallInt; stdcall;
      SWEDA_TotalizarDocumento                  : function () : SmallInt; stdcall;
      SWEDA_CancelarDocumento                   : function () : SmallInt; stdcall;
      SWEDA_AbrirReimpressaoCCD                 : function () : SmallInt; stdcall;
      SWEDA_AbrirReimpressaoCCDEstorno          : function () : SmallInt; stdcall;
      SWEDA_ReimprimirDocumento                 : function () : SmallInt; stdcall;
      SWEDA_EmitirSegundaVia                    : function () : SmallInt; stdcall;
      SWEDA_EmitirLeituraParametros             : function () : SmallInt; stdcall;
      SWEDA_EmitirLeituraX                      : function () : SmallInt; stdcall;
      SWEDA_CancelarEmissaoLMF                  : procedure (); stdcall;
      SWEDA_HorarioVerao                        : function (HorarioVerao : Boolean) : SmallInt; stdcall;
      SWEDA_HabilitarHorarioVerao               : function () : SmallInt; stdcall;
      SWEDA_DesabilitarHorarioVerao             : function () : SmallInt; stdcall;
      SWEDA_AtualizarDataHorario                : function () : SmallInt; stdcall;
      SWEDA_CancelarPreenchimentoCheque         : function () : SmallInt; stdcall;
      SWEDA_ProgramarLeiauteCheque              : function (Leiaute : TIFSLeiauteCheque) : SmallInt; stdcall;
      SWEDA_ZerarLeiautesCheque                 : function (CarregarDefaults : Boolean = true) : SmallInt; stdcall;
      SWEDA_ReconhecimentoCaracteresMagneticos  : function (Fonte : Word; Opcoes : Word; Timeout : Integer = 10000; Resultado : Pointer = nil; Extensao : Word = SizeOf (TMICR)) : SmallInt; stdcall;
      SWEDA_CancelarMICR                        : function () : SmallInt; stdcall;
      SWEDA_AbrirGaveta                         : function () : SmallInt; stdcall;
      SWEDA_ProgramarParametrosECF              : function (Parametros : Pointer; Opcoes : Word) : Boolean; stdcall;
      SWEDA_AtualizarArquivoConfiguracao        : function () : Boolean; stdcall;
      SWEDA_ProgramarParametrosOperacionais     : function (CasaAdicional : Boolean; DescontoISSQN : Boolean; CasasDecimaisQuantidade : SmallInt = 3) : SmallInt; stdcall;
      SWEDA_ProgramarAliquotas                  : function (Lista : Pointer) : SmallInt; stdcall;
      SWEDA_ProgramarRelatoriosGerenciais       : function (Lista : Pointer) : SmallInt; stdcall;
      SWEDA_ProgramarMeiosPagamento             : function (Lista : Pointer) : SmallInt; stdcall;
      SWEDA_ProgramarOperacoesNF                : function (Lista : Pointer) : SmallInt; stdcall;
      SWEDA_ProgramarTotalizadoresNaoTributados : function (nF : Word; nI : Word; nN : Word; nFS : Word; nIS : Word; nNS : Word) : SmallInt; stdcall;
      SWEDA_ImprimirLogotipoUsuario             : function (Logotipo : Pointer = nil) : SmallInt; stdcall;
      SWEDA_GravarLogotipoUsuario               : function () : SmallInt; stdcall;
      SWEDA_ExcluirLogotipoUsuario              : function () : SmallInt; stdcall;
      SWEDA_CapturarLeituraX                    : function (Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; stdcall;
      SWEDA_CapturarLeituraParametros           : function (Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; stdcall;
      SWEDA_InterromperCaptura                  : procedure (); stdcall;
      SWEDA_AlterarVelocidadeComunicacaoECF     : function (Velocidade : Integer) : SmallInt; stdcall;
      SWEDA_ObterConsumoMFD                     : function () : Integer; stdcall;
      SWEDA_ObterPercentualConsumoMFD           : function () : Integer; stdcall;
      SWEDA_AcionarGuilhotina                   : function () : SmallInt; stdcall;
      SWEDA_AvancarPapelBobina                  : function () : SmallInt; stdcall;
      SWEDA_ECFLigado                           : function () : Boolean; stdcall;

      constructor Create (CarregarDLL : Boolean = true);
      function ConnectP_Carregar : Boolean; overload;
      function ConnectP_Carregada : Boolean;
      procedure ConnectP_Descarregar;


////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 1. FUNÇÕES DE INICIALIZAÇÃO APLICAÇÃO/INTERFACE

      function SWEDA_CriarInterface (Buffer : Pointer = nil; Size : Integer = 0; EventoMensagem : TEventoMensagemC = nil) : Boolean; stdcall;
      function SWEDA_ConectarAplicativo(Identificacao : PChar) : SmallInt;  overload;
      function SWEDA_ConectarAplicativo(Identificacao : String) : SmallInt; overload;
      function SWEDA_IdentificarOperadorCaixa(Identificacao : PChar) : SmallInt;  overload;
      function SWEDA_IdentificarOperadorCaixa(Identificacao : String) : SmallInt; overload;
      function SWEDA_RegistrarItem (Quantidade : PChar; Codigo : PChar; ValorUnitario : PChar; UnidadeMedida : PChar; SituacaoTributaria : PChar; Descricao : PChar) : SmallInt;  overload;
      function SWEDA_RegistrarItem (Quantidade : String; Codigo : String; ValorUnitario : String; UnidadeMedida : String; SituacaoTributaria : String; Descricao : String) : SmallInt; overload;
      function SWEDA_RegistrarOperacaoNaoFiscal(Denominacao : PChar; Total : PChar) : SmallInt;  overload;
      function SWEDA_RegistrarOperacaoNaoFiscal(Denominacao : String; Total : String) : SmallInt; overload;
      function SWEDA_RegistrarConsumidor(CNPJ : PChar = nil; Nome : PChar = nil; Endereco : PChar = nil; Rodape : Boolean = false) : SmallInt;  overload;
      function SWEDA_RegistrarConsumidor(CNPJ : String = ''; Nome : String = ''; Endereco : String = ''; Rodape : Boolean = false) : SmallInt; overload;
      function SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo : PChar; Item : Word = 0) : SmallInt;  overload;
      function SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo : String; Item : Word = 0) : SmallInt; overload;
      function SWEDA_AplicarDescontoSobreItem (ValorDesconto : PChar; Item : Word = 0) : SmallInt;  overload;
      function SWEDA_AplicarDescontoSobreItem (ValorDesconto : String; Item : Word = 0) : SmallInt; overload;
      function SWEDA_CancelarItem (Item : Word = 0) : SmallInt;  overload;
      function SWEDA_ProcurarItem (Codigo : PChar; Quantidade : PChar = nil) : SmallInt;  overload;
      function SWEDA_ProcurarItem (Codigo : String; Quantidade : String = '') : SmallInt; overload;
      function SWEDA_RegistrarPagamento (IndiceMeio : Word; Valor : PChar = nil; Texto : PChar = nil) : SmallInt;  overload;
      function SWEDA_RegistrarPagamento (IndiceMeio : Word; Valor : String; Texto : String = '') : SmallInt; overload;
      function SWEDA_RegistrarPagamento (DenominacaoMeio : PChar; Valor : PChar = nil; Texto : PChar = nil) : SmallInt; overload;
      function SWEDA_RegistrarPagamento (DenominacaoMeio : String; Valor : String = ''; Texto : String = '') : SmallInt; overload;
      function SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo : PChar) : SmallInt;  overload;
      function SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo : String) : SmallInt; overload;
      function SWEDA_AplicarDescontoSubtotal (ValorDesconto : PChar) : SmallInt;  overload;
      function SWEDA_AplicarDescontoSubtotal (ValorDesconto : String) : SmallInt; overload;
      function SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado : Word; ValorEstornado : PChar; IndiceMeioEfetivado : Word; ValorEfetivado : PChar) : SmallInt;  overload;
      function SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado : Word; ValorEstornado : String; IndiceMeioEfetivado : Word; ValorEfetivado : String) : SmallInt; overload;
      function SWEDA_EmitirEstornoPagamento (DenominacaoMeioEstornado : PChar; ValorEstornado : PChar; DenominacaoMeioEfetivado : PChar; ValorEfetivado : PChar) : SmallInt; overload;
      function SWEDA_EmitirEstornoPagamento (DenominacaoMeioEstornado : String; ValorEstornado : String; DenominacaoMeioEfetivado : String; ValorEfetivado : String) : SmallInt; overload;
      function SWEDA_AbrirCCD (IndiceMeio : Word; ValorOperacao : PChar; Parcelas : Word = 1) : SmallInt;  overload;
      function SWEDA_AbrirCCD (IndiceMeio : Word; ValorOperacao : String; Parcelas : Word = 1) : SmallInt; overload;
      function SWEDA_AbrirCCD (DenominacaoMeio : PChar; ValorOperacao : PChar; Parcelas : Word = 1) : SmallInt; overload;
      function SWEDA_AbrirCCD (DenominacaoMeio : String; ValorOperacao : String; Parcelas : Word = 1) : SmallInt; overload;
      function SWEDA_AbrirCCDEstorno(CDC : PChar = nil) : SmallInt;  overload;
      function SWEDA_AbrirCCDEstorno(CDC : String) : SmallInt; overload;
      function SWEDA_AbrirRelatorioGerencial (Titulo : PChar) : SmallInt;  overload;
      function SWEDA_AbrirRelatorioGerencial (Titulo : String) : SmallInt; overload;
      function SWEDA_ImprimirCodigoBarras (TipoCodigo : Word; Codigo : PChar; Alinhamento : Word; Altura : Word; Magnitude : Word; PosicaoHRI : Word; FonteHRI : Word; MargemEsquerda : Word) : SmallInt;  overload;
      function SWEDA_ImprimirCodigoBarras (TipoCodigo : Word; Codigo : String; Alinhamento : Word; Altura : Word; Magnitude : Word; PosicaoHRI : Word; FonteHRI : Word; MargemEsquerda : Word) : SmallInt; overload;
      function SWEDA_ImprimirTextoNaoFiscal (Texto : PChar) : SmallInt;  overload;
      function SWEDA_ImprimirTextoNaoFiscal (Texto : String) : SmallInt; overload;
      function SWEDA_ImprimirArquivoTexto (ArquivoOrigem : PChar) : SmallInt;  overload;
      function SWEDA_ImprimirArquivoTexto (ArquivoOrigem : String) : SmallInt; overload;
      function SWEDA_FecharDocumento(MensagemSuplementar : PChar; Opcoes : Word = 2) : SmallInt;  overload;
      function SWEDA_FecharDocumento(MensagemSuplementar : String; Opcoes : Word = 2) : SmallInt; overload;
      function SWEDA_FecharDocumento(Opcoes : Word = 2) : SmallInt; overload;
      function SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial : PChar; SelecaoFinal : PChar; LeituraCompleta : Boolean = true) : SmallInt;  overload;
      function SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial : String; SelecaoFinal : String; LeituraCompleta : Boolean = true) : SmallInt; overload;
      function SWEDA_ImprimirFitaDetalhe (SelecaoInicial : PChar; SelecaoFinal : PChar) : SmallInt;  overload;
      function SWEDA_ImprimirFitaDetalhe (SelecaoInicial : String; SelecaoFinal : String) : SmallInt; overload;
      function SWEDA_EmitirReducaoZ(Data : PChar = nil; Horario : PChar = nil; HorarioVerao : SmallInt = -1) : SmallInt;  overload;
      function SWEDA_EmitirReducaoZ(Data : String; Horario : String; HorarioVerao : SmallInt = -1) : SmallInt; overload;
      function SWEDA_AjustarRelogioTempoReal(Data : PChar; Horario : PChar; HorarioVerao : SmallInt = -1) : SmallInt;  overload;
      function SWEDA_AjustarRelogioTempoReal(Data : String; Horario : String; HorarioVerao : SmallInt = -1) : SmallInt; overload;
      function SWEDA_PreencherCheque (Banco : PChar; Valor : PChar; Favorecido : PChar = nil; Municipio : PChar = nil; Data : PChar = nil; MoedaSingular : PChar = nil; MoedaPlural : PChar = nil; Rodape : PChar = nil; Verso : PChar = nil; Opcoes : Word = 0; Timeout : Integer = 0) : SmallInt;  overload;
      function SWEDA_PreencherCheque (Banco : String; Valor : String; Favorecido : String = ''; Municipio : String = ''; Data : String = ''; MoedaSingular : String = ''; MoedaPlural : String = ''; Rodape : String = ''; Verso : String = ''; Opcoes : Word = 0; Timeout : Integer = 0) : SmallInt; overload;
      function SWEDA_Autenticar(Texto : PChar; Opcoes : Word = 0; Logotipo : Pointer = nil; TempoEspera : Integer = 10000) : SmallInt;  overload;
      function SWEDA_Autenticar(Texto : String; Opcoes : Word = 0; Logotipo : Pointer = nil; TempoEspera : Integer = 10000) : SmallInt; overload;
      function SWEDA_GravarArquivoConfiguracao(Parametros : Pointer; NomeArquivo : PChar = nil) : Boolean;  overload;
      function SWEDA_GravarArquivoConfiguracao(Parametros : Pointer; NomeArquivo : String) : Boolean; overload;
      function SWEDA_LerArquivoConfiguracao(NomeArquivo : PChar; Parametros : Pointer; Extensao : Word = SizeOf (TParametros)) : Boolean;  overload;
      function SWEDA_LerArquivoConfiguracao(NomeArquivo : String; Parametros : Pointer; Extensao : Word = SizeOf (TParametros)) : Boolean; overload;
      function SWEDA_CarregarArquivoConfiguracao(NomeArquivo : PChar; Opcoes : Word) : Boolean;  overload;
      function SWEDA_CarregarArquivoConfiguracao(NomeArquivo : String; Opcoes : Word) : Boolean; overload;
      function SWEDA_ProgramarParametrosCabecalhoRodape (Loja : PChar; Caixa : PChar; LegendaCNPJ : PChar = nil; LegendaIE : PChar = nil; LegendaIM : PChar = nil) : SmallInt;  overload;
      function SWEDA_ProgramarParametrosCabecalhoRodape (Loja : String; Caixa : String; LegendaCNPJ : String = ''; LegendaIE : String = ''; LegendaIM : String = '') : SmallInt; overload;
      function SWEDA_ProgramarCliche(RazaoSocial : PChar; NomeFantasia : PChar; Endereco : PChar) : SmallInt;  overload;
      function SWEDA_ProgramarCliche(RazaoSocial : String; NomeFantasia : String; Endereco : String) : SmallInt; overload;
      function SWEDA_ProgramarCliche(Cliche : TCliche) : SmallInt; overload;
      function SWEDA_RegistrarUsuario (CNPJ : PChar; IE : PChar; IM : PChar; SimboloMoeda : PChar; Centavos : Boolean; Senha : PChar) : SmallInt; overload;
      function SWEDA_RegistrarUsuario (CNPJ : AnsiString; IE : AnsiString; IM : AnsiString; SimboloMoeda : AnsiString; Centavos : Boolean; Senha : AnsiString) : SmallInt; overload;
      function SWEDA_InserirAliquota (Aliquota : PChar) : SmallInt;  overload;
      function SWEDA_InserirAliquota (Aliquota : String) : SmallInt; overload;
      function SWEDA_InserirAliquotaICMS (Aliquota : PChar) : SmallInt;  overload;
      function SWEDA_InserirAliquotaICMS (Aliquota : String) : SmallInt; overload;
      function SWEDA_InserirAliquotaISSQN (Aliquota : PChar) : SmallInt;  overload;
      function SWEDA_InserirAliquotaISSQN (Aliquota : String) : SmallInt; overload;
      function SWEDA_InserirRelatorioGerencial (Titulo : PChar) : SmallInt;  overload;
      function SWEDA_InserirRelatorioGerencial (Titulo : String) : SmallInt; overload;
      function SWEDA_InserirMeioPagamento (Denominacao : PChar; Classificacao : Word = 0) : SmallInt;  overload;
      function SWEDA_InserirMeioPagamento (Denominacao : String; Classificacao : Word = 0) : SmallInt; overload;
      function SWEDA_InserirONF (Denominacao : PChar; Tipo : Word = Word ('+')) : SmallInt;  overload;
      function SWEDA_InserirONF (Denominacao : String; Tipo : Word = Word ('+')) : SmallInt; overload;
      function SWEDA_GravarLeituraX(ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt;  overload;
      function SWEDA_GravarLeituraX(ArquivoSaida : String; Opcoes : Word = 0) : SmallInt; overload;
      function SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Completa : Boolean = true; Opcoes : Word = 0) : SmallInt;  overload;
      function SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida : String; SelecaoInicial : String; SelecaoFinal : String; Completa : Boolean = true; Opcoes : Word = 0) : SmallInt; overload;
      function SWEDA_GravarLeituraParametros(ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt;  overload;
      function SWEDA_GravarLeituraParametros(ArquivoSaida : String; Opcoes : Word = 0) : SmallInt; overload;
      function SWEDA_GravarFitaDetalhe (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Opcoes : Word = 0) : SmallInt;  overload;
      function SWEDA_GravarFitaDetalhe (ArquivoSaida : String; SelecaoInicial : String; SelecaoFinal : String; Opcoes : Word = 0) : SmallInt; overload;
      function SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Completa : Boolean = true; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;  overload;
      function SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial : String; SelecaoFinal : String = ''; Completa : Boolean = true; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; overload;
      function SWEDA_CapturarFitaDetalhe (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;  overload;
      function SWEDA_CapturarFitaDetalhe (SelecaoInicial : String; SelecaoFinal : String = ''; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; overload;
      function SWEDA_ObterRegistroRZ (Buffer : Pointer; Size : Smallint; ReducaoInicial : PChar = nil; ReducaoFinal : PChar = nil; Formato : SmallInt = 1) : SmallInt;  overload;
      function SWEDA_ObterRegistroRZ (Buffer : Pointer; Size : Smallint; ReducaoInicial : AnsiString; ReducaoFinal : AnsiString; Formato : SmallInt = 1) : SmallInt; overload;
      function SWEDA_ExecutarComandoFiscal (Comando : PChar) : SmallInt;  overload;
      function SWEDA_ExecutarComandoFiscal (Comando : String) : SmallInt; overload;
      function SWEDA_ObterStatusECF (Selecao : PChar) : SmallInt;  overload;
      function SWEDA_ObterStatusECF (Selecao : String) : SmallInt; overload;
      function SWEDA_ProcurarMeioPagamento (Denominacao : PChar) : SmallInt;  overload;
      function SWEDA_ProcurarMeioPagamento (Denominacao : AnsiString) : SmallInt; overload;
      function SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo : PChar; LogotipoAutenticacao : Pointer = nil; Extensao : Word = SizeOf (TLogotipoAutenticacao)) : Boolean;  overload;
      function SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo : String; LogotipoAutenticacao : Pointer = nil; Extensao : Word = SizeOf (TLogotipoAutenticacao)) : Boolean; overload;
      function SWEDA_AbrirArquivoLogotipoUsuario (Arquivo : PChar; LogotipoUsuario : Pointer = nil; Extensao : Word = SizeOf (TLogotipoUsuario)) : Boolean;  overload;
      function SWEDA_AbrirArquivoLogotipoUsuario (Arquivo : String; LogotipoUsuario : Pointer = nil; Extensao : Word = SizeOf (TLogotipoUsuario)) : Boolean; overload;

      destructor Destroy; override;


////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// Ponteiros

   private
      hConnectP : THandle;


      __SWEDA_CriarInterface                      : function (Buffer : Pointer = nil; Size : Integer = 0; EventoMensagem : TEventoMensagemC = nil) : Boolean; stdcall;
      __SWEDA_ConectarAplicativo                  : function (Identificacao : PChar) : SmallInt; stdcall;
      __SWEDA_IdentificarOperadorCaixa            : function (Identificacao : PChar) : SmallInt; stdcall;
      __SWEDA_RegistrarItem                       : function (Quantidade : PChar; Codigo : PChar; ValorUnitario : PChar; UnidadeMedida : PChar; SituacaoTributaria : PChar; Descricao : PChar) : SmallInt; stdcall;
      __SWEDA_RegistrarOperacaoNaoFiscal          : function (Denominacao : PChar; Total : PChar) : SmallInt; stdcall;
      __SWEDA_RegistrarConsumidor                 : function (CNPJ : PChar = nil; Nome : PChar = nil; Endereco : PChar = nil; Rodape : Boolean = false) : SmallInt; stdcall;
      __SWEDA_AplicarAcrescimoSobreItem           : function (ValorAcrescimo : PChar; Item : Word = 0) : SmallInt; stdcall;
      __SWEDA_AplicarDescontoSobreItem            : function (ValorDesconto : PChar; Item : Word = 0) : SmallInt; stdcall;
      __SWEDA_CancelarItem                        : function (Item : Word = 0) : SmallInt; stdcall;
      __SWEDA_ProcurarItem                        : function (Codigo : PChar; Quantidade : PChar = nil) : SmallInt; stdcall;
      __SWEDA_RegistrarPagamento                  : function (IndiceMeio : Word; Valor : PChar = nil; Texto : PChar = nil) : SmallInt; stdcall;
      __SWEDA_AplicarAcrescimoSubtotal            : function (ValorAcrescimo : PChar) : SmallInt; stdcall;
      __SWEDA_AplicarDescontoSubtotal             : function (ValorDesconto : PChar) : SmallInt; stdcall;
      __SWEDA_EmitirEstornoPagamento              : function (IndiceMeioEstornado : Word; ValorEstornado : PChar; IndiceMeioEfetivado : Word; ValorEfetivado : PChar) : SmallInt; stdcall;
      __SWEDA_AbrirCCD                            : function (IndiceMeio : Word; ValorOperacao : PChar; Parcelas : Word = 1) : SmallInt; stdcall;
      __SWEDA_AbrirCCDEstorno                     : function (CDC : PChar = nil) : SmallInt; stdcall;
      __SWEDA_AbrirRelatorioGerencial             : function (Titulo : PChar) : SmallInt; stdcall;
      __SWEDA_ImprimirCodigoBarras                : function (TipoCodigo : Word; Codigo : PChar; Alinhamento : Word; Altura : Word; Magnitude : Word; PosicaoHRI : Word; FonteHRI : Word; MargemEsquerda : Word) : SmallInt; stdcall;
      __SWEDA_ImprimirTextoNaoFiscal              : function (Texto : PChar) : SmallInt; stdcall;
      __SWEDA_ImprimirArquivoTexto                : function (ArquivoOrigem : PChar) : SmallInt; stdcall;
      __SWEDA_FecharDocumento                     : function (MensagemSuplementar : PChar; Opcoes : Word = 2) : SmallInt; stdcall;
      __SWEDA_EmitirLeituraMemoriaFiscal          : function (SelecaoInicial : PChar; SelecaoFinal : PChar; LeituraCompleta : Boolean = true) : SmallInt; stdcall;
      __SWEDA_ImprimirFitaDetalhe                 : function (SelecaoInicial : PChar; SelecaoFinal : PChar) : SmallInt; stdcall;
      __SWEDA_EmitirReducaoZ                      : function (Data : PChar = nil; Horario : PChar = nil; HorarioVerao : SmallInt = -1) : SmallInt; stdcall;
      __SWEDA_AjustarRelogioTempoReal             : function (Data : PChar; Horario : PChar; HorarioVerao : SmallInt = -1) : SmallInt; stdcall;
      __SWEDA_PreencherCheque                     : function (Banco : PChar; Valor : PChar; Favorecido : PChar = nil; Municipio : PChar = nil; Data : PChar = nil; MoedaSingular : PChar = nil; MoedaPlural : PChar = nil; Rodape : PChar = nil; Verso : PChar = nil; Opcoes : Word = 0; Timeout : Integer = 0) : SmallInt; stdcall;
      __SWEDA_Autenticar                          : function (Texto : PChar; Opcoes : Word = 0; Logotipo : Pointer = nil; TempoEspera : Integer = 10000) : SmallInt; stdcall;
      __SWEDA_GravarArquivoConfiguracao           : function (Parametros : Pointer; NomeArquivo : PChar = nil) : Boolean; stdcall;
      __SWEDA_LerArquivoConfiguracao              : function (NomeArquivo : PChar; Parametros : Pointer; Extensao : Word = SizeOf (TParametros)) : Boolean; stdcall;
      __SWEDA_CarregarArquivoConfiguracao         : function (NomeArquivo : PChar; Opcoes : Word) : Boolean; stdcall;
      __SWEDA_ProgramarParametrosCabecalhoRodape  : function (Loja : PChar; Caixa : PChar; LegendaCNPJ : PChar = nil; LegendaIE : PChar = nil; LegendaIM : PChar = nil) : SmallInt; stdcall;
      __SWEDA_ProgramarCliche                     : function (RazaoSocial : PChar; NomeFantasia : PChar; Endereco : PChar) : SmallInt; stdcall;
      __SWEDA_RegistrarUsuario                    : function (CNPJ : PChar; IE : PChar; IM : PChar; SimboloMoeda : PChar; Centavos : Boolean; Senha : PChar) : SmallInt; stdcall;
      __SWEDA_InserirAliquota                     : function (Aliquota : PChar) : SmallInt; stdcall;
      __SWEDA_InserirAliquotaICMS                 : function (Aliquota : PChar) : SmallInt; stdcall;
      __SWEDA_InserirAliquotaISSQN                : function (Aliquota : PChar) : SmallInt; stdcall;
      __SWEDA_InserirRelatorioGerencial           : function (Titulo : PChar) : SmallInt; stdcall;
      __SWEDA_InserirMeioPagamento                : function (Denominacao : PChar; Classificacao : Word = 0) : SmallInt; stdcall;
      __SWEDA_InserirONF                          : function (Denominacao : PChar; Tipo : Word = Word('+')) : SmallInt; stdcall;
      __SWEDA_GravarLeituraX                      : function (ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt; stdcall;
      __SWEDA_GravarLeituraMemoriaFiscal          : function (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Completa : Boolean = true; Opcoes : Word = 0) : SmallInt; stdcall;
      __SWEDA_GravarLeituraParametros             : function (ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt; stdcall;
      __SWEDA_GravarFitaDetalhe                   : function (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Opcoes : Word = 0) : SmallInt; stdcall;
      __SWEDA_CapturarLeituraMemoriaFiscal        : function (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Completa : Boolean = true; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; stdcall;
      __SWEDA_CapturarFitaDetalhe                 : function (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt; stdcall;
      __SWEDA_ObterRegistroRZ                     : function (Buffer : Pointer; Size : Smallint; ReducaoInicial : PChar = nil; ReducaoFinal : PChar = nil; Formato : SmallInt = 1) : SmallInt; stdcall;
      __SWEDA_ExecutarComandoFiscal               : function (Comando : PChar) : SmallInt; stdcall;
      __SWEDA_ObterStatusECF                      : function (Selecao : PChar) : SmallInt; stdcall;
      __SWEDA_ProcurarMeioPagamento               : function (Denominacao : PChar) : SmallInt; stdcall;
      __SWEDA_AbrirArquivoLogotipoAutenticacao    : function (Arquivo : PChar; LogotipoAutenticacao : Pointer = nil; Extensao : Word = SizeOf (TLogotipoAutenticacao)) : Boolean; stdcall;
      __SWEDA_AbrirArquivoLogotipoUsuario         : function (Arquivo : PChar; LogotipoUsuario : Pointer = nil; Extensao : Word = SizeOf (TLogotipoUsuario)) : Boolean; stdcall;

      function ConnectP_GetProcAddress(pszProcName : PChar) : Pointer;
      procedure ConnectP_ObterEnderecos;
end;


implementation



// TConnectP

constructor TConnectP.Create (CarregarDLL : Boolean);
begin
   hConnectP := 0;
   ConnectP_ObterEnderecos;

   if (CarregarDLL) then
      ConnectP_Carregar();
   SWEDA_CriarInterface (nil, 0, nil);
end;


function TConnectP.SWEDA_CriarInterface (Buffer : Pointer = nil; Size : Integer = 0; EventoMensagem : TEventoMensagemC = nil) : Boolean; stdcall;
begin
   Result := __SWEDA_CriarInterface (@Estado, SizeOf (TECFSweda), EventoMensagem);
end;


function TConnectP.ConnectP_Carregada : Boolean;
begin
   if (hConnectP = 0) then Result := false else Result := true;
end;


procedure ConnectP_FuncaoNaoCarregada();
begin
   Application.MessageBox (PChar ('Atenção: Sua aplicação tentou usar uma função da CONNECTP.DLL, sem antes carrega-la!' + #13#10 + '(Chame a função ConnectP_Carregar para carregar a DLL)'), PChar('E R R O !'), MB_OK or MB_APPLMODAL or MB_ICONEXCLAMATION);
   Halt(0);
end;


// Obtém endereço da função
function TConnectP.ConnectP_GetProcAddress(pszProcName : PChar) : Pointer;
var
   szDLL, szModulo : array [0.._MAX_PATH] of Char;
begin

   if (hConnectP = 0) then
      Result := @ConnectP_FuncaoNaoCarregada
   else
      Result := GetProcAddress (hConnectP, pszProcName);

   if (Result = nil) then
   begin
      GetModuleFileName (0, szModulo, sizeof (szModulo));
      GetModuleFileName (hConnectP, szDLL, sizeof (szDLL));
      Application.MessageBox (PChar (AnsiString ('O arquivo ') + ExtractFileName (AnsiString(szModulo)) + ' está vinculado ao ' + ExtractFileName (AnsiString(szDLL)) + ' de exportação que não foi encontrado: ' + pszProcName), PChar('Erro ao iniciar o programa'), MB_OK or MB_APPLMODAL or MB_ICONEXCLAMATION);
   end;
end;

procedure TConnectP.ConnectP_ObterEnderecos;
begin
   SWEDA_VersaoInterface := ConnectP_GetProcAddress ('SWEDA_VersaoInterface');
   SWEDA_ConectarECF := ConnectP_GetProcAddress ('SWEDA_ConectarECF');
   SWEDA_AtualizarArquivoConfiguracao := ConnectP_GetProcAddress ('SWEDA_AtualizarArquivoConfiguracao');
   SWEDA_ProgramarParametrosECF := ConnectP_GetProcAddress ('SWEDA_ProgramarParametrosECF');
   SWEDA_ECFLigado := ConnectP_GetProcAddress ('SWEDA_ECFLigado');
   SWEDA_AtualizarDataHorario := ConnectP_GetProcAddress ('SWEDA_AtualizarDataHorario');
   SWEDA_AbrirCupomFiscal := ConnectP_GetProcAddress ('SWEDA_AbrirCupomFiscal');
   SWEDA_CancelarDocumento := ConnectP_GetProcAddress ('SWEDA_CancelarDocumento');
   SWEDA_AbrirGaveta := ConnectP_GetProcAddress ('SWEDA_AbrirGaveta');
   SWEDA_EmitirLeituraX := ConnectP_GetProcAddress ('SWEDA_EmitirLeituraX');
   SWEDA_CapturarLeituraX := ConnectP_GetProcAddress ('SWEDA_CapturarLeituraX');
   SWEDA_CancelarEmissaoLMF := ConnectP_GetProcAddress ('SWEDA_CancelarEmissaoLMF');
   SWEDA_EmitirLeituraParametros := ConnectP_GetProcAddress ('SWEDA_EmitirLeituraParametros');
   SWEDA_CapturarLeituraParametros := ConnectP_GetProcAddress ('SWEDA_CapturarLeituraParametros');
   SWEDA_AbrirComprovanteNaoFiscal := ConnectP_GetProcAddress ('SWEDA_AbrirComprovanteNaoFiscal');
   SWEDA_ReconhecimentoCaracteresMagneticos := ConnectP_GetProcAddress ('SWEDA_ReconhecimentoCaracteresMagneticos');
   SWEDA_EmitirCupomAdicional := ConnectP_GetProcAddress ('SWEDA_EmitirCupomAdicional');
   SWEDA_ReimprimirDocumento := ConnectP_GetProcAddress ('SWEDA_ReimprimirDocumento');
   SWEDA_EmitirSegundaVia := ConnectP_GetProcAddress ('SWEDA_EmitirSegundaVia');
   SWEDA_ProgramarParametrosOperacionais := ConnectP_GetProcAddress ('SWEDA_ProgramarParametrosOperacionais');
   SWEDA_ProgramarAliquotas := ConnectP_GetProcAddress ('SWEDA_ProgramarAliquotas');
   SWEDA_HorarioVerao := ConnectP_GetProcAddress ('SWEDA_HorarioVerao');
   SWEDA_HabilitarHorarioVerao := ConnectP_GetProcAddress ('SWEDA_HabilitarHorarioVerao');
   SWEDA_DesabilitarHorarioVerao := ConnectP_GetProcAddress ('SWEDA_DesabilitarHorarioVerao');
   SWEDA_ProgramarMeiosPagamento := ConnectP_GetProcAddress ('SWEDA_ProgramarMeiosPagamento');
   SWEDA_ProgramarOperacoesNF := ConnectP_GetProcAddress ('SWEDA_ProgramarOperacoesNF');
   SWEDA_ProgramarLeiauteCheque := ConnectP_GetProcAddress ('SWEDA_ProgramarLeiauteCheque');
   SWEDA_DesconectarAplicativo := ConnectP_GetProcAddress ('SWEDA_DesconectarAplicativo');
   SWEDA_ZerarLeiautesCheque := ConnectP_GetProcAddress ('SWEDA_ZerarLeiautesCheque');
   SWEDA_ProgramarRelatoriosGerenciais := ConnectP_GetProcAddress ('SWEDA_ProgramarRelatoriosGerenciais');
   SWEDA_AvancarPapelBobina := ConnectP_GetProcAddress ('SWEDA_AvancarPapelBobina');
   SWEDA_CancelarPreenchimentoCheque := ConnectP_GetProcAddress ('SWEDA_CancelarPreenchimentoCheque');
   SWEDA_CancelarMICR := ConnectP_GetProcAddress ('SWEDA_CancelarMICR');
   SWEDA_AbrirReimpressaoCCD := ConnectP_GetProcAddress ('SWEDA_AbrirReimpressaoCCD');
   SWEDA_AbrirReimpressaoCCDEstorno := ConnectP_GetProcAddress ('SWEDA_AbrirReimpressaoCCDEstorno');
   SWEDA_ProgramarTotalizadoresNaoTributados := ConnectP_GetProcAddress ('SWEDA_ProgramarTotalizadoresNaoTributados');
   SWEDA_ImprimirLogotipoUsuario := ConnectP_GetProcAddress ('SWEDA_ImprimirLogotipoUsuario');
   SWEDA_GravarLogotipoUsuario := ConnectP_GetProcAddress ('SWEDA_GravarLogotipoUsuario');
   SWEDA_ExcluirLogotipoUsuario := ConnectP_GetProcAddress ('SWEDA_ExcluirLogotipoUsuario');
   SWEDA_AcionarGuilhotina := ConnectP_GetProcAddress ('SWEDA_AcionarGuilhotina');
   SWEDA_TotalizarDocumento := ConnectP_GetProcAddress ('SWEDA_TotalizarDocumento');
   SWEDA_ObterConsumoMFD := ConnectP_GetProcAddress ('SWEDA_ObterConsumoMFD');
   SWEDA_ObterPercentualConsumoMFD := ConnectP_GetProcAddress ('SWEDA_ObterPercentualConsumoMFD');
   SWEDA_InterromperCaptura := ConnectP_GetProcAddress ('SWEDA_InterromperCaptura');
   SWEDA_AlterarVelocidadeComunicacaoECF := ConnectP_GetProcAddress ('SWEDA_AlterarVelocidadeComunicacaoECF');
   __SWEDA_CriarInterface := ConnectP_GetProcAddress ('SWEDA_CriarInterface');
   __SWEDA_LerArquivoConfiguracao := ConnectP_GetProcAddress ('SWEDA_LerArquivoConfiguracao');
   __SWEDA_GravarArquivoConfiguracao := ConnectP_GetProcAddress ('SWEDA_GravarArquivoConfiguracao');
   __SWEDA_CarregarArquivoConfiguracao := ConnectP_GetProcAddress ('SWEDA_CarregarArquivoConfiguracao');
   __SWEDA_InserirAliquota := ConnectP_GetProcAddress ('SWEDA_InserirAliquota');
   __SWEDA_InserirAliquotaICMS := ConnectP_GetProcAddress ('SWEDA_InserirAliquotaICMS');
   __SWEDA_InserirAliquotaISSQN := ConnectP_GetProcAddress ('SWEDA_InserirAliquotaISSQN');
   __SWEDA_InserirMeioPagamento := ConnectP_GetProcAddress ('SWEDA_InserirMeioPagamento');
   __SWEDA_InserirRelatorioGerencial := ConnectP_GetProcAddress ('SWEDA_InserirRelatorioGerencial');
   __SWEDA_InserirONF := ConnectP_GetProcAddress ('SWEDA_InserirONF');
   __SWEDA_ExecutarComandoFiscal := ConnectP_GetProcAddress ('SWEDA_ExecutarComandoFiscal');
//          __SWEDA_DetectarECF := ConnectP_GetProcAddress ('SWEDA_DetectarECF');
   __SWEDA_RegistrarItem := ConnectP_GetProcAddress ('SWEDA_RegistrarItem');
   __SWEDA_AplicarAcrescimoSobreItem := ConnectP_GetProcAddress ('SWEDA_AplicarAcrescimoSobreItem');
   __SWEDA_AplicarDescontoSobreItem := ConnectP_GetProcAddress ('SWEDA_AplicarDescontoSobreItem');
   __SWEDA_CancelarItem := ConnectP_GetProcAddress ('SWEDA_CancelarItem');
   __SWEDA_ProcurarItem := ConnectP_GetProcAddress ('SWEDA_ProcurarItem');
   __SWEDA_RegistrarPagamento := ConnectP_GetProcAddress ('SWEDA_RegistrarPagamento');
   __SWEDA_FecharDocumento := ConnectP_GetProcAddress ('SWEDA_FecharDocumento');
   __SWEDA_ImprimirCodigoBarras := ConnectP_GetProcAddress ('SWEDA_ImprimirCodigoBarras');
   __SWEDA_RegistrarConsumidor := ConnectP_GetProcAddress ('SWEDA_RegistrarConsumidor');
   __SWEDA_EmitirEstornoPagamento := ConnectP_GetProcAddress ('SWEDA_EmitirEstornoPagamento');
   __SWEDA_PreencherCheque := ConnectP_GetProcAddress ('SWEDA_PreencherCheque');
   __SWEDA_GravarLeituraX := ConnectP_GetProcAddress ('SWEDA_GravarLeituraX');
   __SWEDA_EmitirReducaoZ := ConnectP_GetProcAddress ('SWEDA_EmitirReducaoZ');
   __SWEDA_GravarLeituraMemoriaFiscal := ConnectP_GetProcAddress ('SWEDA_GravarLeituraMemoriaFiscal');
   __SWEDA_EmitirLeituraMemoriaFiscal := ConnectP_GetProcAddress ('SWEDA_EmitirLeituraMemoriaFiscal');
   __SWEDA_CapturarLeituraMemoriaFiscal := ConnectP_GetProcAddress ('SWEDA_CapturarLeituraMemoriaFiscal');
   __SWEDA_GravarLeituraParametros := ConnectP_GetProcAddress ('SWEDA_GravarLeituraParametros');
   __SWEDA_RegistrarOperacaoNaoFiscal := ConnectP_GetProcAddress ('SWEDA_RegistrarOperacaoNaoFiscal');
   __SWEDA_AjustarRelogioTempoReal := ConnectP_GetProcAddress ('SWEDA_AjustarRelogioTempoReal');
   __SWEDA_ImprimirTextoNaoFiscal := ConnectP_GetProcAddress ('SWEDA_ImprimirTextoNaoFiscal');
   __SWEDA_ImprimirArquivoTexto := ConnectP_GetProcAddress ('SWEDA_ImprimirArquivoTexto');
   __SWEDA_ProgramarParametrosCabecalhoRodape := ConnectP_GetProcAddress ('SWEDA_ProgramarParametrosCabecalhoRodape');
   __SWEDA_ProgramarCliche := ConnectP_GetProcAddress ('SWEDA_ProgramarCliche');
   __SWEDA_RegistrarUsuario := ConnectP_GetProcAddress ('SWEDA_RegistrarUsuario');
   __SWEDA_ObterStatusECF := ConnectP_GetProcAddress ('SWEDA_ObterStatusECF');
   __SWEDA_ConectarAplicativo := ConnectP_GetProcAddress ('SWEDA_ConectarAplicativo');
   __SWEDA_AbrirRelatorioGerencial := ConnectP_GetProcAddress ('SWEDA_AbrirRelatorioGerencial');
   __SWEDA_ImprimirFitaDetalhe := ConnectP_GetProcAddress ('SWEDA_ImprimirFitaDetalhe');
   __SWEDA_CapturarFitaDetalhe := ConnectP_GetProcAddress ('SWEDA_CapturarFitaDetalhe');
   __SWEDA_GravarFitaDetalhe := ConnectP_GetProcAddress ('SWEDA_GravarFitaDetalhe');
   __SWEDA_AbrirCCD := ConnectP_GetProcAddress ('SWEDA_AbrirCCD');
   __SWEDA_AbrirCCDEstorno := ConnectP_GetProcAddress ('SWEDA_AbrirCCDEstorno');
   __SWEDA_AplicarAcrescimoSubtotal := ConnectP_GetProcAddress ('SWEDA_AplicarAcrescimoSubtotal');
   __SWEDA_AplicarDescontoSubtotal := ConnectP_GetProcAddress ('SWEDA_AplicarDescontoSubtotal');
   __SWEDA_IdentificarOperadorCaixa := ConnectP_GetProcAddress ('SWEDA_IdentificarOperadorCaixa');
   __SWEDA_Autenticar := ConnectP_GetProcAddress ('SWEDA_Autenticar');
   __SWEDA_AbrirArquivoLogotipoAutenticacao := ConnectP_GetProcAddress ('SWEDA_AbrirArquivoLogotipoAutenticacao');
   __SWEDA_AbrirArquivoLogotipoUsuario := ConnectP_GetProcAddress ('SWEDA_AbrirArquivoLogotipoUsuario');
   __SWEDA_ProcurarMeioPagamento := ConnectP_GetProcAddress ('SWEDA_ProcurarMeioPagamento');
   __SWEDA_ObterRegistroRZ := ConnectP_GetProcAddress ('SWEDA_ObterRegistroRZ');
end;


// Carregamento da DLL
function TConnectP.ConnectP_Carregar : Boolean;
var
   szPath : array [0.._MAX_PATH+50] of Char;
   Path : AnsiString;
begin

   if (hConnectP <> 0) then
   begin
      Result := true;
      Exit;
   end;

// Procura pela DLL no diretório da aplicação...
   GetModuleFileName (0, szPath, _MAX_PATH);
   Path := ExtractFilePath (szPath) + 'SWTECF.DLL';
   hConnectP := Windows.LoadLibrary (PChar (Path));

// Procura pela DLL no diretório do sistema...
   if (hConnectP = 0) then
   begin
      GetSystemDirectory (szPath, _MAX_PATH);
      Path := ExtractFilePath (szPath) + 'SWTECF.DLL';
      hConnectP := Windows.LoadLibrary (PChar (Path));
   end;

// Procura pela DLL no diretório corrente...
   if (hConnectP = 0) then
      hConnectP := Windows.LoadLibrary ('SWTECF.DLL');

   if (hConnectP = 0) then
   begin
      Application.MessageBox (PChar ('O arquivo .DLL requerido, SWMFD.DLL, não foi encontrado.'), PChar ('Erro ao iniciar o programa'), MB_OK or MB_ICONEXCLAMATION);
      Result := false;
      Exit;
   end;

   ConnectP_ObterEnderecos;

   if (@SWEDA_VersaoInterface = nil) Or
      (@__SWEDA_CriarInterface = nil) Or
      (@SWEDA_ConectarECF = nil) Or
      (@SWEDA_AtualizarArquivoConfiguracao = nil) Or
      (@SWEDA_ProgramarParametrosECF = nil) Or
      (@SWEDA_EmitirLeituraParametros = nil) Or
      (@SWEDA_CapturarLeituraParametros = nil) Or
      (@SWEDA_CancelarEmissaoLMF = nil) Or
      (@SWEDA_EmitirLeituraX = nil) Or
      (@SWEDA_CapturarLeituraX = nil) Or
      (@SWEDA_AbrirGaveta = nil) Or
      (@SWEDA_ECFLigado = nil) Or
      (@SWEDA_AtualizarDataHorario = nil) Or
      (@SWEDA_AbrirCupomFiscal = nil) Or
      (@SWEDA_CancelarDocumento = nil) Or
      (@SWEDA_AbrirComprovanteNaoFiscal = nil) Or
      (@SWEDA_ReconhecimentoCaracteresMagneticos = nil) Or
      (@SWEDA_EmitirCupomAdicional = nil) Or
      (@SWEDA_ReimprimirDocumento = nil) Or
      (@SWEDA_EmitirSegundaVia = nil) Or
      (@SWEDA_ProgramarParametrosOperacionais= nil) Or
      (@SWEDA_ProgramarAliquotas = nil) Or
      (@SWEDA_HorarioVerao = nil) Or
      (@SWEDA_HabilitarHorarioVerao = nil) Or
      (@SWEDA_DesabilitarHorarioVerao = nil) Or
      (@SWEDA_ProgramarMeiosPagamento = nil) Or
      (@SWEDA_ProgramarOperacoesNF = nil) Or
      (@SWEDA_ProgramarLeiauteCheque = nil) Or
      (@SWEDA_DesconectarAplicativo = nil) Or
      (@SWEDA_ZerarLeiautesCheque = nil) Or
      (@SWEDA_ProgramarRelatoriosGerenciais = nil) Or
      (@SWEDA_AvancarPapelBobina = nil) Or
      (@SWEDA_CancelarPreenchimentoCheque = nil) Or
      (@SWEDA_CancelarMICR = nil) Or
      (@SWEDA_AbrirReimpressaoCCD = nil) Or
      (@SWEDA_AbrirReimpressaoCCDEstorno = nil) Or
      (@SWEDA_ProgramarTotalizadoresNaoTributados = nil) Or
      (@SWEDA_ImprimirLogotipoUsuario = nil) Or
      (@SWEDA_GravarLogotipoUsuario = nil) Or
      (@SWEDA_ExcluirLogotipoUsuario = nil) Or
      (@SWEDA_AcionarGuilhotina = nil) Or
      (@SWEDA_TotalizarDocumento = nil) Or
      (@SWEDA_ObterConsumoMFD = nil) Or
      (@SWEDA_ObterPercentualConsumoMFD = nil) Or
      (@SWEDA_InterromperCaptura = nil) Or
      (@SWEDA_AlterarVelocidadeComunicacaoECF = nil) Or
      (@__SWEDA_LerArquivoConfiguracao = nil) Or
      (@__SWEDA_GravarArquivoConfiguracao = nil) Or
      (@__SWEDA_CarregarArquivoConfiguracao = nil) Or
      (@__SWEDA_InserirAliquota = nil) Or
      (@__SWEDA_InserirAliquotaICMS = nil) Or
      (@__SWEDA_InserirAliquotaISSQN = nil) Or
      (@__SWEDA_InserirMeioPagamento = nil) Or
      (@__SWEDA_InserirRelatorioGerencial = nil) Or
      (@__SWEDA_InserirONF = nil) Or
      (@__SWEDA_ExecutarComandoFiscal = nil) Or
//    (@__SWEDA_DetectarECF = nil) Or
      (@__SWEDA_RegistrarItem = nil) Or
      (@__SWEDA_AplicarAcrescimoSobreItem = nil) Or
      (@__SWEDA_AplicarDescontoSobreItem = nil) Or
      (@__SWEDA_CancelarItem = nil) Or
      (@__SWEDA_ProcurarItem = nil) Or
      (@__SWEDA_RegistrarPagamento = nil) Or
      (@__SWEDA_FecharDocumento = nil) Or
      (@__SWEDA_ImprimirCodigoBarras = nil) Or
      (@__SWEDA_RegistrarConsumidor = nil) Or
      (@__SWEDA_EmitirEstornoPagamento = nil) Or
      (@__SWEDA_PreencherCheque = nil) Or
      (@__SWEDA_GravarLeituraX = nil) Or
      (@__SWEDA_EmitirReducaoZ = nil) Or
      (@__SWEDA_GravarLeituraMemoriaFiscal = nil) Or
      (@__SWEDA_EmitirLeituraMemoriaFiscal = nil) Or
      (@__SWEDA_CapturarLeituraMemoriaFiscal = nil) Or
      (@__SWEDA_GravarLeituraParametros = nil) Or
      (@__SWEDA_RegistrarOperacaoNaoFiscal = nil) Or
      (@__SWEDA_AjustarRelogioTempoReal = nil) Or
      (@__SWEDA_ImprimirTextoNaoFiscal = nil) Or
      (@__SWEDA_ImprimirArquivoTexto = nil) Or
      (@__SWEDA_ProgramarParametrosCabecalhoRodape= nil) Or
      (@__SWEDA_ProgramarCliche = nil) Or
      (@__SWEDA_RegistrarUsuario = nil) Or
      (@__SWEDA_ObterStatusECF = nil) Or
      (@__SWEDA_ConectarAplicativo= nil) Or
      (@__SWEDA_AbrirRelatorioGerencial = nil) Or
      (@__SWEDA_ImprimirFitaDetalhe = nil) Or
      (@__SWEDA_CapturarFitaDetalhe = nil) Or
      (@__SWEDA_GravarFitaDetalhe = nil) Or
      (@__SWEDA_AbrirCCD = nil) Or
      (@__SWEDA_AbrirCCDEstorno = nil) Or
      (@__SWEDA_AplicarAcrescimoSubtotal = nil) Or
      (@__SWEDA_AplicarDescontoSubtotal = nil) Or
      (@__SWEDA_IdentificarOperadorCaixa = nil) Or
      (@__SWEDA_Autenticar = nil) Or
      (@__SWEDA_AbrirArquivoLogotipoAutenticacao = nil) Or
      (@__SWEDA_AbrirArquivoLogotipoUsuario = nil) Or
      (@__SWEDA_ProcurarMeioPagamento = nil) Or
      (@__SWEDA_ObterRegistroRZ = nil) then
   begin
      ConnectP_Descarregar;
      Result := false;
   end;

   Result := true;
end;


// Descarregamento da DLL
procedure TConnectP.ConnectP_Descarregar;
begin
   if (hConnectP = 0) then
      Exit;

   Windows.FreeLibrary (hConnectP);
   hConnectP := 0;
   ConnectP_ObterEnderecos;
end;


// Destrutor da classe
destructor TConnectP.Destroy;
begin
   ConnectP_Descarregar();
   inherited;
end;



function TConnectP.SWEDA_ConectarAplicativo(Identificacao : PChar) : SmallInt;
begin
   Result := __SWEDA_ConectarAplicativo(Identificacao);
end;


function TConnectP.SWEDA_ConectarAplicativo(Identificacao : String) : SmallInt;
begin
   Result := SWEDA_ConectarAplicativo(PChar (Identificacao));
end;


function TConnectP.SWEDA_IdentificarOperadorCaixa(Identificacao : PChar) : SmallInt;
begin
   Result := __SWEDA_IdentificarOperadorCaixa(Identificacao);
end;


function TConnectP.SWEDA_IdentificarOperadorCaixa(Identificacao : String) : SmallInt;
begin
   Result := SWEDA_IdentificarOperadorCaixa(PChar (Identificacao));
end;


function TConnectP.SWEDA_RegistrarItem (Quantidade : PChar; Codigo : PChar; ValorUnitario : PChar; UnidadeMedida : PChar; SituacaoTributaria : PChar; Descricao : PChar) : SmallInt;
begin
   Result := __SWEDA_RegistrarItem (Quantidade, Codigo, ValorUnitario, UnidadeMedida, SituacaoTributaria, Descricao);
end;


function TConnectP.SWEDA_RegistrarItem (Quantidade : String; Codigo : String; ValorUnitario : String; UnidadeMedida : String; SituacaoTributaria : String; Descricao : String) : SmallInt;
begin
   Result := SWEDA_RegistrarItem (PChar (Quantidade), PChar (Codigo), PChar (ValorUnitario), PChar (UnidadeMedida), PChar (SituacaoTributaria), PChar (Descricao));
end;


function TConnectP.SWEDA_RegistrarOperacaoNaoFiscal (Denominacao : PChar; Total : PChar) : SmallInt;
begin
   Result := __SWEDA_RegistrarOperacaoNaoFiscal (Denominacao, Total);
end;


function TConnectP.SWEDA_RegistrarOperacaoNaoFiscal(Denominacao : String; Total : String) : SmallInt;
begin
   Result := SWEDA_RegistrarOperacaoNaoFiscal (PChar (Denominacao), PChar (Total));
end;


function TConnectP.SWEDA_RegistrarConsumidor(CNPJ : PChar = nil; Nome : PChar = nil; Endereco : PChar = nil; Rodape : Boolean = false) : SmallInt;
begin
   Result := __SWEDA_RegistrarConsumidor (CNPJ, Nome, Endereco, Rodape);
end;


function TConnectP.SWEDA_RegistrarConsumidor(CNPJ : String = ''; Nome : String = ''; Endereco : String = ''; Rodape : Boolean = false) : SmallInt;
begin
   Result := SWEDA_RegistrarConsumidor (PChar (CNPJ), PChar (Nome), PChar (Endereco), Rodape);
end;


function TConnectP.SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo : PChar; Item : Word = 0) : SmallInt;
begin
   Result := __SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo, Item);
end;


function TConnectP.SWEDA_AplicarAcrescimoSobreItem (ValorAcrescimo : String; Item : Word = 0) : SmallInt;
begin
   Result := SWEDA_AplicarAcrescimoSobreItem (PChar (ValorAcrescimo), Item);
end;


function TConnectP.SWEDA_AplicarDescontoSobreItem (ValorDesconto : PChar; Item : Word = 0) : SmallInt; 
begin
   Result := __SWEDA_AplicarDescontoSobreItem (ValorDesconto, Item);
end;


function TConnectP.SWEDA_AplicarDescontoSobreItem (ValorDesconto : String; Item : Word = 0) : SmallInt;
begin
   Result := SWEDA_AplicarDescontoSobreItem (PChar (ValorDesconto), Item);
end;


function TConnectP.SWEDA_CancelarItem (Item : Word = 0) : SmallInt; 
begin
   Result := __SWEDA_CancelarItem (Item);
end;


function TConnectP.SWEDA_ProcurarItem (Codigo : PChar; Quantidade : PChar = nil) : SmallInt;
begin
   Result := __SWEDA_ProcurarItem (Codigo, Quantidade);
end;


function TConnectP.SWEDA_ProcurarItem (Codigo : String; Quantidade : String = '') : SmallInt;
begin
   Result := SWEDA_ProcurarItem (PChar (Codigo), PChar (Quantidade));
end;


function TConnectP.SWEDA_RegistrarPagamento (IndiceMeio : Word; Valor : PChar = nil; Texto : PChar = nil) : SmallInt; 
begin
   Result := __SWEDA_RegistrarPagamento (IndiceMeio, Valor, Texto);
end;


function TConnectP.SWEDA_RegistrarPagamento (IndiceMeio : Word; Valor : String; Texto : String = '') : SmallInt;
begin
   Result := SWEDA_RegistrarPagamento (IndiceMeio, PChar (Valor), PChar (Texto));
end;


function TConnectP.SWEDA_RegistrarPagamento (DenominacaoMeio : PChar; Valor : PChar = nil; Texto : PChar = nil) : SmallInt;
begin
   Result := SWEDA_RegistrarPagamento (SWEDA_ProcurarMeioPagamento (DenominacaoMeio), Valor, Texto);
end;


function TConnectP.SWEDA_RegistrarPagamento (DenominacaoMeio : String; Valor : String = ''; Texto : String = '') : SmallInt;
var
PValor : PChar;
begin
   if (Valor = '') then PValor := PChar (Valor) else PValor := nil;
       Result := SWEDA_RegistrarPagamento (PChar (DenominacaoMeio), PValor, PChar (Texto));
end;


function TConnectP.SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo : PChar) : SmallInt;
begin
   Result := __SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo);
end;


function TConnectP.SWEDA_AplicarAcrescimoSubtotal (ValorAcrescimo : String) : SmallInt;
begin
   Result := SWEDA_AplicarAcrescimoSubtotal (PChar (ValorAcrescimo));
end;


function TConnectP.SWEDA_AplicarDescontoSubtotal (ValorDesconto : PChar) : SmallInt;
begin
   Result := __SWEDA_AplicarDescontoSubtotal (ValorDesconto);
end;


function TConnectP.SWEDA_AplicarDescontoSubtotal (ValorDesconto : String) : SmallInt;
begin
   Result := SWEDA_AplicarDescontoSubtotal (PChar (ValorDesconto));
end;


function TConnectP.SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado : Word; ValorEstornado : PChar; IndiceMeioEfetivado : Word; ValorEfetivado : PChar) : SmallInt;
begin
   Result := __SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado, ValorEstornado, IndiceMeioEfetivado, ValorEfetivado);
end;


function TConnectP.SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado : Word; ValorEstornado : String; IndiceMeioEfetivado : Word; ValorEfetivado : String) : SmallInt;
begin
   Result := SWEDA_EmitirEstornoPagamento (IndiceMeioEstornado, PChar (ValorEstornado), IndiceMeioEfetivado, PChar (ValorEfetivado));
end;


function TConnectP.SWEDA_EmitirEstornoPagamento (DenominacaoMeioEstornado : PChar; ValorEstornado : PChar; DenominacaoMeioEfetivado : PChar; ValorEfetivado : PChar) : SmallInt;
begin
   Result := SWEDA_EmitirEstornoPagamento (SWEDA_ProcurarMeioPagamento (DenominacaoMeioEstornado), ValorEstornado, SWEDA_ProcurarMeioPagamento (DenominacaoMeioEfetivado),  ValorEfetivado)
end;


function TConnectP.SWEDA_EmitirEstornoPagamento (DenominacaoMeioEstornado : String; ValorEstornado : String; DenominacaoMeioEfetivado : String; ValorEfetivado : String) : SmallInt;
begin
   Result := SWEDA_EmitirEstornoPagamento (PChar (DenominacaoMeioEstornado), PChar (ValorEstornado), PChar (DenominacaoMeioEfetivado), PChar (ValorEfetivado));
end;


function TConnectP.SWEDA_AbrirCCD (IndiceMeio : Word; ValorOperacao : PChar; Parcelas : Word = 1) : SmallInt;
begin
   Result := __SWEDA_AbrirCCD (IndiceMeio, ValorOperacao, Parcelas);
end;


function TConnectP.SWEDA_AbrirCCD (IndiceMeio : Word; ValorOperacao : String; Parcelas : Word = 1) : SmallInt;
begin
   Result := SWEDA_AbrirCCD (IndiceMeio, PChar (ValorOperacao), Parcelas)
end;


function TConnectP.SWEDA_AbrirCCD (DenominacaoMeio : PChar; ValorOperacao : PChar; Parcelas : Word = 1) : SmallInt;
begin
   Result := SWEDA_AbrirCCD (SWEDA_ProcurarMeioPagamento (DenominacaoMeio), ValorOperacao, Parcelas);

end;


function TConnectP.SWEDA_AbrirCCD (DenominacaoMeio : String; ValorOperacao : String; Parcelas : Word = 1) : SmallInt;
begin
   Result := SWEDA_AbrirCCD (PChar (DenominacaoMeio), PChar (ValorOperacao), Parcelas);
end;


function TConnectP.SWEDA_AbrirCCDEstorno(CDC : PChar = nil) : SmallInt;
begin
   Result := __SWEDA_AbrirCCDEstorno(CDC);
end;


function TConnectP.SWEDA_AbrirCCDEstorno(CDC : String) : SmallInt;
begin
   Result := SWEDA_AbrirCCDEstorno(PChar (CDC));
end;


function TConnectP.SWEDA_AbrirRelatorioGerencial (Titulo : PChar) : SmallInt;
begin
   Result := __SWEDA_AbrirRelatorioGerencial (Titulo);
end;


function TConnectP.SWEDA_AbrirRelatorioGerencial (Titulo : String) : SmallInt;
begin
   Result := SWEDA_AbrirRelatorioGerencial (PChar (Titulo));
end;


function TConnectP.SWEDA_ImprimirCodigoBarras (TipoCodigo : Word; Codigo : PChar; Alinhamento : Word; Altura : Word; Magnitude : Word; PosicaoHRI : Word; FonteHRI : Word; MargemEsquerda : Word) : SmallInt;
begin
   Result := __SWEDA_ImprimirCodigoBarras (TipoCodigo, Codigo, Alinhamento, Altura, Magnitude, PosicaoHRI, FonteHRI, MargemEsquerda);
end;


function TConnectP.SWEDA_ImprimirCodigoBarras (TipoCodigo : Word; Codigo : String; Alinhamento : Word; Altura : Word; Magnitude : Word; PosicaoHRI : Word; FonteHRI : Word; MargemEsquerda : Word) : SmallInt;
begin
   Result := SWEDA_ImprimirCodigoBarras (TipoCodigo, PChar (Codigo), Alinhamento, Altura, Magnitude, PosicaoHRI, FonteHRI, MargemEsquerda);
end;


function TConnectP.SWEDA_ImprimirTextoNaoFiscal (Texto : PChar) : SmallInt;
begin
   Result := __SWEDA_ImprimirTextoNaoFiscal (Texto);
end;


function TConnectP.SWEDA_ImprimirTextoNaoFiscal (Texto : String) : SmallInt;
begin
   Result := SWEDA_ImprimirTextoNaoFiscal (PChar (Texto));
end;


function TConnectP.SWEDA_ImprimirArquivoTexto (ArquivoOrigem : PChar) : SmallInt; 
begin
   Result := __SWEDA_ImprimirArquivoTexto (ArquivoOrigem);
end;


function TConnectP.SWEDA_ImprimirArquivoTexto (ArquivoOrigem : String) : SmallInt;
begin
   Result := SWEDA_ImprimirArquivoTexto (PChar (ArquivoOrigem));  
end;


function TConnectP.SWEDA_FecharDocumento(MensagemSuplementar : PChar; Opcoes : Word = 2) : SmallInt;
begin
   Result := __SWEDA_FecharDocumento(MensagemSuplementar, Opcoes);
end;


function TConnectP.SWEDA_FecharDocumento(MensagemSuplementar : String; Opcoes : Word = 2) : SmallInt;
begin
   Result := SWEDA_FecharDocumento(PChar (MensagemSuplementar), Opcoes);
end;


function TConnectP.SWEDA_FecharDocumento(Opcoes : Word = 2) : SmallInt;
begin                                
   Result := SWEDA_FecharDocumento('', Opcoes);
end;


function TConnectP.SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial : PChar; SelecaoFinal : PChar; LeituraCompleta : Boolean = true) : SmallInt;
begin
   Result := __SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial, SelecaoFinal, LeituraCompleta);
end;


function TConnectP.SWEDA_EmitirLeituraMemoriaFiscal (SelecaoInicial : String; SelecaoFinal : String; LeituraCompleta : Boolean = true) : SmallInt;
begin
   Result := SWEDA_EmitirLeituraMemoriaFiscal (PChar (SelecaoInicial), PChar (SelecaoFinal), LeituraCompleta);
end;


function TConnectP.SWEDA_ImprimirFitaDetalhe (SelecaoInicial : PChar; SelecaoFinal : PChar) : SmallInt;
begin
   Result := __SWEDA_ImprimirFitaDetalhe (SelecaoInicial, SelecaoFinal);
end;


function TConnectP.SWEDA_ImprimirFitaDetalhe (SelecaoInicial : String; SelecaoFinal : String) : SmallInt;
begin
   Result := SWEDA_ImprimirFitaDetalhe (PChar (SelecaoInicial), PChar (SelecaoFinal));
end;


function TConnectP.SWEDA_EmitirReducaoZ(Data : PChar = nil; Horario : PChar = nil; HorarioVerao : SmallInt = -1) : SmallInt;
begin
   Result := __SWEDA_EmitirReducaoZ(Data, Horario, HorarioVerao);
end;


function TConnectP.SWEDA_EmitirReducaoZ(Data : String; Horario : String; HorarioVerao : SmallInt = -1) : SmallInt;
begin
   Result := SWEDA_EmitirReducaoZ(PChar (Data), PChar (Horario), HorarioVerao);
end;


function TConnectP.SWEDA_AjustarRelogioTempoReal(Data : PChar; Horario : PChar; HorarioVerao : SmallInt = -1) : SmallInt;
begin
   Result := __SWEDA_AjustarRelogioTempoReal(Data, Horario, HorarioVerao);
end;


function TConnectP.SWEDA_AjustarRelogioTempoReal(Data : String; Horario : String; HorarioVerao : SmallInt = -1) : SmallInt;
begin
   Result := SWEDA_AjustarRelogioTempoReal(PChar (Data), PChar (Horario), HorarioVerao);
end;


function TConnectP.SWEDA_PreencherCheque (Banco : PChar; Valor : PChar; Favorecido : PChar = nil; Municipio : PChar = nil; Data : PChar = nil; MoedaSingular : PChar = nil; MoedaPlural : PChar = nil; Rodape : PChar = nil; Verso : PChar = nil; Opcoes : Word = 0; Timeout : Integer = 0) : SmallInt;
begin
   Result := __SWEDA_PreencherCheque (Banco, Valor, Favorecido, Municipio, Data, MoedaSingular, MoedaPlural, Rodape, Verso, Opcoes, Timeout);
end;


function TConnectP.SWEDA_PreencherCheque (Banco : String; Valor : String; Favorecido : String = ''; Municipio : String = ''; Data : String = ''; MoedaSingular : String = ''; MoedaPlural : String = ''; Rodape : String = ''; Verso : String = ''; Opcoes : Word = 0; Timeout : Integer = 0) : SmallInt;
begin
   Result := SWEDA_PreencherCheque (PChar (Banco), PChar (Valor), PChar (Favorecido), PChar (Municipio), PChar (Data), PChar (MoedaSingular), PChar (MoedaPlural), PChar (Rodape), PChar (Verso), Opcoes, Timeout);
end;


function TConnectP.SWEDA_Autenticar(Texto : PChar; Opcoes : Word = 0; Logotipo : Pointer = nil; TempoEspera : Integer = 10000) : SmallInt;
begin
   Result := __SWEDA_Autenticar(Texto, Opcoes, Logotipo, TempoEspera);
end;


function TConnectP.SWEDA_Autenticar(Texto : String; Opcoes : Word = 0; Logotipo : Pointer = nil; TempoEspera : Integer = 10000) : SmallInt;
begin
   Result := SWEDA_Autenticar(PChar (Texto), Opcoes, Logotipo, TempoEspera);
end;


function TConnectP.SWEDA_GravarArquivoConfiguracao(Parametros : Pointer; NomeArquivo : PChar = nil) : Boolean;
begin
   Result := __SWEDA_GravarArquivoConfiguracao(Parametros, NomeArquivo);
end;


function TConnectP.SWEDA_GravarArquivoConfiguracao(Parametros : Pointer; NomeArquivo : String) : Boolean;
begin
   Result := SWEDA_GravarArquivoConfiguracao(Parametros, PChar (NomeArquivo));
end;


function TConnectP.SWEDA_LerArquivoConfiguracao(NomeArquivo : PChar; Parametros : Pointer; Extensao : Word = SizeOf (TParametros)) : Boolean;
begin
   Result := __SWEDA_LerArquivoConfiguracao(NomeArquivo, Parametros, Extensao);
end;


function TConnectP.SWEDA_LerArquivoConfiguracao(NomeArquivo : String; Parametros : Pointer; Extensao : Word = SizeOf (TParametros)) : Boolean;
begin
   Result := SWEDA_LerArquivoConfiguracao(PChar (NomeArquivo), Parametros, Extensao);
end;


function TConnectP.SWEDA_CarregarArquivoConfiguracao(NomeArquivo : PChar; Opcoes : Word) : Boolean; 
begin
   Result := __SWEDA_CarregarArquivoConfiguracao(NomeArquivo, Opcoes);
end;


function TConnectP.SWEDA_CarregarArquivoConfiguracao(NomeArquivo : String; Opcoes : Word) : Boolean;
begin
   Result := SWEDA_CarregarArquivoConfiguracao(PChar (NomeArquivo), Opcoes);
end;


function TConnectP.SWEDA_ProgramarParametrosCabecalhoRodape (Loja : PChar; Caixa : PChar; LegendaCNPJ : PChar = nil; LegendaIE : PChar = nil; LegendaIM : PChar = nil) : SmallInt;
begin
   Result := __SWEDA_ProgramarParametrosCabecalhoRodape (Loja, Caixa, LegendaCNPJ, LegendaIE, LegendaIM);  
end;


function TConnectP.SWEDA_ProgramarParametrosCabecalhoRodape (Loja : String; Caixa : String; LegendaCNPJ : String = ''; LegendaIE : String = ''; LegendaIM : String = '') : SmallInt;
begin
   Result := SWEDA_ProgramarParametrosCabecalhoRodape (PChar (Loja), PChar (Caixa), PChar (LegendaCNPJ), PChar (LegendaIE), PChar (LegendaIM));
end;


function TConnectP.SWEDA_ProgramarCliche(RazaoSocial : PChar; NomeFantasia : PChar; Endereco : PChar) : SmallInt; 
begin
   Result := __SWEDA_ProgramarCliche(RazaoSocial, NomeFantasia, Endereco);
end;


function TConnectP.SWEDA_ProgramarCliche(RazaoSocial : String; NomeFantasia : String; Endereco : String) : SmallInt;
begin
   Result := SWEDA_ProgramarCliche(PChar (RazaoSocial), PChar (NomeFantasia), PChar (Endereco));
end;


function TConnectP.SWEDA_ProgramarCliche(Cliche : TCliche) : SmallInt;
begin
   Result := SWEDA_ProgramarCliche(Cliche.RazaoSocial, Cliche.NomeFantasia, Cliche.Endereco);
end;


function TConnectP.SWEDA_RegistrarUsuario (CNPJ : PChar; IE : PChar; IM : PChar; SimboloMoeda : PChar; Centavos : Boolean; Senha : PChar) : SmallInt;
begin
   Result := SWEDA_RegistrarUsuario (CNPJ, IE, IM, SimboloMoeda, Centavos, Senha);
end;


function TConnectP.SWEDA_RegistrarUsuario (CNPJ : AnsiString; IE : AnsiString; IM : AnsiString; SimboloMoeda : AnsiString; Centavos : Boolean; Senha : AnsiString) : SmallInt;
begin
   Result := SWEDA_RegistrarUsuario (PChar (CNPJ), PChar (IE), PChar (IM), PChar (SimboloMoeda), Centavos, PChar (Senha));
end;


function TConnectP.SWEDA_InserirAliquota (Aliquota : PChar) : SmallInt;
begin
   Result := __SWEDA_InserirAliquota (Aliquota);
end;


function TConnectP.SWEDA_InserirAliquota (Aliquota : String) : SmallInt;
begin
   Result := SWEDA_InserirAliquota (PChar (Aliquota));
end;


function TConnectP.SWEDA_InserirAliquotaICMS (Aliquota : PChar) : SmallInt;
begin
   Result := __SWEDA_InserirAliquotaICMS (Aliquota);
end;


function TConnectP.SWEDA_InserirAliquotaICMS (Aliquota : String) : SmallInt;
begin
   Result := SWEDA_InserirAliquotaICMS (PChar (Aliquota));
end;


function TConnectP.SWEDA_InserirAliquotaISSQN (Aliquota : PChar) : SmallInt;
begin
   Result := __SWEDA_InserirAliquotaISSQN (Aliquota);
end;


function TConnectP.SWEDA_InserirAliquotaISSQN (Aliquota : String) : SmallInt;
begin
   Result := SWEDA_InserirAliquotaISSQN (PChar (Aliquota));
end;


function TConnectP.SWEDA_InserirRelatorioGerencial (Titulo : PChar) : SmallInt;
begin
   Result := __SWEDA_InserirRelatorioGerencial (Titulo);
end;


function TConnectP.SWEDA_InserirRelatorioGerencial (Titulo : String) : SmallInt;
begin
   Result := SWEDA_InserirRelatorioGerencial (PChar (Titulo));
end;


function TConnectP.SWEDA_InserirMeioPagamento (Denominacao : PChar; Classificacao : Word = 0) : SmallInt;
begin
   Result := __SWEDA_InserirMeioPagamento (Denominacao, Classificacao);
end;


function TConnectP.SWEDA_InserirMeioPagamento (Denominacao : String; Classificacao : Word = 0) : SmallInt;
begin
   Result := SWEDA_InserirMeioPagamento (PChar (Denominacao), Classificacao);
end;


function TConnectP.SWEDA_InserirONF (Denominacao : PChar; Tipo : Word = Word ('+')) : SmallInt;
begin
   Result := __SWEDA_InserirONF (Denominacao, Tipo);
end;


function TConnectP.SWEDA_InserirONF (Denominacao : String; Tipo : Word = Word ('+')) : SmallInt;
begin
   Result := SWEDA_InserirONF (PChar (Denominacao), Tipo);
end;


function TConnectP.SWEDA_GravarLeituraX(ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt;
begin
   Result := __SWEDA_GravarLeituraX(ArquivoSaida, Opcoes);
end;


function TConnectP.SWEDA_GravarLeituraX(ArquivoSaida : String; Opcoes : Word = 0) : SmallInt;
begin
   Result := SWEDA_GravarLeituraX(PChar (ArquivoSaida), Opcoes);
end;


function TConnectP.SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Completa : Boolean = true; Opcoes : Word = 0) : SmallInt; 
begin
   Result := __SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida, SelecaoInicial, SelecaoFinal, Completa, Opcoes);  
end;


function TConnectP.SWEDA_GravarLeituraMemoriaFiscal (ArquivoSaida : String; SelecaoInicial : String; SelecaoFinal : String; Completa : Boolean = true; Opcoes : Word = 0) : SmallInt;
begin
   Result := SWEDA_GravarLeituraMemoriaFiscal (PChar (ArquivoSaida), PChar (SelecaoInicial), PChar (SelecaoFinal), Completa, Opcoes);  
end;


function TConnectP.SWEDA_GravarLeituraParametros(ArquivoSaida : PChar; Opcoes : Word = 0) : SmallInt; 
begin
   Result := __SWEDA_GravarLeituraParametros(ArquivoSaida, Opcoes);
end;


function TConnectP.SWEDA_GravarLeituraParametros(ArquivoSaida : String; Opcoes : Word = 0) : SmallInt;
begin
   Result := SWEDA_GravarLeituraParametros(PChar (ArquivoSaida), Opcoes);
end;


function TConnectP.SWEDA_GravarFitaDetalhe (ArquivoSaida : PChar; SelecaoInicial : PChar; SelecaoFinal : PChar; Opcoes : Word = 0) : SmallInt;
begin
   Result := __SWEDA_GravarFitaDetalhe (ArquivoSaida, SelecaoInicial, SelecaoFinal, Opcoes);
end;


function TConnectP.SWEDA_GravarFitaDetalhe (ArquivoSaida : String; SelecaoInicial : String; SelecaoFinal : String; Opcoes : Word = 0) : SmallInt;
begin
   Result := SWEDA_GravarFitaDetalhe (PChar (ArquivoSaida), PChar (SelecaoInicial), PChar (SelecaoFinal), Opcoes);
end;


function TConnectP.SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Completa : Boolean = true; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;
begin
   Result := __SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial, SelecaoFinal, Completa, Opcoes, Buffer, BufferSize);
end;


function TConnectP.SWEDA_CapturarLeituraMemoriaFiscal (SelecaoInicial : String; SelecaoFinal : String = ''; Completa : Boolean = true; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;
begin
   Result := SWEDA_CapturarLeituraMemoriaFiscal (PChar (SelecaoInicial), PChar (SelecaoFinal), Completa, Opcoes, Buffer, BufferSize);
end;


function TConnectP.SWEDA_CapturarFitaDetalhe (SelecaoInicial : PChar; SelecaoFinal : PChar = nil; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;
begin
   Result := __SWEDA_CapturarFitaDetalhe (SelecaoInicial, SelecaoFinal, Opcoes, Buffer, BufferSize);
end;


function TConnectP.SWEDA_CapturarFitaDetalhe (SelecaoInicial : String; SelecaoFinal : String = ''; Opcoes : Word = 0; Buffer : Pointer = nil; BufferSize : Integer = 0) : SmallInt;
begin
   Result := SWEDA_CapturarFitaDetalhe (PChar (SelecaoInicial), PChar (SelecaoFinal), Opcoes, Buffer, BufferSize);
end;


function TConnectP.SWEDA_ObterRegistroRZ (Buffer : Pointer; Size : Smallint; ReducaoInicial : PChar = nil; ReducaoFinal : PChar = nil; Formato : SmallInt = 1) : SmallInt;
begin
   Result := __SWEDA_ObterRegistroRZ (Buffer, Size, ReducaoInicial, ReducaoFinal, Formato);
end;


function TConnectP.SWEDA_ObterRegistroRZ (Buffer : Pointer; Size : Smallint; ReducaoInicial : AnsiString; ReducaoFinal : AnsiString; Formato : SmallInt = 1) : SmallInt;
begin
   Result := SWEDA_ObterRegistroRZ (Buffer, Size, PChar (ReducaoInicial), PChar (ReducaoFinal), Formato);
end;


function TConnectP.SWEDA_ExecutarComandoFiscal (Comando : PChar) : SmallInt; 
begin
   Result := __SWEDA_ExecutarComandoFiscal (Comando);
end;


function TConnectP.SWEDA_ExecutarComandoFiscal (Comando : String) : SmallInt;
begin
   Result := SWEDA_ExecutarComandoFiscal (PChar (Comando));
end;


function TConnectP.SWEDA_ObterStatusECF (Selecao : PChar) : SmallInt; 
begin
   Result := __SWEDA_ObterStatusECF (Selecao);
end;


function TConnectP.SWEDA_ObterStatusECF (Selecao : String) : SmallInt;
begin
   Result := SWEDA_ObterStatusECF (PChar (Selecao));
end;


function TConnectP.SWEDA_ProcurarMeioPagamento (Denominacao : PChar) : SmallInt; 
begin
   Result := __SWEDA_ProcurarMeioPagamento (Denominacao);
end;


function TConnectP.SWEDA_ProcurarMeioPagamento (Denominacao : AnsiString) : SmallInt;
begin
   Result := SWEDA_ProcurarMeioPagamento (PChar (Denominacao));
end;


function TConnectP.SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo : PChar; LogotipoAutenticacao : Pointer = nil; Extensao : Word = SizeOf (TLogotipoAutenticacao)) : Boolean;
begin
   Result := __SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo, LogotipoAutenticacao, Extensao);
end;


function TConnectP.SWEDA_AbrirArquivoLogotipoAutenticacao (Arquivo : String; LogotipoAutenticacao : Pointer = nil; Extensao : Word = SizeOf (TLogotipoAutenticacao)) : Boolean;
begin
   Result := SWEDA_AbrirArquivoLogotipoAutenticacao (PChar (Arquivo), LogotipoAutenticacao, Extensao);
end;


function TConnectP.SWEDA_AbrirArquivoLogotipoUsuario (Arquivo : PChar; LogotipoUsuario : Pointer = nil; Extensao : Word = SizeOf (TLogotipoUsuario)) : Boolean;
begin
   Result := __SWEDA_AbrirArquivoLogotipoUsuario (Arquivo, LogotipoUsuario, Extensao);  
end;


function TConnectP.SWEDA_AbrirArquivoLogotipoUsuario (Arquivo : String; LogotipoUsuario : Pointer = nil; Extensao : Word = SizeOf (TLogotipoUsuario)) : Boolean;
begin
   Result := SWEDA_AbrirArquivoLogotipoUsuario (PChar (Arquivo), LogotipoUsuario, Extensao);
end;



end.



