
#ifndef SWEDA_CONNECTP_H
#define SWEDA_CONNECTP_H
//---------------------------------------------------------------------------

#include "swmfd.h"

#pragma pack (push, 1)


// Opções de controle/janela
#define opMostrarJanela              0
#define opOcultarJanela              (1 << 11)
#define opSegundoPlano               (1 << 12)
#define opMaximizarJanela            0
#define opMinimizarJanela            (1 << 13)
#define opSemOpcaoCancelamento       (1 << 14)
#define opConfirmarInterrupcao       (1 << 15)

// Opções específicas das funções de captura
#define opSomenteText                  0            // Default
#define opWindowsCodePage              0            // Default
#define opRichTextFormat               (1 << 0)
#define opCodePage860                  (1 << 1)
#define opCapturar                     (1 << 2)
#define opGravar                      ((1 << 3) | opCapturar)
#define opAnexar                       (1 << 4)

// Opções da função de preenchimento de cheque
#define opChancela                     (1 << 0)
#define opCruzamento                   (1 << 1)
#define opOrdemVersoFrente             (1 << 2)

// Opções da função de reconhecimento de caracteres magnéticos
#define opLeituraPreenchimento         (1 << 0)

// Opções da função de programação do ECF
#define opRedefinirParametrosECF       (1 << 0)
#define opConfigurarInterface          (1 << 1)
#define opEmitirListagemParametros     (1 << 2)
#define opConexao                      (1 << 3)


#define PONTEIRO_NULO         -300


struct TItem
{  short int Numero;
   char Codigo[21],
        Quantidade[11],
        Acrescimo[22],
        Desconto[22],
        Total[22];
   bool Cancelado;
};

struct TIFSCodigo
{  short int Codigo;
   char *Descricao;
   //__fastcall TIFSCodigo();
   operator short int& () { return Codigo; }
};


struct TIFSEstado
{  public:
      bool ZAtrasada,
           SemMovimento,
           GavetaAberta,
           PoucoPapel,
           FimPapel,
           ImpressoraEmErro,
           ChequeInserido,
           PreenchimentoChequePendente,
           MICRPendente;
      short int FaseCupom;
      bool JP1,
           MensagemImpressora,
           ChequePronto;

   protected:
      char Reserva[20];
};


struct TLogotipoAutenticacao
{  char Arquivo[512];
   char Texto[201];
};

struct TLogotipoUsuario
{  char Arquivo[512];
   struct TImagem
   {  unsigned char Bitmap[192][30];
      short int Largura,
                Altura;
      unsigned short int CS;
   } Imagem;
};


// TTEF
struct TCCD
{  char Valor[22];
   struct TMeio
   {  short int Indice;
      char *Denominacao;
      operator short int() { return Indice; }
      operator char*() { return Denominacao; }
   } MP;

   short int Parcelas;
   short int Parcela;
   char CDC[7];
   short int Via;
   bool Reimpresso;
   short int Estado;

   struct TDocumentoVinculado
   {  short int Tipo;
      char COO[7];
      operator short int () { return Tipo; }
   } Vinculado;

   void AbrirComprovante(short int = 1);
   void Estornar();
   void Reimprimir();
};

struct TTEF
{  TCCD NaoEmitido;
   TCCD NaoEstornado;
   TCCD Emitido;
   TCCD CCD[16];
   short int Transacoes;
   short int Emitidos;
   short int NaoEmitidos;
   short int Estornados;
   TCCD operator[] (int);
};


// TCheque
struct TIFSLeiauteCheque
{  struct TCoordenada
   {  short int X, Y;
   };

   public:
      short int Codigo;
      TCoordenada Valor,
                 Extenso[2],
                 Favorecido,
                 Dia;
      short int ColunaAno;
      TCoordenada Rodape;
      short int Largura;
      short int DigitosAno;
      char Banco[26];

      bool Origem;
};

// TContadores

struct TContadores
{  char CRO[7],
        CRZ[7],
        GNF[7],
        GRG[7],
        CCF[7],
        CFD[7],
        COO[7],
        CDC[7],
        NCN[7],
        NFC[7],
        CFC[7],
        CON[31][7],
        CER[31][7];
};


// TTotalizadores

struct TTotalizadores
{  char GT[28],
        VB[22],
        VLS[22],
        VBS[22],
        VLT[22],
        VBT[22],

        T[16][22],
        AT[22],
        DT[22],
        CT[22],
        F[3][22],
        N[3][22],
        I[3][22],

        S[16][22],
        AS[22],
        DS[22],
        CS[22],
        FS[3][22],
        NS[3][22],
        IS[3][22],

        VLNF[22],
        VBNF[22],
        DNF[22],
        ANF[22],
        CNF[22],
        ONF[31][22],
        MP[21][22],
        Troco[22];
};

struct TFirmware
{  char Versao[9];
   char Data[11],
        Horario[10];
};

struct TRelogio
{  char Data[11],
        Horario[10];
   bool Verao;
   TIFSCodigo Defeito;
};


struct TImpressora
{  char Marca[13],
        Modelo[11],
        Tipo[11];
   long Velocidade;
   short int DensidadeX,
             DensidadeY;
   TIFSCodigo Defeito;
   short int AreaImpressao;

   bool ImprimeCodigoBarras,
        ImprimeUPCA,
        ImprimeUPCE,
        ImprimeEAN13,
        ImprimeEAN8,
        ImprimeCODE39,
        ImprimeITF,
        ImprimeCODEBAR,
        ImprimePDF417;

   bool ReconheceCaracterMagnetico,
        ReconheceCMC7,
        ReconheceE13B;

   bool Guilhotina,
        PreencheCheques,
        EndossaCheques,
        AutenticaDocumentos,
        ImprimeLogotipoUsuario;

   struct TFonte
   {  short int Altura,
                Largura;
   } Fonte[8], FontePadrao;
};


struct TCodificacaoGT
{  char Caracteres[11],
        Data[11],
        Horario[10];
   operator char* () { return Caracteres; }
};


struct TIdentificacaoUsuario
{  char CNPJ[21],
        IE[21],
        IM[21],
        SimboloMoeda[5];
   bool Centavos;
};


struct TUsuario : public TIdentificacaoUsuario
{  short int Numero;

   struct TMFD
   {  char NumeroSerial[21];
   } MFD;

   char GT[28],
        CRO[7];

   struct TGravacao
   {  char Data[11],
           Horario[10];
   } Gravacao;
};


struct TCliche
{  char RazaoSocial[71];
   char NomeFantasia[71];
   char Endereco[281];
};


struct TEquipamento
{  char Marca[21],
        Modelo[21],
        Tipo[8],
        NumeroSerie[22];
   TFirmware SoftwareBasico;
   TIFSCodigo Defeito;
};


struct TConguracaoIF
{  short int CortadorAutomatico;      // 1=ativa 2=inativa 3=não instalada
   struct TCOM1
   {  long Velocidade;                // 1=9600 2=19200 3=38400 4=57600 5=115200
      short int ControleFluxo;        // 1=DTR/DSR 2=XOn/XOff
   } COM1;
   short int ProtocoloPadrao;         // 1=STX, 2=ESC.
};


struct TMemoriaFiscal
{  char Versao[4],
        NumeroSerial[22],
        Berco,
        GTi[28],
        CROi[7],
        CRZi[7],
        Modelo[21];

   struct TInicializacao
   {  char Data[11],
           Horario[10];
   } Inicializacao;

   struct TInstalacaoMFD
   {  struct TItem
      {  short int Usuario;
         char NumeroSerial[22],
              Data[11],
              Horario[10];
      };

      short int Itens;
      TItem Item[10];
      TItem & operator[] (int Indice)
      {  return Item[Indice];
      }
   } MFD;

   struct TInstalacoesFirmware
   {  short int Itens;
      TFirmware Item[10];
   } SoftwareBasico;

   struct TCodificacoesGT
   {  short int Itens;
      TCodificacaoGT Item[12];
   } CodificacaoGT;

   struct TUsuarios
   {  short int Itens;
      TUsuario Item[12];
   } Usuario;

   TIFSCodigo Defeito;
};


struct TVenda
{  short int Documento,
             Fase;
   char COO[7],
        VendaBruta[22],
        Total[22],
        NaoRecebido[22],
        Soma[22],
        Troco[22];

   struct TUltimoItem
   {  short int Numero;
      char Codigo[21],
           Quantidade[11],
           Total[22];
   } UltimoItem;

   struct TUltimoAcrescimo
   {  short int Item;
      char Valor[22];
   } UltimoAcrescimo;

   typedef TUltimoAcrescimo TUltimoDesconto;
   TUltimoDesconto UltimoDesconto;

   struct TUltimoCancelamento
   {  short int Item;
   } UltimoCancelamento;

   struct TUltimoRecebimento
   {  short int Classificacao;
      short int Indice;
      char Valor[22];
      char *Meio;
   } UltimoRecebimento;

   char AcrescimoSubtotal[22],
        DescontoSubtotal[22],
        Acrescimos[22],
        Descontos[22],
        Cancelamentos[22];

   struct TAutenticacao
   {  char Valor[22],
           Percentual[5];
      short int Numero,
                Origem,
                Operacao;
   } Autenticacao;


   struct TPagamentos
   {  char Total[22];
      char *Denominacao;
   } MP[21];

   short int Itens;
   TItem Item[500];
};

struct TMFD
{  public:
      char Versao[4],
           NumeroSerial[22],
           Data[11],
           Horario[10];

      struct TECF
      { char Modelo[21],
             NumeroSerie[22];
      } ECF;

      char CNPJ[21],
           IE[21],
           IM[21];

      struct TInstalacao
      {  char Data[11],
              Horario[10];
      } Instalacao;

      long Capacidade;
      long Consumo;
      TIFSCodigo Defeito;
};


struct TArquivoINI
{  private:
      char NSC[50];
   public:
      char Terminal[512];
      bool ArquivoOk;
      char Log[302];
      struct TComunicacao
      {  short int Porta;
         long Velocidade;
      } Comunicacao;
      char Caixa[11];
      char NumeroSerie[21];
      char ArquivoConfiguracao[512];
      char DiretorioSweda[260];
      char NSMFD[21];
      char Modelo[21];
};


// Parametrização

struct TIndicadores
{  char Operador [50];
};


struct TCheque
{  struct TLeiautes
   {  short int Itens;
      TIFSLeiauteCheque Item[100];
   };
   char Favorecido[81];
   char Municipio[51];
   TLeiautes Leiaute;
};


struct TListaMP
{  struct TMeio
   {  char Classificacao;
      char Denominacao[21];
   };
   short int Itens;
   TMeio Item[21];
};


struct TListaRG
{  struct TTitulo
   {  char Titulo[26];
   };
   short int Itens;
   TTitulo Item[31];
};


struct TListaONF
{  struct TOperacaoNaoFiscal
   {  char Sinal,
           Denominacao[21];
   };

   short int Itens;
   TOperacaoNaoFiscal Item[31];
};

struct TListaAliquotas
{  short int Itens;
   char Item[40][8];
};

struct TParametros
{  char CNPJ[21],
        IE[21],
        IM[21],
        SimboloMoeda[5];
   bool Centavos;

   TCliche Cliche;
   TListaAliquotas T, S;
   TListaMP MP;
   TListaONF ONF;
   TListaRG RG;

   short int nF,
             nI,
             nN,
             nFS,
             nIS,
             nNS;

   char Loja[10],
        Caixa[10];
   bool CasaDecimalAdicional,
        DescontoISSQNHabilitado;
   short int CasasDecimaisQuantidade;

   char Moeda[2][26];  // Singular/Plural
   TLogotipoUsuario LogotipoUsuario;
   TLogotipoAutenticacao LogotipoAutenticacao;
   TCheque Cheque;
   ::TDadosEstabelecimento Estabelecimento;

   char LegendaCNPJ[11];
   char LegendaIE[11];
   char LegendaIM[11];
   char CodificadoresGT[11];
   char RazaoSocial[71];
   char NomeFantasia[71];
   char Endereco[281];
};


struct TComandoFiscal
{  short int Numero;
   char *Proposito;
   char Sintaxe[1201];
   char *Argumentos;
   char Retorno[2001];
   char *Adicional;
};

struct TOperacao
{  TComandoFiscal Comando;

   short int ID;
   char *Descricao;
   long Sequencial;
   bool Indeferida;
   bool ComandoTransmitido;
   bool ErroInterno;
   TIFSCodigo Erro, Documento;
   short int Modo;
   TIFSEstado Estado;
};


struct TIFSMensagem : public TIFSCodigo
{  char Tipo;
   char *Sulfixo;
   char *Dados;
   char Mensagem[2000];
};

struct TMICR
{  short int Fonte;
   short int Opcoes;
   long Timeout;
   char Resultado[120];
   TIFSCodigo Erro;
};

struct TInfoRZMF
{
// Dados de identificação do equipamento...
   char Marca[21],
        Modelo[21],
        Tipo[8],
        FAB[22],
        ECF[4],
        MFD[21],

// Dados de identificação do usuário...
        CNPJ[21],
        IE[21],
        IM[21],
        Moeda[5];                                        // Símbolo da moeda
   bool Centavos;                                        // Centavos habilitado?
   short int SequencialUsuario;

// Dados da redução inicial...
   char CRZ[5],
        Data[11],
        Horario[10],
        COO[7],
        Dia[11],
        COOi[7],
        CRO[5];

// Dados da redução final...
   struct TInfoReducaoFinal
   {  char CRZ[5],
           Data[11],
           Horario[10],
           COO[7],
           Dia[11],
           COOi[7],
           CRO[5];
   } RZf;                                    // Dados da última redução no período selecionado

// Totais de ICMS e ISSQN
   char VLICMS[28],                                      // Venda Líquida de ICMS
        VBICMS[28],                                      // Venda Bruta de ICMS
        VLISSQN[28],                                     // Venda Líquida de ISSQN
        VBISSQN[28];                                     // Venda Bruta de ISSQN

   struct TTotalizador
   {  char Legenda[8],
           ValorAcumulado[28];
   };

   TTotalizador GT,                                      // Totalizador Geral
                DT, AT, CT, F [3], I [3], N [3], T[20],  // ICMS
                DS, AS, CS, FS[3], IS[3], NS[3], S[20],  // ISSQN
                VB,                                      // VB
                ON,                                      // ON
                Outros[10];                              // Outros, reservado para futuras implementações

   TTotalizador *Totalizador[77];                        // Não classificado
   short int Totalizadores;
};


struct TECFSweda
{  TIFSEstado Estado;
   TIFSMensagem Mensagem;
   TIFSCodigo Tarefa, Documento;
   short int Modo;
   char Controle;
   bool Operacional;
   short int ConfiguracaoECF;
   short int Progresso;

   struct
   {  char Data[11],
           Horario[10];
   }  UltimaReducao,
      Movimento,
      UltimoReinicio,
      UltimoDocumento;

   TMICR MICR;
   char DipSwitch[16];
   char IDAplicativo[200];
   TIndicadores Indicadores;

   short int MPProgramados;
   short int CapacidadeMP;
   short int ONFsProgramadas;
   short int CapacidadeONFs;
   short int RGsProgramados;
   short int CapacidadeRGs;
   short int AliquotasICMSProgramadas;
   short int CapacidadeAliquotasICMS;
   short int AliquotasISSQNProgramadas;
   short int CapacidadeAliquotasISSQN;
   bool SemUsuario;
   bool SemCliche;
   bool SemCodificacaoGT;
   bool SemCaixa;
   bool SemParametrosOperacionais;
   char Sintaxe;
   TArquivoINI INI;
   char Terminal[512];
   char ArquivoInicializacao[512];
   char ArquivoConfiguracao[512];
   bool ArquivoCFGPadrao;

   TEquipamento ECF;
   TConguracaoIF Configuracao;
   TMemoriaFiscal MF;
   TMFD MFD;
   TRelogio Relogio;
   TVenda Venda;
   TTEF TEF;
   TImpressora Impressora;
   TContadores Contadores;
   TTotalizadores Totalizadores;
   TParametros Parametros;
   TOperacao Operacao;
};


typedef void (__stdcall *TEventoMensagemC) (struct TECFSweda*, char*, short int);

#ifndef DLL_IMPORT
#define DLL_IMPORT __declspec(dllimport)
#endif

extern "C"
{
   DLL_IMPORT short int __stdcall SWEDA_VersaoInterface();
   DLL_IMPORT bool __stdcall SWEDA_CriarInterface (TECFSweda* = 0, long = 0, TEventoMensagemC = 0);
   DLL_IMPORT bool __stdcall SWEDA_ConectarECF(short int Opcao = (1 | 4));

   DLL_IMPORT bool __stdcall SWEDA_LerArquivoConfiguracao(TParametros*, short int = sizeof (TParametros), char* = "", short int = 0);
   DLL_IMPORT bool __stdcall SWEDA_GravarArquivoConfiguracao(TParametros*, char * = 0);
   DLL_IMPORT bool __stdcall SWEDA_CarregarArquivoConfiguracao(char*, short int);
   DLL_IMPORT bool __stdcall SWEDA_AtualizarArquivoConfiguracao();
   DLL_IMPORT bool __stdcall SWEDA_ProgramarParametrosECF (TParametros*, short int);

   DLL_IMPORT short int __stdcall SWEDA_InserirAliquota (char*);
   DLL_IMPORT short int __stdcall SWEDA_InserirAliquotaICMS (char*);
   DLL_IMPORT short int __stdcall SWEDA_InserirAliquotaISSQN (char*);
   DLL_IMPORT short int __stdcall SWEDA_InserirMeioPagamento (char*, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_InserirRelatorioGerencial (char*);
   DLL_IMPORT short int __stdcall SWEDA_InserirONF (char*, short int = '+');
   DLL_IMPORT short int __stdcall SWEDA_ExecutarComandoFiscal (char*);
   DLL_IMPORT bool      __stdcall SWEDA_ECFLigado();
   DLL_IMPORT short int __stdcall SWEDA_AtualizarDataHorario();
   DLL_IMPORT short int __stdcall SWEDA_AbrirCupomFiscal();
   DLL_IMPORT short int __stdcall SWEDA_RegistrarItem (char*, char*, char*, char*, char*, char*);
   DLL_IMPORT short int __stdcall SWEDA_AplicarAcrescimoSobreItem (char*, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_AplicarDescontoSobreItem (char*, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_CancelarItem (short int);
   DLL_IMPORT short int __stdcall SWEDA_ProcurarItem (char*, char* = "");
   DLL_IMPORT short int __stdcall SWEDA_RegistrarPagamento (short int, char* = 0, char* = "");
   DLL_IMPORT short int __stdcall SWEDA_FecharDocumento(char* = "", short int = 2);
   DLL_IMPORT short int __stdcall SWEDA_CancelarDocumento();
   DLL_IMPORT short int __stdcall SWEDA_ImprimirCodigoBarras (short int, char*, short int, short int, short int, short int, short int, short int);
   DLL_IMPORT short int __stdcall SWEDA_AbrirGaveta();
   DLL_IMPORT short int __stdcall SWEDA_RegistrarConsumidor(char*, char* = "", char* = "", bool = false);
   DLL_IMPORT short int __stdcall SWEDA_EmitirEstornoPagamento (short int, char*, short int, char*);
   DLL_IMPORT short int __stdcall SWEDA_PreencherCheque (char*, char*, char* = "", char* = "", char* = "", char* = "", char* = "", char* = "", char* = "", short int = 0, long = 0);
   DLL_IMPORT short int __stdcall SWEDA_EmitirLeituraX();
   DLL_IMPORT short int __stdcall SWEDA_CapturarLeituraX(short int = 0, void* = 0, long = 0);
   DLL_IMPORT short int __stdcall SWEDA_GravarLeituraX(char*, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_EmitirReducaoZ(char* = 0, char* = 0, short int = -1);
   DLL_IMPORT void __stdcall SWEDA_CancelarEmissaoLMF();
   DLL_IMPORT short int __stdcall SWEDA_GravarLeituraMemoriaFiscal (char*, char* = "0000", char* = "9999", bool = true, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_EmitirLeituraMemoriaFiscal (char* = "0000", char* = "9999", bool = true);
   DLL_IMPORT short int __stdcall SWEDA_CapturarLeituraMemoriaFiscal (char* = "0000", char* = "9999", bool = true, short int = 0, void* = 0, long = 0);
   DLL_IMPORT short int __stdcall SWEDA_EmitirLeituraParametros();
   DLL_IMPORT short int __stdcall SWEDA_CapturarLeituraParametros(short int = 0, void* = 0, long = 0);
   DLL_IMPORT short int __stdcall SWEDA_GravarLeituraParametros(char*, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_AbrirComprovanteNaoFiscal();
   DLL_IMPORT short int __stdcall SWEDA_RegistrarOperacaoNaoFiscal(char*, char*);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarCodificacaoGT(char*);
   DLL_IMPORT short int __stdcall SWEDA_AjustarRelogioTempoReal(char*, char*, short int = -1);
   DLL_IMPORT short int __stdcall SWEDA_ReconhecimentoCaracteresMagneticos (short int, short int, long = 10000, TMICR* = 0, short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_ImprimirTextoNaoFiscal (char*);
   DLL_IMPORT short int __stdcall SWEDA_ImprimirArquivoTexto (char*);
   DLL_IMPORT short int __stdcall SWEDA_EmitirCupomAdicional();
   DLL_IMPORT short int __stdcall SWEDA_ReimprimirDocumento();
   DLL_IMPORT short int __stdcall SWEDA_EmitirSegundaVia();
   DLL_IMPORT short int __stdcall SWEDA_ProgramarParametrosOperacionais(bool, bool, short int = 3);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarParametrosCabecalhoRodape (char*, char*, char* = "", char* = "", char* = "");
   DLL_IMPORT short int __stdcall SWEDA_ProgramarCliche(char*, char*, char*);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarAliquotas (TListaAliquotas*);
   DLL_IMPORT short int __stdcall SWEDA_RegistrarUsuario (char*, char*, char*, char*, bool, char* = "");
   DLL_IMPORT short int __stdcall SWEDA_ObterStatusECF (char*);
   DLL_IMPORT short int __stdcall SWEDA_HorarioVerao (bool);
   DLL_IMPORT short int __stdcall SWEDA_HabilitarHorarioVerao();
   DLL_IMPORT short int __stdcall SWEDA_DesabilitarHorarioVerao();
   DLL_IMPORT short int __stdcall SWEDA_ProgramarMeiosPagamento (TListaMP*);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarOperacoesNF (TListaONF*);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarLeiauteCheque (TIFSLeiauteCheque);
   DLL_IMPORT short int __stdcall SWEDA_ConectarAplicativo(char*);
   DLL_IMPORT short int __stdcall SWEDA_DesconectarAplicativo();
   DLL_IMPORT short int __stdcall SWEDA_ZerarLeiautesCheque (bool = true);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarRelatoriosGerenciais (TListaRG*);
   DLL_IMPORT short int __stdcall SWEDA_AbrirRelatorioGerencial (char*);
   DLL_IMPORT short int __stdcall SWEDA_ImprimirFitaDetalhe (char* = "000000", char* = "999999");
   DLL_IMPORT short int __stdcall SWEDA_CapturarFitaDetalhe (char* = "000000", char* = "999999", short int = 0, void* = 0, long = 0);
   DLL_IMPORT short int __stdcall SWEDA_GravarFitaDetalhe (char*, char* = "000000", char* = "999999", short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_AvancarPapelBobina();
   DLL_IMPORT short int __stdcall SWEDA_CancelarPreenchimentoCheque();
   DLL_IMPORT short int __stdcall SWEDA_CancelarMICR();
   DLL_IMPORT short int __stdcall SWEDA_AbrirCCD (short int, char*, short int = 1);
   DLL_IMPORT short int __stdcall SWEDA_AbrirReimpressaoCCD();
   DLL_IMPORT short int __stdcall SWEDA_AbrirCCDEstorno(char* = "");
   DLL_IMPORT short int __stdcall SWEDA_AbrirReimpressaoCCDEstorno();
   DLL_IMPORT short int __stdcall SWEDA_AplicarAcrescimoSubtotal (char*);
   DLL_IMPORT short int __stdcall SWEDA_AplicarDescontoSubtotal(char*);
   DLL_IMPORT short int __stdcall SWEDA_IdentificarOperadorCaixa(char*);
   DLL_IMPORT short int __stdcall SWEDA_ProgramarTotalizadoresNaoTributados(short int, short int, short int, short int, short int, short int);
   DLL_IMPORT short int __stdcall SWEDA_AcionarGuilhotina(short int = 0);
   DLL_IMPORT short int __stdcall SWEDA_TotalizarDocumento();
   DLL_IMPORT short int __stdcall SWEDA_ObterRegistroRZ (TInfoRZMF*, short int, char *szReducaoInicial = "9999", char *szReducaoFinal = "", short int = 1);
   DLL_IMPORT short int __stdcall SWEDA_AlterarVelocidadeComunicacaoECF(long = 0);

   DLL_IMPORT long __stdcall SWEDA_ObterConsumoMFD();
   DLL_IMPORT long __stdcall SWEDA_ObterPercentualConsumoMFD();

   // Funções
   DLL_IMPORT void __stdcall SWEDA_InterromperCaptura();

   DLL_IMPORT bool __stdcall SWEDA_EventosECF (TEventoMensagemC);

   DLL_IMPORT short int __stdcall SWEDA_Autenticar(char*, short int = 0, TLogotipoAutenticacao* = 0, long = 10000);
   DLL_IMPORT bool __stdcall SWEDA_AbrirArquivoLogotipoAutenticacao (char*, TLogotipoAutenticacao*, short int);
   DLL_IMPORT bool __stdcall SWEDA_AbrirArquivoLogotipoUsuario (char *, TLogotipoUsuario*, short int);
   DLL_IMPORT short int __stdcall SWEDA_ImprimirLogotipoUsuario(TLogotipoUsuario*);
   DLL_IMPORT short int __stdcall SWEDA_GravarLogotipoUsuario();
   DLL_IMPORT short int __stdcall SWEDA_ExcluirLogotipoUsuario();
   DLL_IMPORT short int __stdcall SWEDA_ProcurarMeioPagamento (char*);
   DLL_IMPORT short int __stdcall SWEDA_DetectarECF (short int Opcoes, short int *PortaDetectada, long *VelocidadeDetectada);
};


#ifdef __cplusplus

// Funções sobrecarregadas


short int __fastcall SWEDA_FecharDocumento(short int Opcoes)
{  return SWEDA_FecharDocumento("", Opcoes);
}

short int __fastcall SWEDA_ProgramarCliche(TCliche *Cliche)
{  return SWEDA_ProgramarCliche(Cliche->RazaoSocial, Cliche->NomeFantasia, Cliche->Endereco);
}
   
short int __fastcall SWEDA_RegistrarPagamento (char *Denominacao, char *Valor = 0, char *InformacaoAdicional = "")
{  return SWEDA_RegistrarPagamento (SWEDA_ProcurarMeioPagamento (Denominacao), Valor, InformacaoAdicional);
}

short int __fastcall SWEDA_AbrirCCD (char *DenominacaoMeio, char *Total, short int Parcelas)
{  return SWEDA_AbrirCCD (SWEDA_ProcurarMeioPagamento (DenominacaoMeio), Total, Parcelas);
}

short int __stdcall SWEDA_AlterarVelocidadeComunicacaoECF(char *szVelocidade)
{  long BaudRate;
   BaudRate = 0;

   while (*szVelocidade >= '0' && *szVelocidade <= '9')
      BaudRate = (BaudRate*10) + (*(szVelocidade++) - '0');

   return SWEDA_AlterarVelocidadeComunicacaoECF(BaudRate);
}

// Funções sobrecarregadas, exclusivas do Borland C++ Builder (conversão do tipo AnsiString)

#if __BORLANDC__ >= 0x500

short int __stdcall SWEDA_ProcurarMeioPagamento (AnsiString Denominacao)
{  return SWEDA_ProcurarMeioPagamento (Denominacao.c_str());
}

short int __fastcall SWEDA_ConectarAplicativo (AnsiString IDAplicativo)
{  return SWEDA_ConectarAplicativo (IDAplicativo.c_str());
}

short int __fastcall SWEDA_IdentificarOperadorCaixa(AnsiString Nome)
{  return SWEDA_IdentificarOperadorCaixa (Nome.c_str());
}

short int __fastcall SWEDA_RegistrarItem (AnsiString Quantidade, AnsiString Codigo, AnsiString ValorUnitario, AnsiString UnidadeMedida, AnsiString SituacaoTributaria, AnsiString Descricao)
{  return SWEDA_RegistrarItem (Quantidade.c_str(), Codigo.c_str(), ValorUnitario.c_str(), UnidadeMedida.c_str(), SituacaoTributaria.c_str(), Descricao.c_str());
}

short int __fastcall SWEDA_RegistrarOperacaoNaoFiscal (AnsiString Operacao, AnsiString Valor)
{  return SWEDA_RegistrarOperacaoNaoFiscal (Operacao.c_str(), Valor.c_str());
}

short int __fastcall SWEDA_RegistrarConsumidor(AnsiString CNPJ, AnsiString Nome, AnsiString Endereco, bool Rodape)
{  return SWEDA_RegistrarConsumidor (CNPJ.c_str(), Nome.c_str(), Endereco.c_str(), Rodape);
}

short int __fastcall SWEDA_AplicarAcrescimoSobreItem (AnsiString Valor, short int Item)
{  return SWEDA_AplicarAcrescimoSobreItem (Valor.c_str(), Item);
}

short int __fastcall SWEDA_AplicarDescontoSobreItem (AnsiString Valor, short int Item)
{  return SWEDA_AplicarDescontoSobreItem (Valor.c_str(), Item);
}

short int __fastcall SWEDA_ProcurarItem (AnsiString Codigo, AnsiString Quantidade)
{  return SWEDA_ProcurarItem (Codigo.c_str(), Quantidade.c_str());
}

short int __fastcall SWEDA_RegistrarPagamento (short int Indice, AnsiString Valor, AnsiString InformacaoAdicional = "")
{  return SWEDA_RegistrarPagamento (Indice, Valor.c_str(), InformacaoAdicional.c_str());
}

short int __fastcall SWEDA_RegistrarPagamento (AnsiString Denominacao, AnsiString Valor = "", AnsiString InformacaoAdicional = "")
{  return SWEDA_RegistrarPagamento (SWEDA_ProcurarMeioPagamento (Denominacao), Valor.c_str(), InformacaoAdicional.c_str());
}

short int __fastcall SWEDA_AplicarAcrescimoSubtotal (AnsiString Valor)
{  return SWEDA_AplicarAcrescimoSubtotal (Valor.c_str());
}

short int __fastcall SWEDA_AplicarDescontoSubtotal (AnsiString Valor)
{  return SWEDA_AplicarDescontoSubtotal (Valor.c_str());
}

short int __fastcall SWEDA_EmitirEstornoPagamento (short int MeioEstornado, AnsiString ValorEstornado, short int MeioEfetivado, AnsiString ValorEfetivado)
{  return SWEDA_EmitirEstornoPagamento (MeioEstornado, ValorEstornado.c_str(), MeioEfetivado, ValorEfetivado.c_str());
}

short int __fastcall SWEDA_EmitirEstornoPagamento (AnsiString DenominacaoMeioEstornado, AnsiString ValorEstornado, AnsiString DenominacaoMeioEfetivado, AnsiString ValorEfetivado)
{  return SWEDA_EmitirEstornoPagamento (SWEDA_ProcurarMeioPagamento(DenominacaoMeioEstornado), ValorEstornado.c_str(), SWEDA_ProcurarMeioPagamento (DenominacaoMeioEfetivado), ValorEfetivado.c_str());
}

short int __fastcall SWEDA_EmitirEstornoPagamento (char *DenominacaoMeioEstornado, char * ValorEstornado, char *DenominacaoMeioEfetivado, char *ValorEfetivado)
{  return SWEDA_EmitirEstornoPagamento (SWEDA_ProcurarMeioPagamento(DenominacaoMeioEstornado), ValorEstornado, SWEDA_ProcurarMeioPagamento (DenominacaoMeioEfetivado), ValorEfetivado);
}


short int __fastcall SWEDA_AbrirCCD (short int Meio, AnsiString Total, short int Parcelas)
{  return SWEDA_AbrirCCD (Meio, Total.c_str(), Parcelas);
}

short int __fastcall SWEDA_AbrirCCD (AnsiString DenominacaoMeio, AnsiString Total, short int Parcelas)
{  return SWEDA_AbrirCCD (SWEDA_ProcurarMeioPagamento (DenominacaoMeio), Total.c_str(), Parcelas);
}

short int __fastcall SWEDA_AbrirCCDEstorno(AnsiString CDC)
{  return SWEDA_AbrirCCDEstorno (CDC.c_str());
}

short int __fastcall SWEDA_AbrirRelatorioGerencial (AnsiString Titulo)
{  return SWEDA_AbrirRelatorioGerencial (Titulo.c_str());
}

short int __fastcall SWEDA_ImprimirCodigoBarras(short int Tipo, AnsiString Codigo, short int Alinhamento = 1, short int Altura = 0, short int Magnitude = 0, short int PosicaoHRI = 2, short int FonteHRI = 0, short int MargemEsquerda = 0)
{  return SWEDA_ImprimirCodigoBarras(Tipo, Codigo.c_str(), Alinhamento, Altura, Magnitude, PosicaoHRI, FonteHRI, MargemEsquerda);
}

short int __fastcall SWEDA_ImprimirTextoNaoFiscal (AnsiString Texto)
{  return SWEDA_ImprimirTextoNaoFiscal (Texto.c_str());
}

short int __fastcall SWEDA_ImprimirArquivoTexto (AnsiString NomeArquivo)
{  return SWEDA_ImprimirArquivoTexto (NomeArquivo.c_str());
}

short int __fastcall SWEDA_FecharDocumento(AnsiString InformacaoAdicional, short int Opcoes)
{  return SWEDA_FecharDocumento(InformacaoAdicional.c_str(), Opcoes);
}

short int __fastcall SWEDA_EmitirLeituraMemoriaFiscal (AnsiString Inicio, AnsiString  Fim, bool Completa)
{  return SWEDA_EmitirLeituraMemoriaFiscal (Inicio.c_str(), Fim.c_str(), Completa);
}

short int __fastcall SWEDA_ImprimirFitaDetalhe (AnsiString Inicio, AnsiString Fim)
{  return SWEDA_ImprimirFitaDetalhe (Inicio.c_str(), Fim.c_str());
}

short int __fastcall SWEDA_EmitirReducaoZ(AnsiString Data, AnsiString Horario, short int Verao)
{  return SWEDA_EmitirReducaoZ(Data.c_str(), Horario.c_str(), Verao);
}

short int __fastcall SWEDA_AjustarRelogioTempoReal(AnsiString Data, AnsiString Horario, short int Verao)
{  return SWEDA_AjustarRelogioTempoReal(Data.c_str(), Horario.c_str(), Verao);
}

short int __fastcall SWEDA_PreencherCheque (AnsiString Banco, AnsiString Valor, AnsiString Favorecido, AnsiString Municipio, AnsiString Data, AnsiString MoedaSingular, AnsiString MoedaPlural, AnsiString Rodape, AnsiString Verso, short int Opcoes, long Timeout)
{  return SWEDA_PreencherCheque (Banco.c_str(), Valor.c_str(), Favorecido.c_str(), Municipio.c_str(), Data.c_str(), MoedaSingular.c_str(), MoedaPlural.c_str(), Rodape.c_str(), Verso.c_str(), Opcoes, Timeout);
}

short int __fastcall SWEDA_Autenticar (String Texto, short int Opcoes = 0, ::TLogotipoAutenticacao *Logotipo = 0, long TempoEspera = 10000L)
{  return SWEDA_Autenticar(Texto.c_str(), Opcoes, Logotipo, TempoEspera);
}

bool __stdcall SWEDA_GravarArquivoConfiguracao(TParametros *Origem, AnsiString NomeArquivo)
{  return SWEDA_GravarArquivoConfiguracao(Origem, NomeArquivo.c_str());
}

bool __stdcall SWEDA_LerArquivoConfiguracao(TParametros *Destino, short int Extensao, AnsiString NomeArquivo)
{  char Buffer[1024];
   bool Resultado;

   if (NomeArquivo.Length())
      return SWEDA_LerArquivoConfiguracao(Destino, Extensao, NomeArquivo.c_str(), 0);

   *Buffer = 0;
   Resultado = SWEDA_LerArquivoConfiguracao(Destino, Extensao, Buffer, sizeof (Buffer));
   NomeArquivo = Buffer;
   return Resultado;
}

bool __stdcall SWEDA_CarregarArquivoConfiguracao (AnsiString NomeArquivo, short int Opcoes)
{  return SWEDA_CarregarArquivoConfiguracao (NomeArquivo.c_str(), Opcoes);
}

short int __fastcall SWEDA_ProgramarParametrosCabecalhoRodape (AnsiString Loja, AnsiString Caixa, AnsiString LegendaCNPJ, AnsiString LegendaIE, AnsiString LegendaIM)
{  return SWEDA_ProgramarParametrosCabecalhoRodape (Loja.c_str(), Caixa.c_str(), LegendaCNPJ.c_str(), LegendaIE.c_str(), LegendaIM.c_str());
}

short int __fastcall SWEDA_ProgramarCliche(AnsiString RazaoSocial, AnsiString NomeFantasia, AnsiString Endereco)
{  return SWEDA_ProgramarCliche(RazaoSocial.c_str(), NomeFantasia.c_str(), Endereco.c_str());
}

bool __fastcall SWEDA_InserirAliquota (AnsiString Aliquota, char Tipo)
{  return SWEDA_InserirAliquota (Aliquota.c_str(), Tipo);
}

bool __fastcall SWEDA_InserirRelatorioGerencial (AnsiString Titulo)
{  return SWEDA_InserirRelatorioGerencial (Titulo.c_str());
}

bool __fastcall SWEDA_InserirMeioPagamento (AnsiString Meio, short int Classificacao)
{  return SWEDA_InserirMeioPagamento (Meio.c_str(), Classificacao);
}

bool __fastcall SWEDA_InserirONF (AnsiString Denominacao, short int Sinal)
{  return SWEDA_InserirONF (Denominacao.c_str(), Sinal);
}

short int __fastcall SWEDA_GravarLeituraX (AnsiString Arquivo, short int Opcoes)
{  return SWEDA_GravarLeituraX(Arquivo.c_str(), Opcoes);
}

short int __fastcall SWEDA_GravarLeituraMemoriaFiscal (AnsiString Arquivo, AnsiString Inicio, AnsiString Fim, bool Completa, short int Opcoes)
{  return SWEDA_GravarLeituraMemoriaFiscal (Arquivo.c_str(), Inicio.c_str(), Fim.c_str(), Completa, Opcoes);
}

short int __fastcall SWEDA_GravarLeituraParametros(AnsiString Arquivo, short int Opcoes)
{  return SWEDA_GravarLeituraParametros(Arquivo.c_str(), Opcoes);
}

short int __fastcall SWEDA_GravarFitaDetalhe (AnsiString Arquivo, AnsiString Inicio, AnsiString Fim, short int Opcoes)
{  return SWEDA_GravarFitaDetalhe (Arquivo.c_str(), Inicio.c_str(), Fim.c_str(), Opcoes);
}

short int __fastcall SWEDA_CapturarLeituraMemoriaFiscal (AnsiString Inicio, AnsiString  Fim, bool Completa, short int Opcoes, void *Buffer, long BufferSize)
{  return SWEDA_CapturarLeituraMemoriaFiscal (Inicio.c_str(), Fim.c_str(), Completa, Opcoes, Buffer, BufferSize);
}

short int __fastcall SWEDA_CapturarFitaDetalhe (AnsiString Inicio, AnsiString Fim, short int Opcoes, void *Buffer, long BufferSize)
{  return SWEDA_CapturarFitaDetalhe (Inicio.c_str(), Fim.c_str(), Opcoes, Buffer, BufferSize);
}

short int __fastcall SWEDA_ExecutarComandoFiscal (AnsiString Comando)
{  return SWEDA_ExecutarComandoFiscal (Comando.c_str());
}

short int __fastcall SWEDA_ObterStatusECF (AnsiString Selecao)
{  return SWEDA_ObterStatusECF (Selecao.c_str());
}

bool __stdcall SWEDA_AbrirArquivoLogotipoAutenticacao (AnsiString szArquivoOrigem, ::TLogotipoAutenticacao *Logotipo, short int Extensao)
{  return SWEDA_AbrirArquivoLogotipoAutenticacao (szArquivoOrigem.c_str(), Logotipo, Extensao);
}

bool __stdcall SWEDA_AbrirArquivoLogotipoUsuario (AnsiString szArquivoOrigem, ::TLogotipoUsuario *Logotipo, short int Extensao)
{  return SWEDA_AbrirArquivoLogotipoUsuario (szArquivoOrigem.c_str(), Logotipo, Extensao);
}

short int __stdcall SWEDA_ObterRegistroRZ (TInfoRZMF *Buffer, short int Size, AnsiString ReducaoInicial, AnsiString ReducaoFinal, short int Formato)
{  return SWEDA_ObterRegistroRZ (Buffer, Size, ReducaoInicial.c_str(), ReducaoFinal.c_str(), Formato);
}

short int __stdcall SWEDA_AlterarVelocidadeComunicacaoECF (AnsiString Velocidade)
{  return SWEDA_AlterarVelocidadeComunicacaoECF(Velocidade.c_str());
}


#endif    // __BORLANDC__ >= 0x500
#endif    // __cplusplus

#pragma pack (pop)

#endif    // SWEDACONNECTH

