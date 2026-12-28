
#ifndef SWMFD_H
#define SWMFD_H


#define SWMFD_VERSAO 100

// Contantes para seleleção de registros do SINTEGRA (função SWEDA_SINTEGRA)
#define opSintegraTipo10         (1 << 0)
#define opSintegraTipo11         (1 << 1)
#define opSintegraTipo60M        (1 << 2)
#define opSintegraTipo60A        (1 << 3)
#define opSintegraTipo60D        (1 << 4)
#define opSintegraTipo60I        (1 << 5)
#define opSintegraTipo60R        (1 << 6)
#define opSintegraTipo60x        (opSintegraTipo60M | opSintegraTipo60A | opSintegraTipo60D | opSintegraTipo60I | opSintegraTipo60R)
#define opSintegraTipo75         (1 << 7)
#define opSintegraTipo90         (1 << 8)

// Constantes para seleçaõ de opções da função
#define opArquivosPasta          (1 << 0)
#define opIncluirSubpastas       (opArquivosPasta | (1 << 1))
#define opListaEmArquivo         (1 << 2)
#define opTransferirMFD          (1 << 3) 
#define opMostrarJanela           0
#define opCancelamento           (1 << 10)
#define opOcultarJanela          (1 << 11)
#define opSegundoPlano           (1 << 12)
#define opAutoDetectarECF        (1 << 14)


#define opExcluirCOM1            (1 << 4)
#define opExcluirCOM2            (1 << 5)
#define opExcluirCOM3            (1 << 6)
#define opExcluirCOM4            (1 << 7)
#define opExcluirCOM5            (1 << 8)
#define opExcluirCOM6            (1 << 9)


#define opCapturarMFD             (1 << 0)
#define opCapturarMF              (1 << 1)
#define opCapturarSoftwareBasico  (1 << 2)

#define PONTEIRO_NULO         -300


#pragma pack (push, 1)

// Informações do contribuinte para geração do arquivo SINTEGRA
struct TDadosEstabelecimento
{  char CNPJ[21],                       // C.N.P.J. (opcional)
        IE[21],                         // Inscrição Estadual (opcional)
        IM[21],                         // Inscrição Municipal (opcional)
        RazaoSocial[51],                // Nome comercial (Razão Social) do contribuinte
                                        // Endereço:
        Logradouro[51],                 //     - Logradouro
        Numero[11],                     //     - Número
        Complemento[31],                //     - Complemento
        Bairro[41],                     //     - Bairro
        Municipio[41],                  //     - Município onde está domiciliado o estabelecimento informante
        UF[3],                          //     - Unidade da Federação referente ao Município
        CEP[16],                        //     - CEP (Código de Endereçamento Postal)
        Telefone[21],                   // Número de telefone para contato
        FAX[21],                        // Fax
        Contato[41];                    // Pessoa responsável para contato
        
};      

// Informações sobre o arquivo de origem (Sintegra)
struct TArquivoOrigem
{  char Nome[260];         // Arquivo de origem
   char Data[11];          // Data do arquivo
   char Horario[10];       // Horário do arquivo
   char *Dispositivo;      // Descrição do dispositivo
   char Loja[5];           // Loja
   char ECF[4];            // Número sequencial do ECF
   char FAB[22];           // N/S de fabricação do ECF
   short int Tipo;
   long Extensao;          // Extensão do arquivo em bytes
};

// Contador
struct TContador
{  long Minimo;            // Valor máximo do contador
   long Maximo;            // Valor mínimo do contador
   long Valor;             // Valor corrente do contador
};


// Informações repassadas pela função SWEDA_ArquivoSINTEGRA2004 à rotina de callback da aplicação.
// Estrutura TInfoCallBackSintegra

struct TInfoCallBackSintegra
{  TDadosEstabelecimento Estabelecimento; // Dados sobre o estabelecimento
   TArquivoOrigem Fila[100];  // Fila de arquivos para processamento
   short int Arquivos;        // Número total de arquivos
   TArquivoOrigem Arquivo;    // Informações do arquivo em processamento
   short int Sequencial;      // Número sequencial do arquivo
   TContador Contador;        // Contador
   char Destino[260];         // Nome do arquivo destino
   short int Evento;          // Mensagem
   short int Retorno;         // Código retornado à aplicação
   short int Tipo;            // Tipo do registro (Mensagem 50)
   char Subtipo;              // Subtipo do registro (Mensagem 50)
   char *Registro;            // Registro (Mensagem 50)
};




// Informações repassadas pela função de captura de dispositivos à rotina de callback da aplicação.

struct TInfoCallBackCD
{  char Arquivo[260];         // Arquivo de origem
   char NS[22];               // N/S do dispositivo
   char FAB[22];              // N/S de fabricação do ECF
   short int Evento;          // Evento
   short int Dispositivo;     // Descrição do dispositivo
   TContador Contador;        // Contador
   short int Retorno;         // Código retornado à aplicação
};

typedef void (_stdcall *TCallBackSintegra) (TInfoCallBackSintegra*, void *Instancia);
typedef void (_stdcall *TCallBackCD) (TInfoCallBackCD*, void *Instancia);



#ifndef DLL_IMPORT
#define DLL_IMPORT __declspec(dllimport)
#endif

extern "C" DLL_IMPORT short int __stdcall SWEDA_SWMFDVersao();
extern "C" DLL_IMPORT short int __stdcall SWEDA_ArquivoSINTEGRA2004 (char *, char *, char *, TDadosEstabelecimento*, short int = 0x7FFF, short int = 0, char* = "", char* = "", TCallBackSintegra = 0, void* = 0, short int = 0);
extern "C" DLL_IMPORT void __stdcall SWEDA_InterromperGeracaoArquivoSINTEGRA();
extern "C" DLL_IMPORT short int __stdcall SWEDA_CapturarDispositivo (short int Dispositivo, short int Opcoes = opMostrarJanela, char *Arquivo = 0, short int Extensao = 0, long Timeout = 15000, TCallBackCD CallBack = 0, void *Instancia = 0);
extern "C" DLL_IMPORT short int __stdcall SWEDA_DetectarECF (short int Opcoes, short int *PortaDetectada, long *VelocidadeDetectada);

#pragma pack(pop)

#endif