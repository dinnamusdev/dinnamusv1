/*

 Módulo: Exemplo.cpp

 Sweda Connect/P
 Versão 1.00, agosto 2005
 Sweda Informática Ltda.


*/

#include <vcl.h>
#pragma hdrstop

#include "Exemplo.h"
#include "ConnectP.H"
#include <stdio.h>

#pragma package(smart_init)
#pragma link "cgauges"
#pragma resource "*.dfm"
#include "OpcoesSintegra.h"


TFormExemplo *FormExemplo;

// Memória compartilhada...
class TECFSweda ECF;


//  Rotina para tratamento de eventos do ECF
void __stdcall EventoMensagemECF (struct TECFSweda *ECF, char *Registro, short int Extensao);


/*

Indice de Funções:

    1. Criação da interface e conexão com o ECF
       1.1. Criação da interface
       1.2. Conexão com o ECF

    2. Rotina para tratamento de eventos do ECF:
       2.1. Iniciando a transmissão de textos
       2.2. Capturando texto de leitura via comunicação serial
       2.3. Atualização de mensagens na barra de status
       2.4. Habilitação/Desabilitação do painel de comandos
       2.5. Configuração dos botões de emissão do TEF (2ª via, reimpressão e estorno)

    3. TEF - Emissão de 2ª vias

    4. TEF - Reimpressão de Comprovantes de Crédito ou Débito
       4.1. Reimpressão de 2ª via...
       4.2. Reimpressão do comprovante de estorno
       4.3. Reimpressão do comprovante da operação

    5. TEF - Emissão do comprovante de estorno

    6. TEF - Emissão do Comprovante da operação de crédito ou débito
       6.1. Abertura do comprovante
       6.2. Impressão de texto em arquivo
       6.3. Encerramento

    7. Emissão do Cupom Fiscal
       7.1. Preparação
       7.2. Abertura
       7.3. Registro de itens
       7.4. Operações de acréscimo, desconto e cancelamento
       7.5. Operações de acréscimo e desconto em subtotal
       7.6. Recebimento
       7.7. Encerramento
       7.8. Emite os comprovantes de crédito ou débito

    8. Emissão do Comprovante de Operação Não-Fiscal
       8.1. Preparação
       8.2. Abertura
       8.3. Registro de operações
       8.4. Operações de acréscimo, desconto e cancelamento
       8.5. Operações de acréscimo e desconto em subtotal
       8.6. Recebimento
       8.7. Encerramento
       8.8. Emite os comprovantes de crédito ou débito

    9. Emissão do comprovante de transferência de pagamento

    10. Verificação e programação dos parâmetros de configuração do ECF
       10.1. Gera um arquivo de configurações
       10.2. Programação do número sequencial do caixa
       10.3. Verificação da configuração

    11. Captura de leituras e fita-detalhe via porta de comunicação serial
       11.1. Metodo A (com um buffer)
       11.2. Metodo B (por mensagens, veja a rotina EventoMensagemECF)

    12. Emissão de Relatório Gerencial

    13. Emissão de leituras fiscais e fita-detalhe

    14. Diversas informações geradas interface Connect/P
       14.1. Cliche
       14.2. Contadores e Totalizadores
       14.3. Imposto ICMS
       14.4. Imposto ISSQN
       14.5. Nao-Tributados (F, I, N, FS, IS, NS)
       14.6. Totalizadores Não-Fiscais
       14.7. Relatório Gerencial
       14.8. Meios de Pagamento
       14.9. Informações complementares...
       14.10. Rodapé...

    15. Preparação o ECF para operação de venda
       15.1. Se há documento em emissão e falhar o comando de cancelamento:
       15.2. Se O ECF requer a emissão da RZ:
       15.3. Resultado: Venda permitida e nenhum documento em emissão

*/

/////////////////////////////////////////////////////////////////////////////
// 1. Criação da interface e conexão com o ECF

__fastcall TFormExemplo::TFormExemplo(TComponent* Owner) : TForm(Owner)
{
// Mosta a Janela
   Caption = AnsiString() + "Sweda Connect - Versão: " +
       IntToStr (SWEDA_VersaoInterface() / 100) + "." + IntToStr (SWEDA_VersaoInterface() % 100);
   Show();
   Update();

   Enabled = false;

// 1.1. Criação da interface
   SWEDA_CriarInterface (&ECF, sizeof (ECF), EventoMensagemECF);

// 1.2. Conexão com o ECF
   SWEDA_ConectarECF();

   if (ECF.ECF.Defeito.Codigo)
       Application->MessageBox (ECF.ECF.Defeito.Descricao, "AVISO!", MB_OK);

   Enabled = true;
}


/////////////////////////////////////////////////////////////////////////////
// 2. Rotina para tratamento de eventos do ECF:

void __stdcall EventoMensagemECF (struct TECFSweda *ECF, char *Registro, short int Extensao)
{  const char *EstadosECF[] =
   {  "Caixa Aberto!",
      "Dia Encerrado!",
      "Encerra o dia!",
      "Modo Técnico!",
      "Inativo"
   };

   if (ECF->Mensagem.Codigo == 228)
// 2.1. Inicio da transmissão de textos
      FormExemplo->InfoECF->Lines->Add ("\n\n\n\n");

// 2.2. Captura de texto de leitura via comunicação serial
   if (ECF->Mensagem.Codigo == 401)
   {  FormExemplo->InfoECF->Text = FormExemplo->InfoECF->Text + ECF->Mensagem.Dados;
      return;
   }

// 2.3. Atualização de mensagens na barra de status
   FormExemplo->StatusECF->Panels->Items[0]->Text = EstadosECF [ECF->Modo];
   FormExemplo->StatusECF->Panels->Items[1]->Text = ECF->Mensagem.Descricao[0] ?
     ECF->Mensagem.Descricao :ECF->Tarefa.Descricao;
   FormExemplo->StatusECF->Update();

// 2.4. Habilita/Desabilita painel de comandos
   FormExemplo->PainelComandos->Enabled = ECF->Operacional;

// 2.5. Configura opções de emissão do TEF
   FormExemplo->TEF2Via->Enabled = ECF->Documento.Codigo == 0 &&
        ECF->TEF.Emitido.Via == 1 ? true : false;

   FormExemplo->TEFReimpressao->Enabled = ECF->Documento.Codigo == 0 &&
       (ECF->TEF.Emitido.Via != 0 && !ECF->TEF.Emitido.Reimpresso) ? true : false;

   FormExemplo->TEFEstorno->Enabled = ECF->Documento.Codigo == 0 &&
       (ECF->TEF.Emitido.Estado == 2 || ECF->TEF.Emitido.Estado == 3) ? true : false;
}


/////////////////////////////////////////////////////////////////////////////
// 3. TEF - Emissão de 2ª vias
void __fastcall TFormExemplo::TEF2ViaClick(TObject *Sender)
{  SWEDA_EmitirSegundaVia();
}


/////////////////////////////////////////////////////////////////////////////
// 4. TEF - Reimpressão de Comprovantes de Crédito ou Débito
void __fastcall TFormExemplo::TEFReimpressaoClick(TObject *Sender)
{  if (ECF.TEF.Emitido.Reimpresso || ECF.TEF.Emitido.Via == 0)
      return;

// 4.1. TEF - Reimpressão de 2ª via...
   if (ECF.TEF.Emitido.Via == 2)
   {  SWEDA_ReimprimirDocumento();
      return;
   }

// 4.2. Reimpressão do comprovante de estorno
   if (ECF.TEF.Emitido.Estado == 4 &&
       SWEDA_AbrirReimpressaoCCDEstorno() == 0)
   {  SWEDA_ImprimirTextoNaoFiscal("Reimpressão do comprovante de estorno...");
      SWEDA_FecharDocumento();
   }

// 4.3. Reimpressão do comprovante da operação
   if ((ECF.TEF.Emitido.Estado == 2 || ECF.TEF.Emitido.Estado == 3) &&
       SWEDA_AbrirReimpressaoCCD() == 0)
   {  SWEDA_ImprimirTextoNaoFiscal("Reimpressão do comprovante...");
      SWEDA_FecharDocumento ();
   }
}


/////////////////////////////////////////////////////////////////////////////
// 5. TEF - Emissão do comprovante de estorno

void __fastcall TFormExemplo::TEFEstornoClick(TObject *Sender)
{  if (SWEDA_AbrirCCDEstorno() == 0)
   {  SWEDA_ImprimirTextoNaoFiscal("Emissão do comprovante de estorno...");
      SWEDA_FecharDocumento ();
   }
}


/////////////////////////////////////////////////////////////////////////////
// 6. TEF - Emissão do Comprovante da operação de crédito ou débito

void EmitirComprovantesTEF()
{
// Enquanto houver comprovantes ou parcelas não emitidas...
     while (ECF.TEF.NaoEmitidos ||
            ECF.TEF.Emitido.Parcela < ECF.TEF.Emitido.Parcelas)
// 6.1. Abre o comprovante...
        if (SWEDA_AbrirCCD (ECF.TEF.NaoEmitido.MP.Indice, ECF.TEF.NaoEmitido.Valor, 1) == 0)
        {
// 6.2. Imprime texto salvo em arquivo...
           SWEDA_ImprimirArquivoTexto ("CDC.TXT");
   // ou   SWEDA_ImprimirTextoNaoFiscal("string de texto...");
// 6.3. Encerramento
           SWEDA_FecharDocumento ();
        }
}


bool ECFVendaOk();

/////////////////////////////////////////////////////////////////////////////
// 7. Emissão do Cupom Fiscal

void __fastcall TFormExemplo::EmitirCFClick(TObject *Sender)
{  int i;

// 7.1. Preparação
   if (!ECFVendaOk())
      return;

// 7.2. Abertura
   SWEDA_AbrirCupomFiscal();

   if (ECF.Documento.Codigo == 2)    // Cupom Fiscal em emissão?
   {
// 7.3. Registro de itens
      for (i = 0; i < 4; i++)
         SWEDA_RegistrarItem ("1", "9870234923001", "1,00", "", "I1", "Descrição do produto");

// 7.3.1. Venda na primeira alíquota de ISSQN "S01"
      SWEDA_RegistrarItem ("1,821", "9870234923003", "1,99", "", ECF.Parametros.S.Item[0], "Descrição do produto");

// 7.4. Operações de acréscimo, desconto e cancelamento
      SWEDA_AplicarAcrescimoSobreItem ("0,50", 2);
      SWEDA_AplicarDescontoSobreItem ("10%", 1);
      SWEDA_CancelarItem (SWEDA_ProcurarItem ("9870234923001", "1,873"));

// 7.5. Operações de acréscimo e desconto em subtotal
      SWEDA_AplicarAcrescimoSubtotal ("1,00");
      SWEDA_AplicarDescontoSubtotal ("50%");

// 7.6. Recebimento
      SWEDA_RegistrarPagamento ("C. Débito", "0,50");  // 0,50 em "C. Débito"
      SWEDA_RegistrarPagamento (4, "1,00");            // 1,00 na 4ª modalidade
      SWEDA_RegistrarPagamento (1);                    // O total não recebido na 1ª modalide

// 7.7. Encerramento
      if (SWEDA_FecharDocumento("<c><ld>Obrigado, volte sempre!<\\ld>\n"
                           "<c><n>Visite nosso site:<\\n> www.sweda.com.br") != 0)

         SWEDA_CancelarDocumento();

// 7.8. Emissão dos comprovantes de crédito ou débito
      EmitirComprovantesTEF();
   }
}


/////////////////////////////////////////////////////////////////////////////
// 8. Emissão do Comprovante de Operação Não-Fiscal

void __fastcall TFormExemplo::CNFClick(TObject *Sender)
{
// 8.1. Preparação
   if (!ECFVendaOk())
      return;

// 8.2. Abertura
   if (SWEDA_AbrirComprovanteNaoFiscal() == 0)  // Abrir novo comprovante?
   {
// 8.3. Registro de operações
      SWEDA_RegistrarOperacaoNaoFiscal ("Boletos", "10,00");
      SWEDA_RegistrarOperacaoNaoFiscal ("Boletos", "15,00");

// 8.4. Operações de acréscimo, desconto e cancelamento
      SWEDA_AplicarAcrescimoSobreItem ("10%");
      SWEDA_AplicarDescontoSobreItem ("10%", 2);
      SWEDA_CancelarItem (1);

// 8.5. Operações de acréscimo e desconto em subtotal
      SWEDA_AplicarAcrescimoSubtotal ("1,00");
      SWEDA_AplicarDescontoSubtotal ("50%");

// 8.6. Recebimento
      SWEDA_RegistrarPagamento ("Dinheiro", "0,50");   // "0,50" em "Dinheiro"
      SWEDA_RegistrarPagamento (4);                    // O total não recebido na 4ª modalide

// 8.7. Encerramento
      if (SWEDA_FecharDocumento() != 0)
         SWEDA_CancelarDocumento();

// 8.8. Emissão dos comprovantes de crédito ou débito
      EmitirComprovantesTEF();
   }
}


/////////////////////////////////////////////////////////////////////////////
// 9. Emissão do comprovante não fiscal para transferência entre meios de pagamento

void __fastcall TFormExemplo::EmitirEPClick(TObject *Sender)
{
   AnsiString Mensagem;

   if (SWEDA_EmitirEstornoPagamento (1, ECF.Venda.MP[0].Total, 3, ECF.Venda.MP[0].Total) != 0)
   {  Mensagem = AnsiString() + "Operação: " + ECF.Operacao.Descricao + "\n" +
                 "Erro: " + ECF.Operacao.Erro.Descricao + " (" + IntToStr (ECF.Operacao.Erro.Codigo) + ")";
      Application->MessageBox (Mensagem.c_str(), "E R R O", MB_OK);
   }
   else
      EmitirComprovantesTEF();
}


/////////////////////////////////////////////////////////////////////////////
// 10. Verificação e programação dos parâmetros de configuração do ECF

// configuração ideal
TParametros ParametrosECF =
{
// Dados de identificação do usuário
   "53.485.215/0001-06",            // C.N.P.J.
   "111.072.115.110",               // I.E.
   "",                              // I.M. (opcional)
   "R$",                            // Símbolo da moeda
   true,                            // Centavos (true = habilitado)

// Cliche (TCliche)
   {  "<c><ld>SWEDA</ld>",          // Razão Social
      "",                           // Nome Fantasia (opcional)
      "<b>Rua Dona Brígida, 713\n"  // Endereço
      "Vila Mariana São Paulo</b>\n"
   },

// Lista de alíquotas de ICMS (TListaAliquotas)
   {  6, {  "T17,00%", "T05,00%", "T07,00%", "T10,00%", "T12,00%", "T17,00%"  }  },

// Lista de alíquotas de ISSQN (TListaAliquotas)
   {  4, {  "S01,00%", "S10,00%", "S05,00%", "S15,00%"  }  },

   {  7, {  {  1, "Dinheiro" },   // TListaMP
            {  2, "C. Débito" },
            {  2, "C. Crédito" },
            {  4, "Cheque" },
            {  3, "Ticket" },
            {  3, "Contra-Vale" },
            {  0, "Outro" },
         }
   },

// Lista de operações não fiscais (TListaONF)
   {  5, {  {  '-', "Sangria" },
            {  '-', "Numerário" },
            {  '+', "Boletos" },
            {  '+', "Carnês" },
            {  '+', "Consumo" },
         }
   },

// Lista de Relatórios Gerenciais (TListaRG)
   {  6, {  {  "Fechamento" },
            {  "Resumo Vendas" },
            {  "Devolução" },
            {  "Trocas" },
            {  "Saida Op." },
            {  "Entrada Op." },
         }
   },

   1, 1, 1, 1, 1, 1,             // Número de totalizadores não tributados habilitados (F, I, N, FS, IS, NS)
   "SWE",                        // Loja
   "001",                        // Número sequencial do caixa
   true,                         // Habilitar o uso de casa decimal adicional no valor unitário do item registrado em CF
   true,                         // Habilitar desconto sobre ISSQN
   3,                            // Número máximo de casas decimais para o valor unitário no Cupom Fiscal
   {  "REAL", "REAIS"  },        // Moeda (Singular e Plural)
   {  "SWEDA.BMP"  },            // Logotipo do usuário
   {  "LOGOAUT.BMP"  },          // Logotipo de autenticação
   {  "SWEDA INFORMÁTICA",       // Favorecido (Preenchimento de Cheques)
      "SÃO PAULO"                // Município (Preenchimento de Cheques)
   },

// Informações do estabelecimento para geração dos registros do SINTEGRA
   {  "",                           // CNPJ 
      "",                           // Inscrição Estadual
      "",                           // Inscrição Municipal
      "Sweda Informática Ltda",     // Nome comercial (Razão Social) do contribuinte
      "Rua Dona Brígida",           // Logradouro
      "713",                        // Número
      "",                           // Complemento
      "Vila Mariana",               // Bairro
      "São Paulo",                  // Município onde está domiciliado o estabelecimento informante
      "SP",                         // Unidade da Federação referente ao Município
      "04111-081",                  // Código de Endereçamento Postal
      "11 5574-5644",               // Número de telefone para contato
      "5572-4799",                  // Fax
      "SAC"                         // Pessoa responsável para contato
   },
};

void __fastcall TFormExemplo::ConfigurarECFClick(TObject *Sender)
{
// 10.1. Gera um arquivo de configurações
   SWEDA_GravarArquivoConfiguracao (&ParametrosECF);

// 10.2. Programação do número sequencial do ECF (somente se necessário)
   if (ECF.SemCaixa)
      SWEDA_ProgramarParametrosCabecalhoRodape (ParametrosECF.Loja, "001");

// 10.3. Verificação da configuração
   if (SWEDA_ProgramarParametrosECF (&ParametrosECF, opRedefinirParametrosECF | opEmitirListagemParametros) == true)
      Application->MessageBox ("Programação Ok!", "Interface Sweda Connect", MB_OK);
   else
      Application->MessageBox ("Programação Inconsistênte!", "Interface Sweda Connect", MB_OK);
}


/////////////////////////////////////////////////////////////////////////////
// 11. Captura de leituras e fita-detalhe via porta de comunicação serial

void __fastcall TFormExemplo::LeiturasOnLineClick(TObject *Sender)
{  char Buffer[20000];

   InfoECF->Clear();

// 11.1. Metodo A (com um buffer)
   if (SWEDA_CapturarLeituraX(opOcultarJanela, &Buffer, sizeof (Buffer)) == 0)
       InfoECF->Lines->Text = Buffer;

// 11.2. Metodo B (por mensagens, veja a rotina EventoMensagemECF)
   SWEDA_CapturarLeituraMemoriaFiscal(ECF.Contadores.CRZ, ECF.Contadores.CRZ, true, opOcultarJanela);
   SWEDA_CapturarLeituraParametros(opOcultarJanela);
   SWEDA_CapturarFitaDetalhe (ECF.Contadores.COO, ECF.Contadores.COO, opOcultarJanela);
}


/////////////////////////////////////////////////////////////////////////////
// 12. Emissão de Relatório Gerencial

void __fastcall TFormExemplo::EmitirRGClick(TObject *Sender)
{
   if (SWEDA_AbrirRelatorioGerencial("Entrada Op.") == 0)
   {  SWEDA_ImprimirTextoNaoFiscal("Operador: João Carlos");
// ou SWEDA_ImprimirArquivoTexto(Nome do arquivo);
      SWEDA_FecharDocumento();
   }
}


/////////////////////////////////////////////////////////////////////////////
// 13. Emissão de leituras fiscais e fita-detalhe

void __fastcall TFormExemplo::LeiturasFiscaisClick(TObject *Sender)
{
   SWEDA_EmitirLeituraX ();
   SWEDA_EmitirLeituraMemoriaFiscal("1", "4", true);
   if (ECF.Modo == 3)  // ECF em Modo de Intervenção Tecnica (MIT)?
      SWEDA_ImprimirFitaDetalhe (ECF.Contadores.COO, ECF.Contadores.COO);
   SWEDA_EmitirLeituraParametros();
}


/////////////////////////////////////////////////////////////////////////////
// 14. Diversas informações geradas interface Connect/P

void __fastcall TFormExemplo::InformacoesClick(TObject *Sender)
{  int i;
   char s[100];
   char szMensagem[10000];
   char *pszMensagem;

// As informações são impressas em formato semelhante à Leitura X

// 14.1. Cliche
   sprintf (szMensagem, "\r\n\r\n%s\r\n", ECF.Parametros.RazaoSocial);
   if (ECF.Parametros.NomeFantasia[0] != '\0')
      sprintf (szMensagem + strlen (szMensagem), ECF.Parametros.NomeFantasia);

   sprintf (szMensagem + strlen (szMensagem),
      "%s\r\n"
      "CNPJ: %s\r\n"
      "IE: %s\r\n"
      , ECF.Parametros.Endereco
      , ECF.Parametros.CNPJ
      , ECF.Parametros.IE);

   if (ECF.Parametros.IM[0] != '\0')
      sprintf (szMensagem + strlen (szMensagem), "IM: ", ECF.Parametros.IM);

   sprintf (szMensagem + strlen (szMensagem),
     "\r\n%-11s %-10s %25s%s\r\n"
     "Movimento do dia: %s"
        , ECF.Relogio.Data, ECF.Relogio.Horario
        , "COO: ", ECF.Contadores.COO
        , ECF.Movimento.Data);

// 14.2. Contadores e Totalizadores
   sprintf (szMensagem + strlen (szMensagem),
     "\r\n                     CONTADORES\r\n"
     "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n"
     "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n"

     "\r\n                TOTALIZADORES FISCAIS\r\n"
     "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n"
     "%-31s %22s\r\n" "%-31s %22s\r\n" "%54s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n",

// 14.2.1. Contadores
     "Contador de Reduções Z:", ECF.Contadores.CRZ,
     "Contador de Reinício de Operação: ", ECF.Contadores.CRO,
     "Geral de Operação Não-Fiscal: ", ECF.Contadores.GNF,
     "Comprovante de Crédito ou Débito: ", ECF.Contadores.CDC,
     "Geral Operação Não-Fiscal Cancelada: ", ECF.Contadores.NFC,
     "Geral de Relatório Gerencial: ", ECF.Contadores.GRG,
     "Contador de Cupom Fiscal: ", ECF.Contadores.CCF,
     "Contador de Fita-Detalhe: ", ECF.Contadores.CFD,
     "Cupom Fiscal Cancelado: ", ECF.Contadores.CFC,

// 14.2.2. Totalizadores
     "TOTALIZADOR GERAL:", ECF.Totalizadores.GT,
     "VENDA BRUTA DIÁRIA:", ECF.Totalizadores.VB,
     "CANCELAMENTO ICMS:", ECF.Totalizadores.CT,
     "DESCONTO ICMS:", ECF.Totalizadores.DT,
     "TOTAL DE ISSQN:", ECF.Totalizadores.VLS,
     "CANCELAMENTO ISSQN:", ECF.Totalizadores.CS,
     "DESCONTO ISSQN:", ECF.Totalizadores.DS,
     "————————————————————",
     "VENDA LÍQUIDA:", ECF.Totalizadores.VLT,
     "ACRÉSCIMO ICMS:", ECF.Totalizadores.AT,
     "ACRÉSCIMO ISSQN:", ECF.Totalizadores.AS);

// 14.3. Imposto ICMS
   pszMensagem = szMensagem + strlen (szMensagem);
   if (ECF.Parametros.T.Itens)
   {  sprintf (pszMensagem, "\r\n                       ICMS\r\n"
         "Totalizador  Base de Cálculo(%4s)\r\n", ECF.Parametros.SimboloMoeda);
      for (i = 0; i < ECF.Parametros.T.Itens; i++)
      {  sprintf (s, "%s%%", ECF.Parametros.T.Item[i]);
         sprintf (pszMensagem += strlen (pszMensagem),
            "%-13s %40s\r\n", s, ECF.Totalizadores.T[i]);
      }
   }

// 14.4. Imposto ISSQN
   if (ECF.Parametros.S.Itens)
   {  sprintf (pszMensagem += strlen (pszMensagem),
         "\r\n                       ISSQN\r\n"
         "Totalizador  Base de Cálculo(%-4s)\r\n", ECF.Parametros.SimboloMoeda);
      for (i = 0; i < ECF.Parametros.S.Itens; i++)
      {  sprintf (s, "%s%%", ECF.Parametros.S.Item[i]);
         sprintf (pszMensagem += strlen (pszMensagem),
            "%-13s %40s\r\n", s, ECF.Totalizadores.S[i]);
      }
   }

// 14.5.  Nao-Tributados (F, I, N, FS, IS, NS)
   sprintf (pszMensagem += strlen (pszMensagem),
     "\r\n                    Não Tributados\r\n"
     "%-32s Valor Acumulado(%4s)\r\n", "Totalizador", ECF.Parametros.SimboloMoeda);
   for (i = 0; i < ECF.Parametros.nF; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "F%d %51s\r\n", i+1, ECF.Totalizadores.F[i]);
   for (i = 0; i < ECF.Parametros.nI; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "I%d %51s\r\n", i+1, ECF.Totalizadores.I[i]);
   for (i = 0; i < ECF.Parametros.nN; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "N%d %51s\r\n", i+1, ECF.Totalizadores.N[i]);
   for (i = 0; i < ECF.Parametros.nFS; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "FS%d %50s\r\n", i+1, ECF.Totalizadores.FS[i]);
   for (i = 0; i < ECF.Parametros.nIS; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "IS%d %50s\r\n", i+1, ECF.Totalizadores.IS[i]);
   for (i = 0; i < ECF.Parametros.nNS; i++)
      sprintf (pszMensagem += strlen (pszMensagem), "NS%d %50s\r\n", i+1, ECF.Totalizadores.NS[i]);


// 14.6. Totalizadores Não-Fiscais
   sprintf (pszMensagem += strlen (pszMensagem),
      "\r\n               TOTALIZADORES NÃO FISCAIS\r\n");

   if (ECF.Parametros.ONF.Itens)
   {  sprintf (pszMensagem += strlen (pszMensagem),
         "Nº %-22.22s CON   Valor Acumulado (%-4s)\r\n", "Relatório", ECF.Parametros.SimboloMoeda);

      for (i = 0; i < ECF.Parametros.ONF.Itens; i++)
         sprintf (pszMensagem += strlen (pszMensagem),
            "%-02d %-22.22s %-4.4s %23.23s\r\n", i+1, ECF.Parametros.ONF.Item[i].Denominacao, ECF.Contadores.CON[i], ECF.Totalizadores.ONF[i]);

      sprintf (pszMensagem += strlen (pszMensagem),
         "%54s\r\n" "%-33s %20.20s\r\n"
         , "————————————————————"
         , "Total Operacoes Não Fiscais: ", ECF.Totalizadores.VLNF);
   }

   sprintf (pszMensagem += strlen (pszMensagem),  "%-33s %20.20s\r\n" "%-33s %20.20s\r\n" "%-33s %20.20s\r\n"
      , "Desconto Não Fiscais: ", ECF.Totalizadores.DNF
      , "Acréscimo não Fiscais: ", ECF.Totalizadores.ANF
      , "Cancelamento Não Fiscais: ", ECF.Totalizadores.CNF);

// 14.7. Relatório Gerencial
   if (ECF.Parametros.RG.Itens)
   {  sprintf (pszMensagem += strlen (pszMensagem),
         "\r\n                 RELATÓRIO GERENCIAL\r\n"
         "Nº %-47s CER\r\n", "Relatório");
      for (i = 0; i < ECF.Parametros.RG.Itens; i++)
         sprintf (pszMensagem += strlen (pszMensagem),
            "%-2d %-30s %20s\r\n", i+1, ECF.Parametros.RG.Item[i].Titulo, ECF.Contadores.CER[i]);
   }

// 14.8. Meios de Pagamento
   sprintf (pszMensagem += strlen (pszMensagem),
      "\r\n                 MEIOS DE PAGAMENTO\r\n");
   for (i = 0; i < ECF.Parametros.MP.Itens; i++)
      sprintf (pszMensagem += strlen (pszMensagem),
         "%-2d %-30s %20s\r\n", i+1, ECF.Parametros.MP.Item[i].Denominacao, ECF.Totalizadores.MP[i]);
   sprintf (pszMensagem += strlen (pszMensagem),
         "\r\nTroco: %47s\r\n", ECF.Totalizadores.Troco);

// 14.9. Informações complementares...
   sprintf (pszMensagem += strlen (pszMensagem),
      "\r\n%-30s %23s\r\n" "%-30s %23s\r\n" "%s %s\r\n"
      "%s VERSÃO: %s ECF: %s\r\n"
      "LJ: %s OPR: %s\r\n"
      "FAB: %s\r\n"
      , "Comprovante Não Emitido:", ECF.Contadores.NCN
      , "MFD:", ECF.MFD.NumeroSerial

// 14.10. Rodapé...
      , ECF.ECF.Marca , ECF.ECF.Modelo
      , ECF.ECF.Tipo, ECF.ECF.SoftwareBasico.Versao, ECF.Parametros.Caixa
      , ECF.Parametros.Loja, ECF.Indicadores.Operador
      , ECF.ECF.NumeroSerie);

   InfoECF->Lines->Text = szMensagem;
}

/////////////////////////////////////////////////////////////////////////////
// 15. Preparação o ECF para operação de venda

bool ECFVendaOk()
{
// 15.1. Se há documento em emissão e falhar o comando de cancelamento:
   if (ECF.Documento.Codigo != 0 && SWEDA_CancelarDocumento() != 0)
      SWEDA_FecharDocumento();  // Enviar o comando de fechamento.

// 15.2. Se O ECF requer a emissão da RZ:
   if (ECF.Modo == 2)
      SWEDA_EmitirReducaoZ();   // Enviar o comando de emissão.

// 15.3. Resultado: Venda permitida e nenhum documento em emissão
   return (ECF.Modo == 0 && ECF.Documento.Codigo == 0) ? true : false;
}









void __fastcall TFormExemplo::MemoriaFiscalClick(TObject *Sender)
{  struct TInfoRZMF RZ;
   int i;

   if (SWEDA_ObterRegistroRZ (&RZ, sizeof (RZ), "9999") == 0)
   {  InfoECF->Lines->BeginUpdate();
      InfoECF->Text = AnsiString() +
         "Modelo:             " + RZ.Modelo + "\n"
         "FAB:                " + RZ.FAB + "\n"
         "Tipo:               " + RZ.Tipo + "\n"
         "ECF:                " + RZ.ECF + "\n\n"

         "Usuário Nº:         " + RZ.SequencialUsuario + "\n"
         "C.N.P.J.:           " + RZ.CNPJ + "\n"
         "I.E.:               " + RZ.IE + "\n";

      if (*RZ.IM)
         InfoECF->Text = InfoECF->Text + "I.M.:        " + RZ.IM + "\n";

      InfoECF->Lines->Add (AnsiString() +
         "MFD:                " + RZ.MFD + "\n" +
         "GT:                 " + RZ.Moeda + RZ.GT.ValorAcumulado + "\n\n"

         "CRZ:                " + RZ.CRZ + "\n"
         "COO:                " + RZ.COO + "\n"
         "Emissão:            " + RZ.Data + " " + RZ.Horario + "\n"
         "Movimento do dia:   " + RZ.Dia + "\n"
         "COO inicial:        " + RZ.COOi + "\n"
         "CRO:                " + RZ.CRO + "\n");

      if (AnsiString (RZ.RZf.COO) != "")
         InfoECF->Lines->Add (AnsiString() +
            "Redução final\n"
            "  CRZ:              " + RZ.RZf.CRZ + "\n"
            "  COO:              " + RZ.RZf.COO + "\n"
            "  Emissão:          " + RZ.RZf.Data + " " + RZ.RZf.Horario + "\n"
            "  Movimento do dia: " + RZ.RZf.Dia + "\n"
            "  COO inicial:      " + RZ.RZf.COOi + "\n"
            "  CRO:              " + RZ.RZf.CRO + "\n");

      InfoECF->Lines->Add (AnsiString() +
         "Venda Líquida ICMS: " + RZ.Moeda + RZ.VLICMS + "\n"
         "Venda Bruta ISSQN:  " + RZ.Moeda + RZ.VBICMS + "\n"
         "Venda Líquida ICMS: " + RZ.Moeda + RZ.VLISSQN + "\n"
         "Venda Bruta ISSQN:  " + RZ.Moeda + RZ.VBISSQN + "\n");

      InfoECF->Lines->Add (
         "DT=desconto ICMS  DS=desconto ISSQN  "
         "AT=acréscimo ICMS  AS=acréscimo ISSQN  "
         "CT=canc. ICMS  CS=canc. ISSQN  "
         "ON=operação não-fiscal  VB=Venda Bruta\n");

      for (i = 1; i < RZ.Totalizadores; i++)
         InfoECF->Text = InfoECF->Text +
             RZ.Totalizador[i]->Legenda + "=" + RZ.Moeda + RZ.Totalizador[i]->ValorAcumulado + " ";

      InfoECF->Lines->EndUpdate();
      InfoECF->SetFocus();
   }
}
//---------------------------------------------------------------------------


void __fastcall TFormExemplo::DetectarECFClick(TObject *Sender)
{  short int Porta;
   long Velocidade;

   if (SWEDA_DetectarECF(0, &Porta, &Velocidade) == 0)
      Application->MessageBox ("ECF não detectado, verifique a impressora!", "Detecção do ECF", MB_OK);
   else
      Application->MessageBox (AnsiString (
          "ECF Detectado!\r\n\n"
          "Porta: " + IntToStr (Porta) + "\r\n" +
          "Velocidade " + IntToStr (Velocidade)).c_str(), "Detecção do ECF", MB_OK);

}
//---------------------------------------------------------------------------

void __fastcall TFormExemplo::Button2Click(TObject *Sender)
{  char szNomeArquivo[512];

      if (SWEDA_CapturarDispositivo (1, opMostrarJanela | opAutoDetectarECF | opCancelamento, szNomeArquivo, sizeof (szNomeArquivo)) == 0)
      Application->MessageBox ((AnsiString () +
         "Memória de fita-detalhe transferida para o arquivo: " + szNomeArquivo).c_str(), "CAPTURA", MB_OK);
}
//---------------------------------------------------------------------------


void __fastcall TFormExemplo::ArquivoSintegraClick(TObject *Sender)
{
   if (ArquivoDestino->Execute() == false)
      return;
   if (OpcoesSintegra->ShowModal() != mrOk)
      return;
   if (SWEDA_ArquivoSINTEGRA2004 (
       ArquivoDestino->FileName.c_str(),
       OpcoesSintegra->DataInicial->Text.c_str(),
       OpcoesSintegra->DataFinal->Text.c_str(),
       0,
       OpcoesSintegra->Conteudo,
       opMostrarJanela | opAutoDetectarECF | opTransferirMFD,
       "",
       "C:\\LOG.TXT") == 0)
      InfoECF->Lines->LoadFromFile (ArquivoDestino->FileName);
   else
      InfoECF->Lines->LoadFromFile ("C:\\LOG.TXT");
}
//---------------------------------------------------------------------------




