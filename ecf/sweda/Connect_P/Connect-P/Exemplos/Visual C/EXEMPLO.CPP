
#include "resource.h"
#include <stdio.h>
#include <windows.h>
#include "ConnectP.h"


LRESULT CALLBACK	Exemplo(HWND, UINT, WPARAM, LPARAM);
HWND hWndDestino;
HWND hDlg;

/////////////////////////////////////////////////////////////////////////////////////
// Registro de informações compartilhada entre a interface e a aplicação
TECFSweda ECF;


/////////////////////////////////////////////////////////////////////////////////////
// Parâmetros de configuração do ECF, também, utilizados para geração 
// do arquivo de configurações...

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
   3,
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
   }
};
   

// Rotina auxiliar para incluir texto ao edit box, quando recebido texto de leitura on-line
void AppendText(HWND hwndEditControl, char * szText)
{  int iTextLength=0;

	iTextLength = SendMessage(hwndEditControl, WM_GETTEXTLENGTH , 0, 0); 
	SendMessage(hwndEditControl, EM_SETSEL, iTextLength, iTextLength);
	SendMessage(hwndEditControl, EM_REPLACESEL, 0, (LPARAM) (LPCTSTR) szText);	
}


// Rotina para tratamento de eventos durante execução dos comandos...

void __stdcall EventoMensagemECF (TECFSweda *ECF, char *Texto, short int Extensao)
{
  char *EstadosECF[] = 
  {  "Caixa Aberto!",
     "Dia Encerrado!",
     "Encerra o dia!",
     "Modo Técnico!",
     "Inativo"
  };

   if (ECF->Mensagem.Codigo == 228)
// Inicio da transmissão de textos
      AppendText (hWndDestino, "\r\n\r\n\r\n\r\n");


   if (ECF->Mensagem.Codigo == 401)
// Texto de leitura via comunicação serial 
      AppendText (hWndDestino, ECF->Mensagem.Dados);

   if (ECF->Mensagem.Codigo == 401 || ECF->Mensagem.Codigo == 407 || ECF->Mensagem.Codigo == 412) 
      return;  // Notificações!


// Atualização de mensagens na barra de status
   SetWindowText (GetDlgItem (hDlg, IDC_MODO_OPERACAO), EstadosECF [ECF->Modo]);
   SetWindowText (GetDlgItem (hDlg, IDC_DOC_EMISSAO), ECF->Documento.Descricao);
   SetWindowText (GetDlgItem (hDlg, IDC_MENSAGEM), 
      ECF->Mensagem.Descricao[0] ? ECF->Mensagem.Descricao : ECF->Tarefa.Descricao);

// Configura opções de emissão do TEF
   EnableWindow (GetDlgItem (hDlg, IDC_TEF2VIA)
       , (ECF->TEF.Emitido.Via == 1 && ECF->Documento.Codigo == 0) ? true : false);

   EnableWindow (GetDlgItem (hDlg, IDC_TEFREIMPRESSAO)
       , (ECF->TEF.Emitido.Via != 0 && !ECF->TEF.Emitido.Reimpresso && 
          ECF->Documento.Codigo == 0) ? true : false);

   EnableWindow (GetDlgItem (hDlg, IDC_TEFESTORNO)
       , ((ECF->TEF.Emitido.Estado == 2 || ECF->TEF.Emitido.Estado == 3) &&
          ECF->Documento.Codigo == 0) ? true : false);
}


int APIENTRY WinMain(HINSTANCE hInstance,
                     HINSTANCE hPrevInstance,
                     LPSTR     lpCmdLine,
                     int       nCmdShow)
{   
	MSG msg;

// Cria a interface sweda...
   SWEDA_CriarInterface (&ECF, sizeof (ECF), &EventoMensagemECF);

// Conecta-se ao ECF
   SWEDA_ConectarECF ();

// Abertura da caixa de diálogo
   DialogBox(hInstance, (LPCTSTR) IDD_ABOUTBOX, 0, (DLGPROC) Exemplo);

// Main message loop:
	while (GetMessage(&msg, NULL, 0, 0)) 
	{  TranslateMessage(&msg);
		DispatchMessage(&msg);
	}

	return msg.wParam;
}



/*
 Procedimentos de janela da caixa de diálogo principal do programa:

 1. Preparação para emissão de Cupom Fiscal ou Comprovante de Operações Não Fiscais
    1.1. Cancelamento ou encerramento de documentos em emissão
    1.2. Emissão da redução pendente

 2. Emissão de Cupom Fiscal

 3. Emissão do Comprovante de Operações Não Fiscais

 4. Emissão do Comprovante de Estorno de Pagamento (Transferência) 

 5. TEF - Emissão dos comprovantes da operação de crédito ou débito
    5.1. Abre o comprovante...
    5.2. Imprime texto salvo em arquivo...
    5.3. Encerramento

 6. Configuração de parâmetros
    6.1. Geração do arquivo de configurações
    6.2. Configuração do ECF
 
 7. Leituras On-line
    7.1. Metodo 1 (com buffer da aplicação)
    7.2. Metodo 2 (por mensagens, veja a rotina EventoMensagemECF)
    7.3. Existe ainda funções para captura e gravação em arquivo!

 8. Emissão de Relatório Gerencial
 9. Emissão de leituras fiscais e fita-detalhe
 
 10. Emissão de vias adicionais dos comprovantes de TEF
    10.1. EMISSÃO DE 2ªs VIAS
    10.2. REIMPRESSÃO 
       10.2.1. Reimpressão de segundas vias!
       10.2.2. Reimpressão do comprovante de estorno!
       10.2.3. Reimpressão do comprovante da operação!
    10.3. ESTORNO

 11. Informações gerais sobre o ECF
    11.1. Do cabeçalho
    11.2. Contadores
    11.3. Totalizadores 
    11.4. ICMS
    11.5. ISSQN
    11.6. Nao-Tributados
    11.7. Totalizadores Não-Fiscais
    11.8. Relatório Gerencial
    11.9. Meios de Pagamento
    11.10. Informações complementares
    11.11. Do rodapé
 12. Leitura dos registros de redução da MF
 13. Detecção do ECF
 14. Caputra da Memória de Fita-Detalhe


*/
LRESULT CALLBACK Exemplo(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{  int i, j;
   char s[300];
   char szMensagem[10000];
   char *pszMensagem;
   struct TInfoRZMF RZ;
   short int Porta;
   long Velocidade;


    
	switch (message)
	{  case WM_INITDIALOG: 
            sprintf (s, "Sweda Connect Versão: %d.%02d", SWEDA_VersaoInterface()/100, SWEDA_VersaoInterface()%100);
            SetWindowText (hDlg, s);
            PostMessage (GetDlgItem(hDlg ,IDC_INFOECF), WM_SETFONT
               , (WPARAM) GetStockObject (ANSI_FIXED_FONT), TRUE);
				::hDlg = hDlg;
            return TRUE;

      case WM_COMMAND:

///////////////////////////////////////////////////////////////////////////////////////
// 1. Preparação para emissão de Cupom Fiscal ou Comprovante de Operações Não Fiscais

         if (LOWORD(wParam) == IDC_CNF || 
             LOWORD(wParam) == IDC_CUPOMFISCAL)
         {  
// 1.1. Cancelamento ou encerramento do documentos em emissão
            if (ECF.Documento.Codigo != 0 && SWEDA_CancelarDocumento() != 0)
               SWEDA_FecharDocumento ();

            if (ECF.Modo == 2) // Redução pendente?
// 1.2. Emissão da redução pendente
                SWEDA_EmitirReducaoZ();
         }


///////////////////////////////////////////////////////////////////////////////////////
// 2. Emissão de Cupom Fiscal...
			if (LOWORD(wParam) == IDC_CUPOMFISCAL)
         {  SWEDA_AbrirCupomFiscal();
            if (ECF.Documento.Codigo == 2) // Cupom Fiscal em emissão?
            {  for (i = 1; i < 9; i++)
                  SWEDA_RegistrarItem ("1", "9870234923001", "1,00", "", "I1", "Descrição do produto");
               SWEDA_RegistrarItem ("1,873", "9870234923001", "1,99", "", ECF.Parametros.S.Item[0], "Descrição do produto");
               SWEDA_AplicarAcrescimoSobreItem ("0,50", 2);
               SWEDA_AplicarDescontoSobreItem ("10%", 1);
               SWEDA_CancelarItem (SWEDA_ProcurarItem ("9870234923001", "1,873"));
               SWEDA_AplicarAcrescimoSubtotal ("1,00");
               SWEDA_AplicarDescontoSubtotal ("50%");
               SWEDA_RegistrarPagamento ("C. Débito", "0,50");  // 0,50 em "C. Débito"
               SWEDA_RegistrarPagamento (2, "1,00");            // 1,00 na 2ª modalidade
               SWEDA_RegistrarPagamento (1);                    // O total não recebido na 1ª modalide
               if (SWEDA_FecharDocumento(
                   "<c><ld>Obrigado, volte sempre!\n"
                   "</ld><c><n>Visite nosso site:</n> www.sweda.com.br") != 0)
                  SWEDA_CancelarDocumento();
            }
         }

///////////////////////////////////////////////////////////////////////////////////////
// 3. Emissão do Comprovante de Operações Não Fiscais
         if (LOWORD(wParam) == IDC_CNF)
         {  if (SWEDA_AbrirComprovanteNaoFiscal() == 0) // Abrir novo comprovante?
            {  SWEDA_RegistrarOperacaoNaoFiscal ("Boletos", "10,00");
               SWEDA_RegistrarOperacaoNaoFiscal ("Boletos", "15,00");
               SWEDA_AplicarAcrescimoSobreItem ("10%");
               SWEDA_AplicarDescontoSobreItem ("10%", 2);
               SWEDA_CancelarItem (1);

               SWEDA_AplicarAcrescimoSubtotal ("1,00");
               SWEDA_AplicarDescontoSubtotal ("50%");
               
               SWEDA_RegistrarPagamento ("Dinheiro", "1,00");   // "1,00" em "Dinheiro"
               SWEDA_RegistrarPagamento (1, "0,50");            // "0,50" na 1ª modalidade
               SWEDA_RegistrarPagamento (3);                    // O total não recebido na 3ª modalide

               if (SWEDA_FecharDocumento(
                   "<c><ld>Obrigado, volte sempre!\n"
                   "</ld><c><n>Visite nosso site:</n> www.sweda.com.br") != 0)
                  SWEDA_CancelarDocumento();
            }
         }

///////////////////////////////////////////////////////////////////////////////////////
// 4. Emissão do Comprovante de Estorno de Pagamento (Transferência) 

         if (LOWORD(wParam) == IDC_ESTORNO)
         {  if (SWEDA_EmitirEstornoPagamento (1, ECF.Venda.MP[0].Total, 3, ECF.Venda.MP[0].Total) != 0)
            {  sprintf (szMensagem, 
                  "Operação: %s\n"
                  "Erro: %s (%d)", ECF.Operacao.Descricao
                  , ECF.Operacao.Erro.Descricao, ECF.Operacao.Erro.Codigo);
               MessageBox (hDlg, szMensagem, "E R R O", MB_OK);
            }
         }



///////////////////////////////////////////////////////////////////////////////////////
// 5. TEF - Emissão dos comprovantes da operação de crédito ou débito

         if (LOWORD(wParam) == IDC_CNF || LOWORD(wParam) == IDC_ESTORNO ||
			    LOWORD(wParam) == IDC_CUPOMFISCAL)
         {
// Enquanto houver comprovantes ou parcelas não emitidas...
             while (ECF.TEF.NaoEmitidos ||
                ECF.TEF.Emitido.Parcela < ECF.TEF.Emitido.Parcelas)
// 5.1. Abre o comprovante...
             if (SWEDA_AbrirCCD (ECF.TEF.NaoEmitido.MP.Indice, ECF.TEF.NaoEmitido.Valor, 1) == 0)
             {
// 5.2. Imprime texto salvo em arquivo...
                SWEDA_ImprimirArquivoTexto ("CDC.TXT");
        // ou   SWEDA_ImprimirTextoNaoFiscal("string de texto...");
// 5.3. Encerramento
                SWEDA_FecharDocumento ();
             }
             else 
                break; // Falha na abertura do comprovante!
            return TRUE;
         }


///////////////////////////////////////////////////////////////////////////////////////
// 6. Configuração de parâmetros...
         if (LOWORD(wParam) == IDC_CONFIGURARECF)
         {  
// 6.1. Geração do arquivo de configurações
            SWEDA_GravarArquivoConfiguracao (&ParametrosECF);

// Programa, se necessário o número sequencia do caixa   
            if (ECF.SemCaixa)
                SWEDA_ProgramarParametrosCabecalhoRodape ("0001", "001");

// 6.2. Configuração do ECF
            if (SWEDA_ProgramarParametrosECF (&ParametrosECF, opRedefinirParametrosECF || opEmitirListagemParametros) == true)
                MessageBox (hDlg, "Programação Ok!", "Interface Sweda Connect", MB_OK);
            else 
                MessageBox (hDlg, "Falha na programação dos parâmetros do ECF!", "Interface Sweda Connect", MB_ICONEXCLAMATION | MB_OK);
         }

////////////////////////////////////////////////////////////////////////////////
// 7. Leituras On-line

         if (LOWORD(wParam) == IDC_LEITURAS)
         {  
// 7.1. Metodo 1 (com buffer da aplicação)
            hWndDestino = GetDlgItem(hDlg, IDC_INFOECF);
            if (SWEDA_CapturarLeituraX(opOcultarJanela
                 , szMensagem, sizeof (szMensagem)) == 0)
                SetWindowText (hWndDestino, szMensagem);

// 7.2. Metodo 2 (por mensagens, veja a rotina EventoMensagemECF)
            SWEDA_CapturarLeituraMemoriaFiscal (ECF.Contadores.CRZ, ECF.Contadores.CRZ, true, opOcultarJanela);
            SWEDA_CapturarLeituraParametros (opOcultarJanela);
            SWEDA_CapturarFitaDetalhe (ECF.Contadores.COO, ECF.Contadores.COO, opOcultarJanela);
            return TRUE;
/*
   7.3. Metodo 3 Funções para captura e gravação em arquivo!
            SWEDA_GravarLeituraMemoriaFiscal ("\LMF.TXT", ECF.Contadores.CRZ, ECF.Contadores.CRZ, true, opOcultarJanela);
            SWEDA_GravarLeituraParametros ("\LP.TXT", opOcultarJanela);
            SWEDA_CapturarFitaDetalhe ("\FD.TXT", ECF.Contadores.COO, ECF.Contadores.COO, opOcultarJanela);
*/
         }

////////////////////////////////////////////////////////////////////////////////
// 8. Emissão de Relatório Gerencial

         if (LOWORD(wParam) == IDC_RG)
         {  if (SWEDA_AbrirRelatorioGerencial ("Entrada Op.") == 0) 
            {  SWEDA_ImprimirTextoNaoFiscal ("Operador: João Carlos");
               // ou SWEDA_ImprimirArquivoTexto(Nome do arquivo);
               SWEDA_FecharDocumento();
            }
            return TRUE;
         }

////////////////////////////////////////////////////////////////////////////////
// 9. Emissão de leituras fiscais e fita-detalhe

         if (LOWORD(wParam) == IDC_LEITURASFISCAIS)
         {  SWEDA_EmitirLeituraX ();
            SWEDA_EmitirLeituraMemoriaFiscal("1", "4", true);
            SWEDA_EmitirLeituraParametros();
            if (ECF.Modo == 3)  // ECF em Modo de Intervenção Tecnica (MIT)?
                SWEDA_ImprimirFitaDetalhe(ECF.Contadores.COO, ECF.Contadores.COO);
            return TRUE;
         }

////////////////////////////////////////////////////////////////////////////////
// 10. TEF

// 10.1. EMISSÃO DE 2ªs VIAS
         if (LOWORD(wParam) == IDC_TEF2VIA)
         {  SWEDA_EmitirSegundaVia();
            return TRUE;
         }

// 10.2. REIMPRESSÃO 

         if (LOWORD(wParam) == IDC_TEFREIMPRESSAO)
         {  
// 10.2.1. Reimpressão de segundas vias!
            if (ECF.TEF.Emitido.Via == 2) 
            {  SWEDA_ReimprimirDocumento();
               return TRUE;
            }

// 10.2.2. Reimpressão do comprovante de estorno!
            if (ECF.TEF.Emitido.Estado == 4 &&
                SWEDA_AbrirReimpressaoCCDEstorno() == 0)
            {  SWEDA_ImprimirTextoNaoFiscal("TEF/Estorno - Reimpressão (1ªVia)");
               SWEDA_FecharDocumento();
            }
             

// 10.2.3. Reimpressão do comprovante da operação!
            if (ECF.TEF.Emitido.Estado >= 1 && 
                ECF.TEF.Emitido.Estado <= 3 && 
                SWEDA_AbrirReimpressaoCCD() == 0)
            {  SWEDA_ImprimirTextoNaoFiscal("Reimpressão do comprovante de TEF (1ª via)");
               SWEDA_FecharDocumento ();
            }

            return TRUE;
         }

// 10.3. ESTORNO
         if (LOWORD(wParam) == IDC_TEFESTORNO)
         {  if (SWEDA_AbrirCCDEstorno() == 0) 
            {  SWEDA_ImprimirTextoNaoFiscal ("TEF/EStorno (1ª via)");
               SWEDA_FecharDocumento ();
            }
            return TRUE;
         }


///////////////////////////////////////////////////////////////////////////////////////
// 11. Informações gerais sobre o ECF

         if (LOWORD(wParam) == IDC_INFORMACOESECF)
         {
// 11.1. Cabeçalho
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

// Contadores e Totalizadores 
           sprintf (szMensagem + strlen (szMensagem), 
              "\r\n                     CONTADORES\r\n"
              "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" 
              "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" "%-45s %8s\r\n" 

              "\r\n                TOTALIZADORES FISCAIS\r\n"
              "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n"
              "%-31s %22s\r\n" "%-31s %22s\r\n" "%54s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n" "%-31s %22s\r\n",

// 11.2. Contadores
              "Contador de Reduções Z:", ECF.Contadores.CRZ,
              "Contador de Reinício de Operação: ", ECF.Contadores.CRO,
              "Geral de Operação Não-Fiscal: ", ECF.Contadores.GNF,
              "Comprovante de Crédito ou Débito: ", ECF.Contadores.CDC,
              "Geral Operação Não-Fiscal Cancelada: ", ECF.Contadores.NFC,
              "Geral de Relatório Gerencial: ", ECF.Contadores.GRG,
              "Contador de Cupom Fiscal: ", ECF.Contadores.CCF,
              "Contador de Fita-Detalhe: ", ECF.Contadores.CFD,
              "Cupom Fiscal Cancelado: ", ECF.Contadores.CFC,

// 11.3. Totalizadores 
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
      
// 11.4. ICMS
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
     
// 11.5. ISSQN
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

// 11.6. Nao-Tributados (F, I, N, FS, IS, NS)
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
        

// 11.7. Totalizadores Não-Fiscais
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

// 11.8. Relatório Gerencial
           if (ECF.Parametros.RG.Itens)
           {  sprintf (pszMensagem += strlen (pszMensagem),
                 "\r\n                 RELATÓRIO GERENCIAL\r\n"
                 "Nº %-47s CER\r\n", "Relatório");
              for (i = 0; i < ECF.Parametros.RG.Itens; i++)
                 sprintf (pszMensagem += strlen (pszMensagem),
                    "%-2d %-30s %20s\r\n", i+1, ECF.Parametros.RG.Item[i].Titulo, ECF.Contadores.CER[i]);
           }
     
// 11.9. Meios de Pagamento
           sprintf (pszMensagem += strlen (pszMensagem), 
              "\r\n                 MEIOS DE PAGAMENTO\r\n");
           for (i = 0; i < ECF.Parametros.MP.Itens; i++)
              sprintf (pszMensagem += strlen (pszMensagem), 
                 "%-2d %-30s %20s\r\n", i+1, ECF.Parametros.MP.Item[i].Denominacao, ECF.Totalizadores.MP[i]);
           sprintf (pszMensagem += strlen (pszMensagem), 
                 "\r\nTroco: %47s\r\n", ECF.Totalizadores.Troco);

// 11.10. Informações complementares...
           sprintf (pszMensagem += strlen (pszMensagem),
              "\r\n%-30s %23s\r\n" "%-30s %23s\r\n" "%s %s\r\n" 
              "%s VERSÃO: %s ECF: %s\r\n"
              "LJ: %s OPR: %s\r\n"
              "FAB: %s\r\n"
              , "Comprovante Não Emitido:", ECF.Contadores.NCN
              , "MFD:", ECF.MFD.NumeroSerial
// 11.11. Rodapé...
              , ECF.ECF.Marca , ECF.ECF.Modelo
              , ECF.ECF.Tipo, ECF.ECF.SoftwareBasico.Versao, ECF.Parametros.Caixa
              , ECF.Parametros.Loja, ECF.Indicadores.Operador 
              , ECF.ECF.NumeroSerie);
              
            SetWindowText (GetDlgItem(hDlg, IDC_INFOECF), szMensagem);
            UpdateWindow ((HWND) IDC_INFOECF);
            return TRUE;
         }

// 12. Leitura dos registros de redução da MF

		if (LOWORD(wParam) == IDOK || LOWORD(wParam) == ID_MEMORIAFISCAL) 
		{  if (SWEDA_ObterRegistroRZ (&RZ, sizeof (RZ), "9999") != 0)
           {  MessageBox (hDlg, ECF.Operacao.Erro.Descricao, "E R R O", MB_OK);
              break;
           }
           
		   sprintf (pszMensagem = szMensagem, 
              "Modelo:             %s\r\n"
              "FAB:                %s\r\n"
              "Tipo:               %s\r\n"
              "ECF:                %s\r\n\r\n"

              "Usuário Nº:         %d\r\n"
              "C.N.P.J.:           %s\r\n"
              "I.E.:               %s\r\n"
               , RZ.Modelo
               , RZ.FAB
               , RZ.Tipo
               , RZ.ECF
               , RZ.SequencialUsuario
               , RZ.CNPJ
               , RZ.IE);

           if (RZ.IM[0]) 
			   sprintf (pszMensagem += strlen (pszMensagem), 
                  "I.M.:               %s", RZ.IM);

		   sprintf (pszMensagem += strlen (pszMensagem), 
                  "MFD:                %s\r\n"
                  "GT:                 %s%s\r\n\r\n"
                  
                  "CRZ:                %s\r\n"
                  "COO:                %s\r\n"
                  "Emissão:            %s %s\r\n"
                  "Movimento do dia:   %s\r\n"
                  "COO inicial:        %s\r\n"
                  "CRO:                %s\r\n\r\n"

				  , RZ.MFD
				  , RZ.Moeda, RZ.GT.ValorAcumulado
				  , RZ.CRZ
                  , RZ.COO
				  , RZ.Data, RZ.Horario
				  , RZ.Dia
				  , RZ.COOi
				  , RZ.CRO);

            if (*RZ.RZf.COO)
			   sprintf (pszMensagem += strlen (pszMensagem), 
                  "Redução final\r\n"
                  "  CRZ:              %s\r\n"
                  "  COO:              %s\r\n"
                  "  Emissão:          %s %s\r\n"
                  "  Movimento do dia: %s\r\n"
                  "  COO inicial:      %s\r\n"
                  "  CRO:              %s\r\n\r\n"

                  , RZ.RZf.CRZ
  			      , RZ.RZf.COO
			      , RZ.RZf.Data, RZ.RZf.Horario
			      , RZ.RZf.Dia
			      , RZ.RZf.COOi   
			      , RZ.RZf.CRO);


		       sprintf (pszMensagem += strlen (pszMensagem), 
                  "Venda Líquida ICMS: %s%s\r\n"
                  "Venda Bruta ISSQN:  %s%s\r\n"
                  "Venda Líquida ICMS: %s%s\r\n"
                  "Venda Bruta ISSQN:  %s%s\r\n\r\n"
                  
                  "DT=desconto ICMS  DS=desconto ISSQN  AT=acréscimo ICMS\r\n"
                  "AS=acréscimo ISSQN  CT=canc. ICMS  CS=canc. ISSQN\r\n"
                  "ON=operação não-fiscal  VB=Venda Bruta Diária\r\n\r\n"
				     , RZ.Moeda, RZ.VLICMS
				     , RZ.Moeda, RZ.VBICMS
				     , RZ.Moeda, RZ.VLISSQN
				     , RZ.Moeda, RZ.VBISSQN);
				  
               for (j = 0, i = 1; i < RZ.Totalizadores; i++)
			   {  sprintf (s, "%s=%s%s  ", RZ.Totalizador[i]->Legenda , RZ.Moeda, RZ.Totalizador[i]->ValorAcumulado);
                  if ((j+strlen (s)) > 58)
				  {  j = 0;
				     strcat (pszMensagem, "\r\n");
				  }
				  strcat (pszMensagem, s);
  		          j += strlen (s);
			   }


            SetWindowText (GetDlgItem(hDlg, IDC_INFOECF), szMensagem);
            UpdateWindow ((HWND) IDC_INFOECF);
            return TRUE;
			
		}

// 13. Detecção do ECF
		if (LOWORD(wParam) == ID_DETECTARECF) 
      {  if (SWEDA_DetectarECF(0, &Porta, &Velocidade) == 0)
            MessageBox (0, "ECF não detectado, verifique a impressora!", "Detecção do ECF", MB_OK);
         else
         {  sprintf (szMensagem, 
                "ECF Detectado!\r\n\n"
                "Porta: %d\r\n" 
                "Velocidade %ld", Porta, Velocidade);
            MessageBox (0, szMensagem, "Detecção do ECF", MB_OK);
         }

      }

//  14. Caputra da Memória de Fita-Detalhe

		if (LOWORD(wParam) == ID_CAPTURARMFD) 
         if (SWEDA_CapturarDispositivo (1, opMostrarJanela | opAutoDetectarECF | opCancelamento, s, sizeof (s)) == 0)
         {  sprintf (szMensagem, "Memória de fita-detalhe transferida para o arquivo: %s", s);
            MessageBox (0, szMensagem, "CAPTURA", MB_OK);
         }


////////////////////////////////////////////////////////////////////////////////
// Fechamento da caixa de diálogo...        
			if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL) 
			{	EndDialog(hDlg, LOWORD(wParam));
            PostQuitMessage(0);
				return TRUE;
			}
			break;
	}
// WINAPI
   return FALSE;
}
