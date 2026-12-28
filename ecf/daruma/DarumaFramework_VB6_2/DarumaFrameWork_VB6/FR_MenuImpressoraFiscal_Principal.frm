VERSION 5.00
Begin VB.Form FR_MenuImpressoraFiscal_Principal 
   Caption         =   "DarumaFramework - ImpressoraFiscal"
   ClientHeight    =   5835
   ClientLeft      =   8145
   ClientTop       =   5925
   ClientWidth     =   12855
   LinkTopic       =   "FR_MenuImpressoraFiscal_Principal"
   ScaleHeight     =   5835
   ScaleWidth      =   12855
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   11280
      TabIndex        =   4
      Top             =   3480
      Width           =   1455
   End
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   0
      ScaleHeight     =   1665
      ScaleWidth      =   12825
      TabIndex        =   0
      Top             =   4080
      Width           =   12855
      Begin VB.Label LB_DLL_Dual 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   240
         TabIndex        =   2
         Top             =   840
         Width           =   3600
      End
      Begin VB.Label LB_INFiscal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Impressoras Fiscal"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3015
      End
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   9720
         Picture         =   "FR_MenuImpressoraFiscal_Principal.frx":0000
         Top             =   360
         Width           =   2790
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Duvidas? Ligue Gratuito! - 0800 770 33 20"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   240
      TabIndex        =   3
      Top             =   3720
      Width           =   5520
   End
   Begin VB.Menu mnuCupomFiscal 
      Caption         =   "Cupom Fiscal"
      Begin VB.Menu mnuAberturaCupom 
         Caption         =   "Abertura de Cupom"
         Index           =   0
         Begin VB.Menu mnuiCFAbrirPadrao_ECF_Daruma 
            Caption         =   "Método iCFAbrirPadrao_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFAbrir_ECF_Daruma 
            Caption         =   "Método iCFAbrir_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRegistroItem 
         Caption         =   "Registro de Item"
         Index           =   1
         Begin VB.Menu iCFVender_ECF_Daruma 
            Caption         =   "Método iCFVender_ECF_Daruma"
         End
         Begin VB.Menu iCFVenderSemDesc_ECF_Daruma 
            Caption         =   "Método iCFVenderSemDesc_ECF_Daruma"
         End
         Begin VB.Menu iCFVenderResumido_ECF_Daruma 
            Caption         =   "Método iCFVenderResumido_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuDescontoAcrescimoItemCupomFiscal 
         Caption         =   "Desconto ou Acréscimo em Item de Cupom Fiscal"
         Index           =   2
         Begin VB.Menu iCFLancarAcrescimoItem_ECF_Daruma 
            Caption         =   "Método iCFLancarAcrescimoItem_ECF_Daruma"
         End
         Begin VB.Menu iCFLancarDescontoItem_ECF_Daruma 
            Caption         =   "Método iCFLancarDescontoItem_ECF_Daruma"
         End
         Begin VB.Menu iCFLancarAcrescimoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCFLancarAcrescimoUltimoItem_ECF_Daruma"
         End
         Begin VB.Menu iCFLancarDescontoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCFLancarDescontoUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoTotalItemCupomFiscal 
         Caption         =   "Cancelamento Total de Item em Cupom Fiscal"
         Index           =   3
         Begin VB.Menu iCFCancelarItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFCancelarUltimoItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoParcialItemCupomFiscal 
         Caption         =   "Cancelamente Parcial de Item em Cupom Fiscal"
         Index           =   4
         Begin VB.Menu iCFCancelarItemParcial_ECF_Daruma 
            Caption         =   "Método iCFCancelarItemParcial_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFCancelarUltimoItemParcial_ECF_Daruma 
            Caption         =   "Método iCFCancelarUltimoItemParcial_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoAcrescimo 
         Caption         =   "Cancelamento de Acrescimo em Item"
         Begin VB.Menu mnuiCFCancelarAcrescimoItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarAcrescimoItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFCancelarArescimoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarArescimoUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoDesconto 
         Caption         =   "Cancelamento de Desconto em Item"
         Index           =   5
         Begin VB.Menu mnuiCFCancelarDescontoItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarDescontoItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFCancelarDescontoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCFCancelarDescontoUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuTotalizacaoCupomFiscalc 
         Caption         =   "Totalização de Cupom Fiscal"
         Index           =   6
         Begin VB.Menu mnuiCFTotalizarCupom_ECF_Daruma 
            Caption         =   "Método iCFTotalizarCupom_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFTotalizarCupomPadrao_ECF_Daruma 
            Caption         =   "Método iCFTotalizarCupomPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoDescAcrescSubtotalCupomFiscal 
         Caption         =   "Cancelamento Desconto e Acréscimo em Subtotal de Cupom Fiscal"
         Index           =   7
         Begin VB.Menu mnuiCFCancelarDescontoSubtotal_ECF_Daruma 
            Caption         =   "Método iCFCancelarDescontoSubtotal_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFCancelarAcrescimoSubtotal_ECF_Daruma 
            Caption         =   "Método iCFCancelarAcrescimoSubtotal_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuDescricaoMeioPagamento 
         Caption         =   "Descrição do Meio de Pagamento"
         Index           =   8
         Begin VB.Menu mnuiCFEfetuarPagamentoPadrao_ECF_Daruma 
            Caption         =   "Método iCFEfetuarPagamentoPadrao_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEfetuarPagamentoFormatado_ECF_Daruma 
            Caption         =   "Método iCFEfetuarPagamentoFormatado_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEfetuarPagamento_ECF_Daruma 
            Caption         =   "Método iCFEfetuarPagamento_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuEncerramentoCupomFiscal 
         Caption         =   "Encerramento de Cupom Fiscal"
         Index           =   9
         Begin VB.Menu mnuiCFEncerrarPadrao_ECF_Daruma 
            Caption         =   "Método iCFEncerrarPadrao_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEncerrarConfigMsg_ECF_Daruma 
            Caption         =   "Método iCFEncerrarConfigMsg_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEncerrar_ECF_Daruma 
            Caption         =   "Método iCFEncerrar_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEncerrarResumido_ECF_Daruma 
            Caption         =   "Método iCFEncerrarResumido_ECF_Daruma"
         End
         Begin VB.Menu mnuiCFEmitirCupomAdicional_ECF_Daruma 
            Caption         =   "Método iCFEmitirCupomAdicional_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCancelamentoCupomFiscal 
         Caption         =   "Cancelamento de Cupom Fiscal"
         Index           =   10
         Begin VB.Menu mnuiCFCancelar_ECF_Daruma 
            Caption         =   "Método iCFCancelar_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuIdentificaConsumidor 
         Caption         =   "Identificação Consumidor Rodapé do Cupom Fiscal"
         Index           =   11
         Begin VB.Menu mnuiCFIdentificarConsumidor_ECF_Daruma 
            Caption         =   "Método iCFIdentificarConsumidor_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCupomManiaRJ 
         Caption         =   "Cupom Mania para o estado do RJ"
         Index           =   12
         Begin VB.Menu total_iss_ultimocupom 
            Caption         =   "Total de ISS e ICMS contabilizado  último CF Mania"
         End
         Begin VB.Menu mnuConfiguração_Cupom_Mania 
            Caption         =   "Configuração Cupom Mania"
         End
      End
      Begin VB.Menu mnuEstornoPagamento 
         Caption         =   "Estorno Meio de Pagamento"
         Begin VB.Menu mnuiEstornarPagamento 
            Caption         =   "Método iEstornarPagamento_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuLeiDEOLHOnoImposto 
         Caption         =   "Lei DE OLHO no Imposto"
         Begin VB.Menu mnuconfCFNCM 
            Caption         =   "Método confCFNCM_ECF_Daruma"
         End
         Begin VB.Menu mnurCFVrImposto 
            Caption         =   "Método rCFVrImposto_ECF_Daruma"
         End
      End
      Begin VB.Menu Teste_de_Venda_de_Itens_Sem_Parar_Bufferizando 
         Caption         =   "Teste_de_Venda_de_Itens_Sem_Parar_Bufferizando"
      End
   End
   Begin VB.Menu mnuCCDTEF 
      Caption         =   "CCD-TEF"
      Begin VB.Menu mnuCCD 
         Caption         =   "Abertura CCD"
         Index           =   0
         Begin VB.Menu mnuiCCDAbrir_ECF_Daruma 
            Caption         =   "Método iCCDAbrir_ECF_Daruma"
         End
         Begin VB.Menu mnuiCCDAbrirSimplificado_ECF_Daruma 
            Caption         =   "Método iCCDAbrirSimplificado_ECF_Daruma"
         End
         Begin VB.Menu mnuiCCDAbrirPadrao_ECF_Daruma 
            Caption         =   "Método iCCDAbrirPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCCD 
         Caption         =   "Texto Imprimir"
         Index           =   1
         Begin VB.Menu mnuiCCDImprimirTexto_ECF_Daruma 
            Caption         =   "Método iCCDImprimirTexto_ECF_Daruma"
         End
         Begin VB.Menu mnuiCCDImprimirArquivo_ECF_Daruma 
            Caption         =   "Método iCCDImprimirArquivo_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCCD 
         Caption         =   "Encerrar CCD"
         Index           =   2
         Begin VB.Menu mnuiCCDFechar_ECF_Daruma 
            Caption         =   "Método iCCDFechar_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCCD 
         Caption         =   "Estorno CCD"
         Index           =   3
         Begin VB.Menu mnuiCCDAbrirEstorno_ECF_Daruma 
            Caption         =   "Método iCCDAbrirEstorno_ECF_Daruma"
         End
         Begin VB.Menu mnuiCCDEstornarPadrao_ECF_Daruma 
            Caption         =   "Método iCCDEstornarPadrao_ECF_Daruma"
         End
         Begin VB.Menu mnuiCCDEstornar_ECF_Daruma 
            Caption         =   "Método iCCDEstornar_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuCCD 
         Caption         =   "2ª Via do CCD"
         Index           =   4
         Begin VB.Menu iCCDSegundaVia_ECF_Daruma 
            Caption         =   "Método  iCCDSegundaVia_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuTEF 
         Caption         =   "TEF"
         Index           =   5
         Begin VB.Menu mnueTEF_EsperarArquivo_ECF_Daruma 
            Caption         =   "eTEF_EsperarArquivo_ECF_Daruma"
         End
         Begin VB.Menu mnueTEF_TravarTeclado_ECF_Daruma 
            Caption         =   "eTEF_TravarTeclado_ECF_Daruma"
         End
         Begin VB.Menu mnueTEF_SetarFoco_ECF_Daruma 
            Caption         =   "eTEF_SetarFoco_ECF_Daruma"
         End
         Begin VB.Menu mnuiTEF_ImprimirRespostaCartao_ECF_Daruma 
            Caption         =   "iTEF_ImprimirRespostaCartao_ECF_Daruma"
         End
         Begin VB.Menu mnuiTEF_ImprimirResposta_ECF_Daruma 
            Caption         =   "iTEF_ImprimirResposta_ECF_Daruma"
         End
         Begin VB.Menu mnuiTEF_Fechar_ECF_Daruma 
            Caption         =   "iTEF_Fechar_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu mnuComprovanteNaoFiscal 
      Caption         =   "Comprovante Não Fiscal"
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Abertura de Comprovante Não Fiscal"
         Index           =   0
         Begin VB.Menu iCNFAbrir_ECF_Daruma 
            Caption         =   "Método iCNFAbrir_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFAbrirPadrao_ECF_Daruma 
            Caption         =   "Método iCNFAbrirPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Recebimento de Itens"
         Index           =   1
         Begin VB.Menu iCNFReceber_ECF_Daruma 
            Caption         =   "Método iCNFReceber_ECF_Daruma"
         End
         Begin VB.Menu iCNFReceberSemDesc_ECF_Daruma 
            Caption         =   "Método iCNFReceberSemDesc_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Item"
         Index           =   2
         Begin VB.Menu iCNFCancelarItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFCancelarUltimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Acrescimo em Item"
         Index           =   3
         Begin VB.Menu mnuiCNFCancelarAcrescimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFCancelarAcrescimoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Desconto em Item"
         Index           =   4
         Begin VB.Menu mnuiCNFCancelarDescontoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarDescontoItem_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFCancelarDescontoUltimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarDescontoUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Totalização de CNF"
         Index           =   5
         Begin VB.Menu iCNFTotalizarComprovante_ECF_Daruma 
            Caption         =   "Método iCNFTotalizarComprovante_ECF_Daruma"
            Index           =   0
         End
         Begin VB.Menu mnuiCNFTotalizarComprovantePadrao_ECF_Daruma 
            Caption         =   "Método iCNFTotalizarComprovantePadrao_ECF_Daruma"
            Index           =   1
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Desconto e Acrescimo em Subtotal de CNF"
         Index           =   6
         Begin VB.Menu mnuiCNFCancelarAcrescimoSubtotal_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoSubtotal_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFCancelarDescontoSubtotal_ECF_Daruma 
            Caption         =   "Método iCNFCancelarDescontoSubtotal_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Descrição dos Meios de Pagamento de CNF"
         Index           =   7
         Begin VB.Menu iCNFEfetuarPagamento_ECF_Daruma 
            Caption         =   "Método iCNFEfetuarPagamento_ECF_Daruma"
         End
         Begin VB.Menu iCNFEfetuarPagamentoFormatado_ECF_Daruma 
            Caption         =   "Método iCNFEfetuarPagamentoFormatado_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFEfetuarPagamentoPadrao_ECF_Daruma 
            Caption         =   "Método iCNFEfetuarPagamentoPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Encerramento de CNF"
         Index           =   8
         Begin VB.Menu iCNFEncerrar_ECF_Daruma 
            Caption         =   "Método iCNFEncerrar_ECF_Daruma"
         End
         Begin VB.Menu mnuiCNFEncerrarPadrao_ECF_Daruma 
            Caption         =   "Método iCNFEncerrarPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de CNF"
         Index           =   9
         Begin VB.Menu mnuiCNFCancelar_ECF_Daruma 
            Caption         =   "Método iCNFCancelar_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu mnuRelatorioGerenc 
      Caption         =   "Relatório Gerencial"
      Begin VB.Menu mnuRelatorioGerencial 
         Caption         =   "Abertura Relatório Gerencial"
         Index           =   0
         Begin VB.Menu iRGAbrir_ECF_Daruma 
            Caption         =   "Método iRGAbrir_ECF_Daruma"
         End
         Begin VB.Menu iRGAbrirIndice_ECF_Daruma 
            Caption         =   "Método iRGAbrirIndice_ECF_Daruma"
         End
         Begin VB.Menu mnuiRGAbrirPadrao_ECF_Daruma 
            Caption         =   "Método iRGAbrirPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRelatorioGerencial 
         Caption         =   "Texto Impressão"
         Index           =   1
         Begin VB.Menu iRGImprimirTexto_ECF_Daruma 
            Caption         =   "Método iRGImprimirTexto_ECF_Daruma"
         End
         Begin VB.Menu mnuiRGImprimirArquivo_ECF_Daruma 
            Caption         =   "Método iRGImprimirArquivo_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRelatorioGerencial 
         Caption         =   "Encerramento Relatório Gerencial"
         Index           =   2
         Begin VB.Menu mnuiRGFechar_ECF_Daruma 
            Caption         =   "Método iRGFechar_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu mnuBilhetePassagem 
      Caption         =   "Bilhete de Passagem"
      Begin VB.Menu iCFBPAbrir_ECF_Daruma 
         Caption         =   "Método iCFBPAbrir_ECF_Daruma"
         Index           =   0
      End
      Begin VB.Menu iCFBPVender_ECF_Daruma 
         Caption         =   "Método iCFBPVender_ECF_Daruma"
         Index           =   1
      End
      Begin VB.Menu confCFBPProgramarUF_ECF_Daruma 
         Caption         =   "Método confCFBPProgramarUF_ECF_Daruma"
         Index           =   2
      End
   End
   Begin VB.Menu mnuRelatoriosFiscais 
      Caption         =   "RelatóriosFiscais"
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Leitura X"
         Index           =   0
         Begin VB.Menu mnuiLeituraX_ECF_Daruma 
            Caption         =   "Método iLeituraX_ECF_Daruma"
         End
         Begin VB.Menu rLeituraX_ECF_Daruma 
            Caption         =   "Método rLeituraX_ECF_Daruma"
         End
         Begin VB.Menu rLeituraXCustomizada_ECF_Daruma 
            Caption         =   "Método rLeituraXCustomizada_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Redução Z"
         Index           =   1
         Begin VB.Menu mnuiReducaoZ_ECF_Daruma 
            Caption         =   "iReducaoZ_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Sangria"
         Index           =   2
         Begin VB.Menu mnuiSangriaPadrao_ECF_Daruma 
            Caption         =   "Método iSangriaPadrao_ECF_Daruma"
         End
         Begin VB.Menu iSangria_ECF_Daruma 
            Caption         =   "Método iSangria_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Suprimento"
         Index           =   3
         Begin VB.Menu mnuiSuprimentoPadrao_ECF_Daruma 
            Caption         =   "Método iSuprimentoPadrao_ECF_Daruma"
         End
         Begin VB.Menu iSuprimento_ECF_Daruma 
            Caption         =   "Método iSuprimento_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Leitura da Memória Fiscal"
         Index           =   4
         Begin VB.Menu iMFLer_ECF_Daruma 
            Caption         =   "Método iMFLer_ECF_Daruma"
         End
         Begin VB.Menu iMFLerSerial_ECF_Daruma 
            Caption         =   "Método iMFLerSerial_ECF_Daruma"
         End
      End
      Begin VB.Menu RelatoriodeConfiguracao 
         Caption         =   "Relatório de Configuração"
         Begin VB.Menu mnuiRelatorioConfiguracao_ECF_Daruma 
            Caption         =   "Método iRelatorioConfiguracao_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu mnuProgramacaoECF 
      Caption         =   "Programação do ECF"
      Index           =   1
      Begin VB.Menu mnuProgECF 
         Caption         =   "ECF"
         Index           =   5
         Begin VB.Menu confCadastrarPadrao_ECF_Daruma 
            Caption         =   "Método confCadastrarPadrao_ECF_Daruma"
         End
         Begin VB.Menu confCadastrar_ECF_Daruma 
            Caption         =   "Método confCadastrar_ECF_Daruma"
         End
         Begin VB.Menu mnuconfIndiceCadastrar_ECF_Daruma 
            Caption         =   "Método confIndiceCadastrar_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuEspeciais 
         Caption         =   "Especiais"
         Index           =   6
         Begin VB.Menu mnueEnviarComando_ECF_Daruma 
            Caption         =   "Método eEnviarComando_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuHorario 
         Caption         =   "Horário de Verão"
         Index           =   7
         Begin VB.Menu mnuHorarioVeraoHabilitar 
            Caption         =   "Habilitar"
         End
         Begin VB.Menu mnuHorarioVeraoDesabilitar 
            Caption         =   "Desabilitar"
         End
      End
      Begin VB.Menu mnuprevenda 
         Caption         =   "Modo Pré-Venda"
         Index           =   8
         Begin VB.Menu mnuModoPreVendaHabilitar 
            Caption         =   "Habilitar"
         End
         Begin VB.Menu mnuModoPreVendaDesabilitar 
            Caption         =   "Desabilitar"
         End
      End
      Begin VB.Menu mnuavanco 
         Caption         =   "Avanço Papel"
         Index           =   9
         Begin VB.Menu confProgramarAvancoPapel_ECF_Daruma 
            Caption         =   "Método confProgramarAvancoPapel_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuLoja 
         Caption         =   "Loja"
         Index           =   10
         Begin VB.Menu confProgramarIDLoja_ECF_Daruma 
            Caption         =   "Método confProgramarIDLoja_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuOperador 
         Caption         =   "Operador"
         Index           =   11
         Begin VB.Menu confProgramarOperador_ECF_Daruma 
            Caption         =   "Método confProgramarOperador_ECF_Daruma"
         End
      End
   End
   Begin VB.Menu mnuRetornosStatusECF 
      Caption         =   "Retornos e Status do ECF"
   End
   Begin VB.Menu mnuGavetaAutenticaeOutr 
      Caption         =   "Gaveta, Autentica e Outros"
      Begin VB.Menu eAcionarGuilhotina_ECF_Daruma 
         Caption         =   "Método eAcionarGuilhotina_ECF_Daruma"
      End
      Begin VB.Menu mnueAbrirGaveta_ECF_Daruma 
         Caption         =   "Método eAbrirGaveta_ECF_Daruma"
      End
      Begin VB.Menu mnurStatusGaveta_ECF_Daruma 
         Caption         =   "Método rStatusGaveta_ECF_Daruma"
      End
      Begin VB.Menu mnueCarregarBitmapPromocional_ECF_Daruma 
         Caption         =   "Método eCarregarBitmapPromocional_ECF_Daruma"
      End
      Begin VB.Menu mnueSinalSonoro_ECF_Daruma 
         Caption         =   "Método eSinalSonoro_ECF_Daruma"
      End
   End
   Begin VB.Menu mnuCheque 
      Caption         =   "Cheque"
      Begin VB.Menu mnuiChequeImprimir_FS2100_Daruma 
         Caption         =   "Método iChequeImprimir_CHEQUE_Daruma"
      End
      Begin VB.Menu mnuiImprimirVertical_CHEQUE_Daruma 
         Caption         =   "Método iImprimirVertical_CHEQUE_Daruma"
      End
      Begin VB.Menu mnuimpremir_verso_cheque 
         Caption         =   "Método iImprimirVerso_CHEQUE_Daruma"
      End
      Begin VB.Menu mnuiAutenticar_CHEQUE_Daruma 
         Caption         =   "Método iAutenticar_CHEQUE_Daruma"
      End
      Begin VB.Menu mnuiAtributo_CHEQUE_Daruma 
         Caption         =   "Método iAtributo_CHEQUE_Daruma"
      End
      Begin VB.Menu mnuejetar_cheque 
         Caption         =   "Método eEjetarCheque_ECF_Daruma"
      End
      Begin VB.Menu mnuconfCorrigirGeometria_CHEQUE_Daruma 
         Caption         =   "Método confCorrigirGeometria_CHEQUE_Daruma"
      End
   End
   Begin VB.Menu mnuCodigoBarras 
      Caption         =   "Código de Barras"
   End
   Begin VB.Menu mnuRegistro 
      Caption         =   "Registry"
      Begin VB.Menu mnuRegistry 
         Caption         =   "Obter Valor Chave Registry"
         Index           =   0
         Begin VB.Menu mnuregRetornaValorChave_DarumaFramework 
            Caption         =   "Método regRetornaValorChave_DarumaFramework"
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "ECF"
         Index           =   4
         Begin VB.Menu regAlterarValor_ECF_Daruma 
            Caption         =   "Método regAlterarValor_ECF_Daruma"
            Index           =   0
         End
         Begin VB.Menu regCFCupomAdicionalDllConfig 
            Caption         =   "Método regCFCupomAdicionalDllConfig_ECF_Daruma"
         End
         Begin VB.Menu regSintegra_ECF_Daruma 
            Caption         =   "Método regSintegra_ECF_Daruma"
            Index           =   0
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "Especiais"
         Index           =   7
         Begin VB.Menu mnueDefinirProduto_Daruma 
            Caption         =   "Método eDefinirProduto_Daruma"
            Index           =   0
         End
      End
   End
   Begin VB.Menu mnuGeracaoArquivos 
      Caption         =   "Geração de Arquivos"
      Begin VB.Menu rGerarRelatorio_ECF_Daruma 
         Caption         =   "Método rGerarRelatorio_ECF_Daruma(MFD-PAF,MF-PAF, Nota Fiscais Estaduais e Sintegra)"
         Index           =   0
      End
      Begin VB.Menu rGerarRelatorioOffline_ECF_Daruma 
         Caption         =   "Método rGerarRelatorioOffline_ECF_Daruma(MFD-PAF,MF-PAF, Nota Fiscais Estaduais e Sintegra)"
         Index           =   1
      End
      Begin VB.Menu mnurGerarMapaResumo_ECF_Daruma 
         Caption         =   "Método rGerarMapaResumo_ECF_Daruma"
      End
      Begin VB.Menu OutrosMetodos 
         Caption         =   "Outros Métodos"
         Begin VB.Menu mnurGerarEspelhoMFD_ECF_Daruma 
            Caption         =   "Método rGerarEspelhoMFD_ECF_Daruma"
         End
         Begin VB.Menu mnurGerarMFD_ECF_Daruma 
            Caption         =   "Método rGerarMFD_ECF_Daruma"
            Index           =   2
         End
         Begin VB.Menu mnurGerarMF_ECF_Daruma 
            Caption         =   "Método rGerarMF_ECF_Daruma"
            Index           =   3
         End
         Begin VB.Menu mnurGerarTDM_ECF_Daruma 
            Caption         =   "Método rGerarTDM_ECF_Daruma"
            Index           =   4
         End
         Begin VB.Menu mnurGerarSPED_ECF_Daruma 
            Caption         =   "Método rGerarSPED_ECF_Daruma"
            Index           =   5
         End
         Begin VB.Menu mnurGerarSINTEGRA_ECF_Daruma 
            Caption         =   "Método rGerarSINTEGRA_ECF_Daruma"
            Index           =   6
         End
         Begin VB.Menu mnurGerarNFP_ECF_Daruma 
            Caption         =   "Método rGerarNFP_ECF_Daruma"
            Index           =   7
         End
      End
      Begin VB.Menu rEfetuarDownloadMF_ECF_Daruma 
         Caption         =   "Método rEfetuarDownloadMF_ECF_Daruma"
      End
      Begin VB.Menu rEfetuarDownloadMFD_ECF_Daruma 
         Caption         =   "Método rEfetuarDownloadMFD_ECF_Daruma"
      End
   End
   Begin VB.Menu mnuPAFECF 
      Caption         =   "PAF-ECF"
      Begin VB.Menu rCalcularMD5_ECF_Daruma 
         Caption         =   "Método rCalcularMD5_ECF_Daruma"
         Index           =   0
      End
      Begin VB.Menu rAssinarRSA_ECF_Daruma 
         Caption         =   "Método rAssinarRSA_ECF_Daruma"
         Index           =   1
      End
      Begin VB.Menu mnurRetornarGTCodificado_ECF_Daruma 
         Caption         =   "Método rRetornarGTCodificado_ECF_Daruma"
         Index           =   2
      End
      Begin VB.Menu mnurVerificarGTCodificado_ECF_Daruma 
         Caption         =   "Método rVerificarGTCodificado_ECF_Daruma"
         Index           =   3
      End
      Begin VB.Menu mnurRetornarNumeroSerieCodificado_ECF_Daruma 
         Caption         =   "Método rRetornarNumeroSerieCodificado_ECF_Daruma"
         Index           =   4
      End
      Begin VB.Menu mnurVerificarNumeroSerieCodificado_ECF_Daruma 
         Caption         =   "Método rVerificarNumeroSerieCodificado_ECF_Daruma"
         Index           =   5
      End
      Begin VB.Menu mnurCodigoModeloFiscal_ECF_Daruma 
         Caption         =   "Método rCodigoModeloFiscal_ECF_Daruma"
         Index           =   6
      End
      Begin VB.Menu mnueRSAAssinarArquivos_ECF_Daruma 
         Caption         =   "Método eRSAAssinarArquivos_ECF_Daruma"
         Index           =   7
      End
      Begin VB.Menu mnurRSAChavePublica_ECF_Daruma 
         Caption         =   "Método rRSAChavePublica_ECF_Daruma"
         Index           =   8
      End
      Begin VB.Menu mnueMemoriaFiscal_ECF_Daruma 
         Caption         =   "Método eMemoriaFiscal_ECF_Daruma"
         Index           =   9
      End
      Begin VB.Menu Metodos_PAF 
         Caption         =   "Métodos PAF"
      End
   End
   Begin VB.Menu mnuMenuFiscal 
      Caption         =   "Menu Fiscal"
      Begin VB.Menu LX 
         Caption         =   "LX"
         Index           =   0
      End
      Begin VB.Menu LMFC 
         Caption         =   "LMFC"
         Index           =   1
      End
      Begin VB.Menu LMFS 
         Caption         =   "LMFS"
         Index           =   2
      End
      Begin VB.Menu Espelho_MFD 
         Caption         =   "Espelho MFD"
         Index           =   3
      End
      Begin VB.Menu Arq_MFD 
         Caption         =   "Arq. MFD"
         Index           =   4
      End
      Begin VB.Menu Tab_Prod 
         Caption         =   "Tab. Prod"
         Index           =   5
      End
      Begin VB.Menu Estoque 
         Caption         =   "Estoque"
         Index           =   6
      End
      Begin VB.Menu Movimento_por_ECF 
         Caption         =   "Movimento por ECF"
         Index           =   7
      End
      Begin VB.Menu Meios_de_Pagto 
         Caption         =   "Meios de Pagto"
         Index           =   8
      End
      Begin VB.Menu Vendas_do_Período 
         Caption         =   "Vendas do Período"
         Index           =   9
      End
      Begin VB.Menu Identificação_do_PAFECF 
         Caption         =   "Identificação do PAF-ECF"
         Index           =   10
      End
      Begin VB.Menu Tab_Indice_Tecnico_Produção 
         Caption         =   "Tab. Indice Tecnico Produção"
         Index           =   16
      End
      Begin VB.Menu DAV_Emitidos 
         Caption         =   "DAV Emitidos"
         Index           =   11
      End
      Begin VB.Menu Encerrantes 
         Caption         =   "Encerrantes"
         Index           =   12
      End
      Begin VB.Menu Transf_Mesas 
         Caption         =   "Transf. Mesas"
         Index           =   13
      End
      Begin VB.Menu Mesas_Abertas 
         Caption         =   "Mesas Abertas"
         Index           =   14
      End
      Begin VB.Menu Manifesto_Fiscal_de_Viagem 
         Caption         =   "Manifesto Fiscal de Viagem"
         Index           =   15
      End
   End
   Begin VB.Menu mnuExemplosGeral 
      Caption         =   "Extras"
      Index           =   1
      Begin VB.Menu Teste_de_Consumo_de_MFD 
         Caption         =   "Teste de Consumo de MFD"
         Index           =   0
      End
      Begin VB.Menu PreVenda 
         Caption         =   "Pré Venda"
      End
   End
   Begin VB.Menu WebService 
      Caption         =   "WebService"
      Begin VB.Menu mnueWsStatus_ECF_Daruma 
         Caption         =   "Método eWsStatus_ECF_Daruma"
      End
      Begin VB.Menu eWSsEnviarCupom_ECF_Daruma 
         Caption         =   "Método eWSsEnviarCupom_ECF_Daruma"
      End
   End
   Begin VB.Menu LeiDEOLHOnoImposto 
      Caption         =   "Lei DE OLHO no Imposto"
      Begin VB.Menu confCFNCM_ECF_Daruma 
         Caption         =   "Método  confCFNCM_ECF_Daruma"
      End
      Begin VB.Menu mnurCFVrImposto_ECF_Daruma 
         Caption         =   "Método  rCFVrImposto_ECF_Daruma"
      End
   End
End
Attribute VB_Name = "FR_MenuImpressoraFiscal_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Arq_MFD_Click(Index As Integer)
FR_FISCAL_rGerarMFD_ECF_Daruma.Show
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()
Unload Me

End Sub

Private Sub confCadastrar_ECF_Daruma_Click()
FR_FISCAL_confCadastrar_ECF_Daruma.Show
End Sub

Private Sub confCadastrarPadrao_ECF_Daruma_Click()
FR_FISCAL_confCadastrarPadrao_ECF_Daruma.Show
End Sub

Private Sub confCFBPProgramarUF_ECF_Daruma_Click(Index As Integer)
Dim Str_Texto As String
    
    Str_Texto = Space(2)

    Str_Texto = InputBox("Digite a UF Desejada:", "DarumaFramework", "SP")
      If (Str_Texto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
        iRetorno = confCFBPProgramarUF_ECF_Daruma(Str_Texto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub


Private Sub confCFNCM_ECF_Daruma_Click()
FR_FISCAL_confCFNCM_ECF_Daruma.Show
End Sub

Private Sub confProgramarAvancoPapel_ECF_Daruma_Click()
FR_FISCAL_confProgramarAvancoPapel_ECF_Daruma.Show
End Sub

Private Sub confProgramarIDLoja_ECF_Daruma_Click()
 Dim Str_Texto As String
 
    Str_Texto = InputBox("Identifique a loja:", "DarumaFramework", "Loja01")
      If (Str_Texto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
        'iRetorno = confProgramarIDLoja_ECF_Daruma(Str_Texto)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
        
End Sub

Private Sub confProgramarOperador_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Identifique o Operador:", "DarumaFramework", "Operador01")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         'iRetorno = confProgramarOperador_ECF_Daruma(boTexto)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If

End Sub

Private Sub Cupom_Fiscal_Completo_Click(Index As Integer)

End Sub

Private Sub Cupom_Fiscal_PreVenda_Click(Index As Integer)
Dim x, y, z, inte_preco As Integer
Dim str_aliquota, str_produto, str_preco, str_codigo As String

str_aliquota = "II"
str_produto = "Item Teste"
inte_preco = 100
str_codigo = "1234567891"




iRetorno = iCFAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


    'For y = 0 To y = 10
    

  
    
   
   ' Loop

iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

iRetorno = iCFEncerrarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub


Private Sub DAV_Emitidos_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub eAcionarGuilhotina_ECF_Daruma_Click()
FR_FISCAL_eAcionarGuilhotina_ECF_Daruma.Show
End Sub


Private Sub Encerrantes_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub ePAFCadastrar_ECF_Daruma_Click()
Dim Str_Arquivo As String
Dim Str_Chave As String
Dim Str_Caminho As String
Dim Str_Numserie, Str_GT As String

Str_Numserie = Space(21)

Str_GT = Space(18)


    
    Str_Arquivo = InputBox("Patch do arquivo PAF e ser cadastrado:", "Método confModoPAF_ECF_Daruma", "c:\PAF.txt")
    Str_Chave = InputBox("Chave para o Modo PAF:", "Método confModoPAF_ECF_Daruma", "123")
    Str_Caminho = InputBox("Caminho do Arquivo:", "Método confModoPAF_ECF_Daruma", "C:\PAF.DFW")
    
    iRetorno = rRetornarInformacao_ECF_Daruma("78", Str_Numserie)
    
    If (iRetorno <> 1) Then
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    Else
    
        iRetorno = rRetornarInformacao_ECF_Daruma("1", Str_GT)
        If (iRetorno <> 1) Then
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
        
    
            If (Str_Ativo = "") Or (Str_Chave = "") Or (Str_Caminho = "") Then
                MsgBox ("Cancelado pelo usuario.")
                Stop
            Else
                iRetorno = ePAFCadastrar_ECF_Daruma(Str_Arquivo, Str_Chave, Str_Numserie, Str_GT)
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
            End If
        End If
    End If
   
End Sub

Private Sub ePAFValidarDados_ECF_Daruma_Click()
Dim Str_Nomeaquivo, Str_Numserie, Str_GT, Str_Chave As String

Str_Nomearquivo = InputBox("DarumaFramework", "Digite o caminho e nome do arquivo onde os dados então gravados:", "c:\PAF.txt")
Str_Numserie = InputBox("DarumaFramework", "Número de série da impressora fiscal", "DR0000000000000")
Str_GT = InputBox("DarumaFramework", "GT atual da impressora fiscal", 741239)
Str_Chave = "1234"

iRetorno = ePAFValidarDados_ECF_Daruma(Str_Nomearquivo, Str_Chave, Str_Numserie, Str_GT)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


End Sub

Private Sub Espelho_MFD_Click(Index As Integer)
FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.Show
End Sub

Private Sub Estoque_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub eWSsEnviarCupom_ECF_Daruma_Click()
FR_FISCAL_eWSsEnviarCupom_ECF_Daruma.Show
End Sub


Private Sub exemploCCDCompleto_Click()
FR_FISCAL_CCDCompleto.Show
End Sub


Private Sub iCCDSegundaVia_ECF_Daruma_Click()
iRetorno = iCCDSegundaVia_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub iCFBPAbrir_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_iCFBPAbrir_ECF_Daruma.Show
End Sub

Private Sub iCFBPVender_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_iCFBPVender_ECF_Daruma.Show
End Sub


Private Sub iCFCancelarItem_ECF_Daruma_Click()
FR_FISCAL_iCFCancelarItem.Show
End Sub

Private Sub iCFCancelarItemParcial_ECF_Daruma_Click()
FR_FISCAL_iCFCancelarItemParcial_ECF_Daruma.Show

End Sub

Private Sub iCFLancarAcrescimoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarAcrescimoItem_ECF_Daruma.Show
End Sub

Private Sub iCFLancarAcrescimoUltimoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA.Show
End Sub

Private Sub iCFLancarDescontoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarDescontoItem_ECF_Daruma.Show
End Sub

Private Sub iCFLancarDescontoUltimoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarDescontoUltimoItem_ECF_Daruma.Show
End Sub

Private Sub iCFVender_ECF_Daruma_Click()
FR_FISCAL_iCFVender_ECF_Daruma.Show

End Sub

Private Sub iCFVenderResumido_ECF_Daruma_Click()
FR_FISCAL_iCFVenderResumido_ECF_Daruma.Show
End Sub

Private Sub iCFVenderSemDesc_ECF_Daruma_Click()
FR_FISCAL_iCFVenderSemDesc_ECF_DAruma.Show
End Sub


Private Sub iCNFAbrir_ECF_Daruma_Click()
FR_FISCAL_iCNFAbrir_ECF_Daruma.Show
End Sub

Private Sub iCNFCancelarItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarItem_ECF_Daruma.Show
End Sub

Private Sub iCNFEfetuarPagamento_ECF_Daruma_Click()
FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma.Show
End Sub

Private Sub iCNFEfetuarPagamentoFormatado_ECF_Daruma_Click()
FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma.Show
End Sub

Private Sub iCNFEncerrar_ECF_Daruma_Click()
FR_FISCAL_iCNFEncerrar_ECF_Daruma.Show
End Sub

Private Sub iCNFReceber_ECF_Daruma_Click()
FR_FISCAL_iCNFReceber_ECF_Daruma.Show
End Sub

Private Sub iCNFReceberSemDesc_ECF_Daruma_Click()
FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma.Show
End Sub

Private Sub iCNFTotalizarComprovante_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma.Show
End Sub

Private Sub Identificação_do_PAFECF_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub



Private Sub iMFLer_ECF_Daruma_Click()
FR_FISCAL_iMFLer_ECF_Daruma.Show
End Sub

Private Sub iMFLerSerial_ECF_Daruma_Click()
FR_FISCAL_iMFLerSerial_ECF_Daruma.Show
End Sub


Private Sub iRGAbrir_ECF_Daruma_Click()
FR_FISCAL_iRGAbrir_ECF_Daruma.Show
End Sub

Private Sub iRGAbrirIndice_ECF_Daruma_Click()
FR_FISCAL_iRGAbrirIndice_ECF_Daruma.Show
End Sub

Private Sub iRGImprimirTexto_ECF_Daruma_Click()
FR_FISCAL_iRGImprimirTexto_ECF_Daruma.Show
End Sub

Private Sub iSangria_ECF_Daruma_Click()
FR_FISCAL_iSangria_ECF_Daruma.Show
End Sub

Private Sub iSuprimento_ECF_Daruma_Click()
FR_FISCAL_iSuprimento_ECF_Daruma.Show
End Sub

Private Sub lblporta_Click()

End Sub

Private Sub lblvelocidade_Click()

End Sub

Private Sub lbldataecf_Click()
End Sub

Private Sub LMFC_Click(Index As Integer)
FR_FISCAL_eMemoriaFiscal_ECF_Daruma.Show
End Sub

Private Sub LMFS_Click(Index As Integer)
FR_FISCAL_eMemoriaFiscal_ECF_Daruma.Show
End Sub

Private Sub LX_Click(Index As Integer)
iRetorno = iLeituraX_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub Manifesto_Fiscal_de_Viagem_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Meios_de_Pagto_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Mesas_Abertas_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Metodos_PAF_Click()
FR_FISCAL_MetodosPAF.Show (1)

End Sub

Private Sub mnuCodigoBarras_Click()
FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma.Show
End Sub

Private Sub mnuconfCFNCM_Click()
FR_FISCAL_confCFNCM_ECF_Daruma.Show
End Sub

Private Sub mnuconfCorrigirGeometria_CHEQUE_Daruma_Click()
FR_FISCAL_confCorrigirGeometria_CHEQUE_Daruma.Show
End Sub

Private Sub mnuConfiguração_Cupom_Mania_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Entre com o Valor da chave:", "DarumaFramework", "1")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma("ECF\CF\CupomMania", boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If

End Sub

Private Sub mnuconfModoPAF_ECF_Daruma_Click(Index As Integer)
Dim Str_Ativo As String
Dim Str_Chave As String
Dim Str_Caminho As String
    
    Str_Ativo = InputBox("Ativar Modo PAF:", "Método confModoPAF_ECF_Daruma", "1")
    Str_Chave = InputBox("Chave para o Modo PAF:", "Método confModoPAF_ECF_Daruma", "123")
    Str_Caminho = InputBox("Caminho do Arquivo:", "Método confModoPAF_ECF_Daruma", "C:\PAF.DFW")
    
    If (Str_Ativo = "") Or (Str_Chave = "") Or (Str_Caminho = "") Then
        MsgBox ("Cancelado pelo usuario.")
        Stop
    Else
        iRetorno = confModoPAF_ECF_Daruma(Str_Ativo, Str_Chave, Str_Caminho)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    End If
    
End Sub

Private Sub mnuconfIndiceCadastrar_ECF_Daruma_Click()
FR_FISCAL_confIndiceCadastrar_ECF_Daruma.Show
End Sub

Private Sub mnueAbrirGaveta_ECF_Daruma_Click()
iRetorno = eAbrirGaveta_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnueAguardarCompactacao_ECF_Daruma_Click(Index As Integer)

iRetorno = eAguardarCompactacao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnueCarregarBitmapPromocional_ECF_Daruma_Click()
FR_FISCAL_eCarregarBitmapPromocional_ECF_Daruma.Show
End Sub

Private Sub mnueDefinirModoRegistro_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
 
    Str_Valor_Produto_Chave = InputBox("Entre com modo Registro:", "Daruma Framework", "1")

      If (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
      Else
         iRetorno = eDefinirModoRegistro_Daruma(Str_Valor_Produto_Chave)
         DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub

Private Sub mnueDefinirProduto_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String


  Str_Valor_Produto_Chave = InputBox("Entre com o Produto:", "Daruma Framework", "ECF")

      If (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eDefinirProduto_Daruma(Str_Valor_Produto_Chave)
         DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuejetar_cheque_Click()
iRetorno = eEjetarCheque_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnueMemoriaFiscal_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_eMemoriaFiscal_ECF_Daruma.Show
End Sub

Private Sub mnueRetornarAviso_ECF_Daruma_Click(Index As Integer)

    iRetorno = eRetornarAviso_ECF_Daruma()
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnueRetornarErro_ECF_Daruma_Click(Index As Integer)

iRetorno = eRetornarErro_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnueRSAAssinarArquivos_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_eRSAAssinarArquivos_ECF_Daruma.Show
End Sub

Private Sub mnueSinalSonoro_ECF_Daruma_Click()
Dim sNumeroBeep As String
sNumeroBeep = InputBox("Informe o número de 'beeps' desejado:", "Daruma Framework", "3")

iRetorno = eSinalSonoro_ECF_Daruma(sNumeroBeep)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnueTEF_EsperarArquivo_ECF_Daruma_Click()
FR_FISCAL_eTEF_EsperarArquivo_ECF_Daruma.Show
End Sub

Private Sub mnueTEF_SetarFoco_ECF_Daruma_Click()
Dim boTexto As String

    boTexto = Space(300)
    boTexto = InputBox("Entre com o titulo da chave que deseja setar o foco: ", "DarumaFramework", "")
        
      If boTexto = "" Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
      Else
        iRetorno = eTEF_SetarFoco_ECF_Daruma(boTexto)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
          
End Sub

Private Sub mnueTEF_TravarTeclado_ECF_Daruma_Click()
        MsgBox ("Seu Teclado Ficara Travado por 5 segundos Pressione OK para começar!!!")
        iRetorno = eTEF_TravarTeclado_ECF_Daruma(True)
        Sleep 5000
        iRetorno = eTEF_TravarTeclado_ECF_Daruma(False)
        MsgBox ("Seu Teclado foi Destravado!!!")
End Sub


Private Sub mnueWsStatus_ECF_Daruma_Click()
Dim iRespostaWS As Integer
iRetorno = eWsStatus_ECF_Daruma(iRespostaWS)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
MsgBox "Retorno: " + CStr(iRespostaWS), vbInformation, "Daruma DLL Framework"
End Sub


Private Sub mnuExemplos_Click(Index As Integer)
FR_FISCAL_ExemploCupomFiscal.Show
End Sub

Private Sub mnuHorarioVeraoDesabilitar_Click()
    iRetorno = confDesabilitarHorarioVerao_ECF_Daruma()
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuHorarioVeraoHabilitar_Click()
 iRetorno = confHabilitarHorarioVerao_ECF_Daruma()
 DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiAtributo_CHEQUE_Daruma_Click()
Dim sModo As String
sModo = InputBox("Informe: '0'Modo normal, '1'Impressão do texto em negrito, '2'Impressão do texto em modo enfatizado:", "Daruma Framework", "0")

iRetorno = iAtributo_CHEQUE_Daruma(sModo)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiAutenticar_CHEQUE_Daruma_Click()
Dim sPosicao As String
sPosicao = InputBox("Informe:'E' para autenticação no lado esquerdo, 'D' para autenticação no lado direito ou 'F' para autenticação frontal: ", "Daruma Framework", "E")
Dim sTexto As String
sTexto = InputBox("Informe o texto:", "Daruma Framework", "Texto que será impresso na autenticação")

iRetorno = iAutenticar_CHEQUE_Daruma(sPosicao, sTexto)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCCDAbrir_ECF_Daruma_Click()
FR_FISCAL_iCCDAbrir_ECF_Daruma.Show
End Sub

Private Sub mnuiCCDAbrirEstorno_ECF_Daruma_Click()
FR_FISCAL_iCCDAbrirEstorno_ECF_Daruma.Show
End Sub

Private Sub mnuiCCDAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCCDAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCCDAbrirSimplificado_ECF_Daruma_Click()
FR_FISCAL_iCCDAbrirSimplificado_ECF_Daruma.Show
End Sub


Private Sub mnuiCCDEstornar_ECF_Daruma_Click()
FR_FISCAL_iCCDEstornar_ECF_Daruma.Show
End Sub

Private Sub mnuiCCDEstornarPadrao_ECF_Daruma_Click()
iRetorno = iCCDEstornarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCCDFechar_ECF_Daruma_Click()
 iRetorno = iCCDFechar_ECF_Daruma()
 DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCCDImprimirArquivo_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Entre com o Caminho do Arquivo:", "DarumaFramework", "C:\INTPOS.001")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = iCCDImprimirArquivo_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuiCCDImprimirTexto_ECF_Daruma_Click()
FR_FISCAL_iCCDImprimirTexto_ECF_Daruma.Show
End Sub

Private Sub mnuiCFAbrir_ECF_Daruma_Click()
FR_FISCAL_iCFAbrir_ECF_Daruma.Show
End Sub

Private Sub mnuiCFAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCFAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelar_ECF_Daruma_Click()
iRetorno = iCFCancelar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelarAcrescimoItem_ECF_Daruma_Click()
Dim boTexto As String
Dim boRetorno As Boolean

boRetorno = True
boTexto = InputBox("Digite a o Numero do Item a Ser Cancelado o Acrescimo:", "DarumaFramework", "001")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = iCFCancelarAcrescimoItem_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuiCFCancelarAcrescimoSubtotal_ECF_Daruma_Click()

iRetorno = iCFCancelarAcrescimoSubtotal_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnuiCFCancelarArescimoUltimoItem_ECF_Daruma_Click()
iRetorno = iCFCancelarAcrescimoUltimoItem_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelarDescontoItem_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Digite a o Numero do Item a Ser Cancelado o Desconto:", "DarumaFramework", "001")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = iCFCancelarDescontoItem_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuiCFCancelarDescontoSubtotal_ECF_Daruma_Click()
iRetorno = iCFCancelarDescontoSubtotal_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelarDescontoUltimoItem_ECF_Daruma_Click()
iRetorno = iCFCancelarDescontoUltimoItem_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelarUltimoItem_ECF_Daruma_Click()
iRetorno = iCFCancelarUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFCancelarUltimoItemParcial_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Digite a Quantidade a Ser Cancelada:", "DarumaFramework", "1,000")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = iCFCancelarUltimoItemParcial_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuiCFEfetuarPagamento_ECF_Daruma_Click()
FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEfetuarPagamentoFormatado_ECF_Daruma_Click()
FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEfetuarPagamentoPadrao_ECF_Daruma_Click()
iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFEmitirCupomAdicional_ECF_Daruma_Click()
iRetorno = iCFEmitirCupomAdicional_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFEncerrar_ECF_Daruma_Click()
FR_FISCAL_iCFEncerrar_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEncerrarConfigMsg_ECF_Daruma_Click()
FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma.Show

End Sub

Private Sub mnuiCFEncerrarPadrao_ECF_Daruma_Click()
iRetorno = iCFEncerrarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFEncerrarResumido_ECF_Daruma_Click()
iRetorno = iCFEncerrarResumido_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCFIdentificarConsumidor_ECF_Daruma_Click()
FR_FISCAL_iCFIdentificarConsumidor_ECF_Daruma.Show
End Sub

Private Sub mnuiCFTotalizarCupom_ECF_Daruma_Click()
Dim boTexto, boTexto1 As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Informe o Tipo do Acresc./Desconto", "DarumaFramework", "D$")
  boTexto1 = InputBox("Informe o Valor do Acresc./Desconto", "DarumaFramework", "0,01")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = iCFTotalizarCupom_ECF_Daruma(boTexto, boTexto1)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuiCFTotalizarCupomPadrao_ECF_Daruma_Click()
iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiChequeImprimir_FS2100_Daruma_Click()
FR_FISCAL_iImprimir_CHEQUE_Daruma.Show
End Sub

Private Sub mnuiCNFAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCNFAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelar_ECF_Daruma_Click()
iRetorno = iCNFCancelar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelarAcrescimoItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarAcrescimoItem_ECF_Daruma.Show
End Sub

Private Sub mnuiCNFCancelarAcrescimoSubtotal_ECF_Daruma_Click()
iRetorno = iCNFCancelarAcrescimoSubtotal_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelarAcrescimoUltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarAcrescimoUltimoItem_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelarDescontoItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarDescontoItem_ECF_Daruma.Show
End Sub

Private Sub mnuiCNFCancelarDescontoSubtotal_ECF_Daruma_Click()
iRetorno = iCNFCancelarDescontoSubtotal_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelarDescontoUltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarDescontoUltimoItem_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFCancelarUltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarUltimoItem_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFEfetuarPagamentoPadrao_ECF_Daruma_Click()
iRetorno = iCNFEfetuarPagamentoPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFEncerrarPadrao_ECF_Daruma_Click()
iRetorno = iCNFEncerrarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiCNFTotalizarComprovantePadrao_ECF_Daruma_Click(Index As Integer)
iRetorno = iCNFTotalizarComprovantePadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiEstornarPagamento_Click()
FR_FISCAL_ iEstornarPagamento_ECF_Daruma.Show
End Sub

Private Sub mnuiImprimirVertical_CHEQUE_Daruma_Click()
FR_FISCAL_iImprimirVertical_CHEQUE_Daruma.Show
End Sub

Private Sub mnuiLeituraX_ECF_Daruma_Click()
iRetorno = iLeituraX_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuimpremir_verso_cheque_Click()
FR_FISCAL_iImprimirVerso_CHEQUE_Daruma.Show
End Sub

Private Sub mnuiReducaoZ_ECF_Daruma_Click()
iRetorno = iReducaoZ_ECF_Daruma("", "")
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiRelatorioConfiguracao_ECF_Daruma_Click()
iRetorno = iRelatorioConfiguracao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiRGAbrirPadrao_ECF_Daruma_Click()
iRetorno = iRGAbrirPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiRGFechar_ECF_Daruma_Click()
iRetono = iRGFechar_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiRGImprimirArquivo_ECF_Daruma_Click()
Dim Str_Local As String
Str_Local = InputBox("Informe o caminho do arquivo:", "Daruma Framework", "C:\Arquivo.txt")

iRetorno = iRGImprimirArquivo_ECF_Daruma(Str_Local)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiSangriaPadrao_ECF_Daruma_Click()
iRetorno = iSangriaPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiSuprimentoPadrao_ECF_Daruma_Click()
iRetorno = iSuprimentoPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiTEF_Fechar_ECF_Daruma_Click()
iRetorno = iTEF_Fechar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuiTEF_ImprimirResposta_ECF_Daruma_Click()
FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma.Show
End Sub

Private Sub mnuiTEF_ImprimirRespostaCartao_ECF_Daruma_Click()
FR_FISCAL_iTEF_ImprimirRespostaCartao_ECF_Daruma.Show
End Sub

Private Sub mnuModoPreVendaDesabilitar_Click()
    iRetorno = confDesabilitarModoPreVenda_ECF_Daruma()
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnuModoPreVendaHabilitar_Click()
    iRetorno = confHabilitarModoPreVenda_ECF_Daruma()
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub mnurCFVrImposto_Click()
Dim sNumeroItem As String
Dim sVrImposto As String

sVrImposto = Space(14)
sNumeroItem = InputBox("Informe o numero do item do qual quer receber os dados:(Caso item = 0 retornará o total)", "Daruma Framework", "0")
If (sNumeroItem = "") Then
    MsgBox "Operação Cancelada", vbInformation, "Daruma DLL Framework"
Else
iRetorno = rCFVrImposto_ECF_Daruma(sNumeroItem, sVrImposto)
MsgBox sVrImposto, vbInformation, "Daruma DLL Framework"
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End If
End Sub

Private Sub mnurCFVrImposto_ECF_Daruma_Click()
Dim sNumeroItem As String
Dim sVrImposto As String

sVrImposto = Space(14)
sNumeroItem = InputBox("Informe o numero do item do qual quer receber os dados:(Caso item = 0 retornará o total)", "Daruma Framework", "0")
If (sNumeroItem = "") Then
    MsgBox "Operação Cancelada", vbInformation, "Daruma DLL Framework"
Else
iRetorno = rCFVrImposto_ECF_Daruma(sNumeroItem, sVrImposto)
MsgBox sVrImposto, vbInformation, "Daruma DLL Framework"
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End If
End Sub

Private Sub mnurCodigoModeloFiscal_ECF_Daruma_Click(Index As Integer)
Dim str_codigo As String

    str_codigo = Space(6)
    
    iRetorno = rCodigoModeloFiscal_ECF_Daruma(str_codigo)
    MsgBox (str_codigo)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub mnuregRetornaValorChave_DarumaFramework_Click()
Dim Str_Valor As String
Dim str_produto As String
Dim Str_Chave As String
Dim boRetorno As Boolean
 
 Str_Valor = Space(200)

  str_produto = InputBox("Entre com o Produto:", "DarumaFramework", "ECF")
  Str_Chave = InputBox("Entre com a Chave:", "DarumaFramework", "Auditoria")
     If (str_produto = "") Or (Str_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Stop
        Else
         iRetorno = regRetornaValorChave_DarumaFramework(str_produto, Str_Chave, Str_Valor)
          MsgBox ("Valor da Chave = " + Str_Valor)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          
      End If
End Sub

Private Sub mnuRetornosStatusECF_Click()
FR_FISCAL_RetornoECF.Show
End Sub

Private Sub mnurGerarEspelhoMFD_ECF_Daruma_Click()
 FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.Show
End Sub

Private Sub mnurGerarMapaResumo_ECF_Daruma_Click()
iRetorno = rGerarMapaResumo_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
If iRetorno = 1 Then
MsgBox "Verifique na pasta de <LocalArquivosRelatorios> o arquivo MAPA_RESUMO.txt", vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub mnurGerarMF_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarMF_ECF_Daruma.Show

End Sub

Private Sub mnurGerarMFD_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarMFD_ECF_Daruma.Show
End Sub

Private Sub mnurGerarNFP_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarNFP_ECF_Daruma.Show
End Sub

Private Sub mnurGerarSINTEGRA_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarSINTEGRA_ECF_Daruma.Show
End Sub

Private Sub mnurGerarSPED_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarSPED_ECF_Daruma.Show
End Sub

Private Sub mnurGerarTDM_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarTDM_ECF_Daruma.Show
End Sub

Private Sub mnurRetornarGTCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
Dim Str_GTCodificado As String

          Str_GTCodificado = Space(38)
        iRetorno = rRetornarGTCodificado_ECF_Daruma(Str_GTCodificado)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
        
  boTexto = InputBox("GT CODIFICADO", "DarumaFramework", Str_GTCodificado)
End Sub

Private Sub mnurRetornarNumeroSerieCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
Dim Str_SerialCodificado As String

         Str_SerialCodificado = Space(60)
        iRetorno = rRetornarNumeroSerieCodificado_ECF_Daruma(Str_SerialCodificado)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
                
  boTexto = InputBox("Numero Serial Codificado:", "DarumaFramework", Str_SerialCodificado)
         
End Sub

Private Sub mnurRSAChavePublica_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rRSAChavePublica_ECF_Daruma.Show
End Sub

Private Sub mnurStatusGaveta_ECF_Daruma_Click()
Dim Int_Status As Integer

    iRetorno = rStatusGaveta_ECF_Daruma(Int_Status)
    
        If (Int_Status = 1) Then
            MsgBox ("  " + CStr(Int_Status) + " - Gaveta Aberta")
        Else
            MsgBox ("  " + CStr(Int_Status) + " - Gaveta Fechada")
        End If
        
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    
End Sub

Private Sub mnurVerificarGTCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Valor do GT: :", "DarumaFramework", "")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = rVerificarGTCodificado_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnurVerificarNumeroSerieCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Validar Serial Codificado:", "DarumaFramework", "")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = rVerificarNumeroSerieCodificado_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub mnuTesteVendaItensSemParar_Click(Index As Integer)
FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando.Show
End Sub

Private Sub mnuTotal_de_ISS_e_ICMS_contabilizado_último_CF_Mania_Click()

End Sub

Private Sub Movimento_por_ECF_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub PreVenda_Click()
FR_FISCAL_PreVenda.Show
End Sub

Private Sub rAssinarRSA_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rAssinarRSA_ECF_Daruma.Show
End Sub

Private Sub rCalcularMD5_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rCalcularMD5_ECF_Daruma.Show
End Sub


Private Sub rEfetuarDownloadMF_ECF_Daruma_Click()
FR_FISCAL_rEfetuarDownloadMF_ECF_Daruma.Show
End Sub

Private Sub rEfetuarDownloadMFD_ECF_Daruma_Click()
FR_FISCAL_rEfetuarDownloadMFD_ECF_Daruma.Show
End Sub

Private Sub regAlterarValor_ECF_Daruma_Click(Index As Integer)
 Dim Str_Valor_Produto_Chave As String
 Dim Str_Produto_Chave As String
   
   
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "ECF\Auditoria")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "1")
    
      If (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
   
End Sub

Private Sub regAtocotepe_ECF_Daruma_Click(Index As Integer)
 Dim Str_Valor_Produto_Chave, Str_Produto_Chave As String
 Dim boRetorno As Boolean
 
  boRetorno = True
  
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "LocalArquivos")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "C:\")
    
      If (boRetorno = False) Or (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
        
End Sub

Private Sub regCCD_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor, str_produto, Str_Chave As String
Dim boRetorno As Boolean
 
 Str_Valor = Space(30)

  boRetorno = True
  
str_produto = InputBox("Entre com a chave:", "Daruma Framework", "DocOrigem")
Str_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "19876")

      If (boRetorno = False) Or (str_produto = "") Or (Str_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
        ' iRetorno = regCCDDocOrigem_ECF_Daruma(Str_Produto, Str_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox ("Valor da Chave = " + Str_Valor)
      End If
End Sub

Private Sub regCCDDocOrigem_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCCDDocOrigem_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
         
End Sub

Private Sub regCCDFormatoPgto_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "Cartao")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCCDFormaPgto_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
             
End Sub


Private Sub regCCDLinhasTEF_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "4")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCCDLinhasTEF_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub

Private Sub regCCDParcelas_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCCDParcelas_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regCCDValor_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "0,10")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCCDValor_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regCFCupomAdicionalDllTitulo_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave:", "Daruma Framework", "Via Motorista")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFCupomAdicionalDLLConfig_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
     End If

End Sub


Private Sub regCFFormaPgto_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Forma de Pagamento:", "Daruma Framework", "Dinheiro")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFFormaPgto_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub

Private Sub regCFMensagemPromocional_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String

 Str_Valor_Produto_Chave = Space(42)
  
  Str_Valor_Produto_Chave = InputBox("Entre com a Mensagem Promocional:", "Daruma Framework", "Obrigado e volte sempre!")

      If (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFMensagemPromocional_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
        
End Sub


Private Sub regCFQuantidade_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com a Quantidade:", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFQuantidade_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regCFTamanhoMinimoDescricao_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Tamanho Minimo da DescriÃ§Ã£o:", "Daruma Framework", "15")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFTamanhoMinimoDescricao_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
        
End Sub


Private Sub regCFTipoDescAcresc_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o TipoAcrescimo ou Desconto:", "Daruma Framework", "$")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFTipoDescAcresc_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regCFUnidadeMedida_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com a Unidade de Medida:", "Daruma Framework", "UN")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFUnidadeMedida_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regCFValorDescAcresc_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor do Desconto ou Acrescimo", "Daruma Framework", "0,10")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFValorDescAcresc_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
        
End Sub


Private Sub regCupomMania_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave:", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFCupomMania(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If

End Sub


Private Sub regECFArquivoLeitura_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "c:\")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFArquivoLeituraX_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub

Private Sub regECFAuditoria_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFAuditoria_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFCaracterSeparador_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = Microsoft.VisualBasic.Interaction.InputBox("Entre com o Valor da Chave", "Daruma Framework", "|")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFCaracterSeparador_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFMaxFechamentoAutomatico_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "0")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFMaxFechamentoAutomatico_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFReceberAvisoEmArquivo_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "C:\")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFReceberAvisoEmArquivo_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFReceberErroEmArquivo_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "0")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFReceberErroEmArquivo_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFReceberInfoEstendida_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "0")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFReceberInfoEstendida_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regECFReceberInfoEstendidaEmArquivo_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "0")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFReceberInfoEstendidaEmArquivo_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub


Private Sub regLogin_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regECFAguardarImpressao_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
              
End Sub

Private Sub regCFCupomAdicionalDllConfig_Click()
Dim Str_Valor_Produto_Chave As String

  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave:", "Daruma Framework", "111111111111111111112")
      If (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCFCupomAdicionalDLLConfig_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
      End If
End Sub

Private Sub regSintegra_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_regSintegra_ECF_Daruma.Show
End Sub

Private Sub rGerarRelatorio_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarRelatorio_ECF_Daruma.Show
End Sub

Private Sub rGerarRelatorioOffline_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.Show
End Sub

Private Sub rLeituraX_ECF_Daruma_Click()
iRetorno = rLeituraX_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub


Private Sub rLeituraXCustomizada_ECF_Daruma_Click()
FR_FISCAL_rLeituraXCustomizada_ECF_Daruma.Show
End Sub

Private Sub Tab_Indice_Tecnico_Produção_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Tab_Prod_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub


Private Sub teste_cupom_Click()

End Sub

Private Sub Teste_de_Consumo_de_MFD_Click(Index As Integer)
Teste_consumo_MFD.Show

End Sub

Private Sub Teste_de_Venda_de_Itens_Sem_Parar_Bufferizando_Click()


FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando.Show



'*Dim x, y, z, inte_preco As Integer
'Dim str_aliquota, str_produto, str_preco, str_codigo As String
'Dim Str_ValorUnit, Str_Codigo_Item, Str_Descricao As String

'str_aliquota = "II"
'str_produto = "Item Teste"
'inte_preco = 1000
'str_codigo = "1234567891"

        'Str_ValorUnit = "1,00"
        'Str_Codigo_Item = "01234567891"
        'Str_Descricao = "Teste de venda de item"


'iRetorno = iLeituraX_ECF_Daruma()
'DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

'iRetorno = iCFAbrirPadrao_ECF_Daruma()
'DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


    'For y = 0 To y = 10
    


       

        'iRetorno = iCFVenderResumido_ECF_Daruma(str_aliquota, inte_preco, Str_Codigo_Item, Str_Descricao)
        'DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
   ' Loop

'iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
'DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

'iRetorno = iCFEncerrarPadrao_ECF_Daruma()
'DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


End Sub

Private Sub total_iss_ultimocupom_Click()
Dim iss_calc, icms_calc As String
iss_calc = Space(13)
icms_calc = Space(13)

iRetorno = rCMEfetuarCalculo_ECF_Daruma(iss_calc, icms_calc)
If (iRetorno <> 1) Then
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
Else
MsgBox ("Total de ISSQN = " + iss_calc)
MsgBox ("Total de ICMS = " + icms_calc)
End If


End Sub

Private Sub Transf_Mesas_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Vendas_do_Período_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub



