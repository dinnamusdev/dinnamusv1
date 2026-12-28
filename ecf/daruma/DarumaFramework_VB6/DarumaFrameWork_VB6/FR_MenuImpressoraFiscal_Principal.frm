VERSION 5.00
Begin VB.Form FR_MenuImpressoraFiscal_Principal 
   Caption         =   "FR_MenuImpressoraFiscal_Principal"
   ClientHeight    =   5775
   ClientLeft      =   60
   ClientTop       =   1050
   ClientWidth     =   12855
   LinkTopic       =   "FR_MenuImpressoraFiscal_Principal"
   ScaleHeight     =   5775
   ScaleWidth      =   12855
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   0
      ScaleHeight     =   1665
      ScaleWidth      =   12825
      TabIndex        =   1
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
         TabIndex        =   3
         Top             =   1080
         Width           =   3600
      End
      Begin VB.Label LB_INFiscal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Impressoras Não-Fiscal"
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
         TabIndex        =   2
         Top             =   360
         Width           =   3780
      End
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   9720
         Picture         =   "FR_MenuImpressoraFiscal_Principal.frx":0000
         Top             =   360
         Width           =   2790
      End
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   10920
      TabIndex        =   0
      Top             =   3480
      Width           =   1335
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
      TabIndex        =   4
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
         Begin VB.Menu iCFAbrir_ECF_Daruma 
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
         Begin VB.Menu iCFCancelarUltimoItem_ECF_Daruma 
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
         Begin VB.Menu mnuConfiguração_Cupom_Mania 
            Caption         =   "Configuração Cupom Mania"
         End
         Begin VB.Menu mnuTotal_de_ISS_e_ICMS_contabilizado_último_CF_Mania 
            Caption         =   "Total de ISS e ICMS contabilizado último CF Mania"
         End
      End
      Begin VB.Menu mnuTesteVendaItensSemParar 
         Caption         =   "Teste_de_Venda_de_Itens_Sem_Parar_Bufferizando"
         Index           =   13
      End
      Begin VB.Menu mnuExemplos 
         Caption         =   "Exemplos"
         Index           =   14
         Begin VB.Menu Cupom_Fiscal_Completo 
            Caption         =   "Cupom Fiscal Completo"
            Index           =   0
         End
         Begin VB.Menu Cupom_Fiscal_Resumido 
            Caption         =   "Cupom Fiscal Resumido"
         End
         Begin VB.Menu Cupom_Fiscal_PreVenda 
            Caption         =   "Cupom Fiscal Pre-Venda"
            Index           =   2
         End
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
         Begin VB.Menu Teste_Completo_TEF 
            Caption         =   "Teste Completo TEF"
            Enabled         =   0   'False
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
         Begin VB.Menu iCNFAbrirPadrao_ECF_Daruma 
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
         Begin VB.Menu iCNFCancelarUltimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarUltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Acrescimo em Item"
         Index           =   3
         Begin VB.Menu iCNFCancelarAcrescimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoItem_ECF_Daruma"
         End
         Begin VB.Menu iCNFCancelarAcrescimoltimoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoltimoItem_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Desconto em Item"
         Index           =   4
         Begin VB.Menu iCNFCancelarDescontoItem_ECF_Daruma 
            Caption         =   "Método iCNFCancelarDescontoItem_ECF_Daruma"
         End
         Begin VB.Menu iCNFCancelarDescontoUltimoItem_ECF_Daruma 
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
         Begin VB.Menu iCNFTotalizarComprovantePadrao_ECF_Daruma 
            Caption         =   "Método iCNFTotalizarComprovantePadrao_ECF_Daruma"
            Index           =   1
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de Desconto e Acrescimo em Subtotal de CNF"
         Index           =   6
         Begin VB.Menu iCNFCancelarAcrescimoSubtotal_ECF_Daruma 
            Caption         =   "Método iCNFCancelarAcrescimoSubtotal_ECF_Daruma"
         End
         Begin VB.Menu iCNFCancelarDescontoSubtotal_ECF_Daruma 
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
         Begin VB.Menu iCNFEfetuarPagamentoPadrao_ECF_Daruma 
            Caption         =   "Método iCNFEfetuarPagamentoPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Encerramento de CNF"
         Index           =   8
         Begin VB.Menu iCNFEncerrar_ECF_Daruma 
            Caption         =   "Método iCNFEncerrar_ECF_Daruma"
         End
         Begin VB.Menu iCNFEncerrarPadrao_ECF_Daruma 
            Caption         =   "Método iCNFEncerrarPadrao_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Cancelamento de CNF"
         Index           =   9
         Begin VB.Menu iCNFCancelar_ECF_Daruma 
            Caption         =   "Método iCNFCancelar_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuAberturaComprovanteNF 
         Caption         =   "Exemplos"
         Index           =   11
         Begin VB.Menu CNF_Detalhado 
            Caption         =   "CNF Detalhado"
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
         Begin VB.Menu iSangriaPadrao_ECF_Daruma 
            Caption         =   "Método iSangriaPadrao_ECF_Daruma"
         End
         Begin VB.Menu iSangria_ECF_Daruma 
            Caption         =   "Método iSangria_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuRFiscais 
         Caption         =   "Suprimento"
         Index           =   3
         Begin VB.Menu iSuprimentoPadrao_ECF_Daruma 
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
      End
      Begin VB.Menu mnuProgECF 
         Caption         =   "Horário de Verão"
         Index           =   6
         Begin VB.Menu mnuHorarioVeraoHabilitar 
            Caption         =   "Habilitar"
         End
         Begin VB.Menu mnuHorarioVeraoDesabilitar 
            Caption         =   "Desabilitar"
         End
      End
      Begin VB.Menu mnuProgECF 
         Caption         =   "Modo Pré-Venda"
         Index           =   7
         Begin VB.Menu mnuModoPreVendaHabilitar 
            Caption         =   "Habilitar"
         End
         Begin VB.Menu mnuModoPreVendaDesabilitar 
            Caption         =   "Desabilitar"
         End
      End
      Begin VB.Menu mnuProgECF 
         Caption         =   "Avanço Papel"
         Index           =   8
         Begin VB.Menu confProgramarAvancoPapel_ECF_Daruma 
            Caption         =   "Método confProgramarAvancoPapel_ECF_Daruma"
         End
      End
      Begin VB.Menu mnuProgECF 
         Caption         =   "Loja"
         Index           =   9
         Begin VB.Menu confProgramarIDLoja_ECF_Daruma 
            Caption         =   "Método confProgramarIDLoja_ECF_Daruma"
            Checked         =   -1  'True
         End
      End
      Begin VB.Menu mnuProgECF 
         Caption         =   "Operador"
         Index           =   10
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
      Begin VB.Menu eAbrirGaveta_ECF_Daruma 
         Caption         =   "Método eAbrirGaveta_ECF_Daruma"
      End
   End
   Begin VB.Menu mnuCheque 
      Caption         =   "Cheque"
      Enabled         =   0   'False
   End
   Begin VB.Menu mnuCodigoBarras 
      Caption         =   "Código de Barras"
      Enabled         =   0   'False
   End
   Begin VB.Menu mnuRegistro 
      Caption         =   "Registry"
      Begin VB.Menu mnuRegistry 
         Caption         =   "Método Reg"
         Index           =   0
         Begin VB.Menu regRetornaValorChave_DarumaFramework 
            Caption         =   "Método regRetornaValorChave_DarumaFramework"
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "Cupom Fiscal"
         Index           =   1
         Begin VB.Menu regCFCupomAdicionalDLLConfig_ECF_Daruma 
            Caption         =   "Método regCFCupomAdicionalDLLConfig_ECF_Daruma"
            Index           =   0
         End
         Begin VB.Menu regCFCupomAdicionalDllTitulo_ECF_Daruma 
            Caption         =   "Método regCFCupomAdicionalDllTitulo_ECF_Daruma"
            Index           =   1
         End
         Begin VB.Menu regCupomMania_ECF_Daruma 
            Caption         =   "Método regCupomMania_ECF_Daruma"
            Index           =   2
         End
         Begin VB.Menu regCFFormaPgto_ECF_Daruma 
            Caption         =   "Método regCFFormaPgto_ECF_Daruma"
            Index           =   3
         End
         Begin VB.Menu regCFMensagemPromocional_ECF_Daruma 
            Caption         =   "Método regCFMensagemPromocional_ECF_Daruma"
            Index           =   4
         End
         Begin VB.Menu regCFQuantidade_ECF_Daruma 
            Caption         =   "Método regCFQuantidade_ECF_Daruma"
            Index           =   5
         End
         Begin VB.Menu regCFTamanhoMinimoDescricao_ECF_Daruma 
            Caption         =   "Método regCFTamanhoMinimoDescricao_ECF_Daruma"
            Index           =   6
         End
         Begin VB.Menu regCFTipoDescAcresc_ECF_Daruma 
            Caption         =   "Método regCFTipoDescAcresc_ECF_Daruma"
            Index           =   7
         End
         Begin VB.Menu regCFUnidadeMedida_ECF_Daruma 
            Caption         =   "Método regCFUnidadeMedida_ECF_Daruma"
            Index           =   8
         End
         Begin VB.Menu regCFValorDescAcresc_ECF_Daruma 
            Caption         =   "Método regCFValorDescAcresc_ECF_Daruma"
            Index           =   9
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "Cheque"
         Index           =   2
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "CCD"
         Index           =   3
         Begin VB.Menu regCCD_ECF_Daruma 
            Caption         =   "Método regCCD_ECF_Daruma"
            Index           =   0
         End
         Begin VB.Menu regCCDDocOrigem_ECF_Daruma 
            Caption         =   "Método regCCDDocOrigem_ECF_Daruma"
            Index           =   1
         End
         Begin VB.Menu regCCDFormatoPgto_ECF_Daruma 
            Caption         =   "Método regCCDFormatoPgto_ECF_Daruma"
            Index           =   2
         End
         Begin VB.Menu regCCDLinhasTEF_ECF_Daruma 
            Caption         =   "Método regCCDLinhasTEF_ECF_Daruma"
            Index           =   3
         End
         Begin VB.Menu regCCDParcelas_ECF_Daruma 
            Caption         =   "Método regCCDParcelas_ECF_Daruma"
            Index           =   4
         End
         Begin VB.Menu regCCDValor_ECF_Daruma 
            Caption         =   "Método regCCDValor_ECF_Daruma"
            Index           =   5
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "ECF"
         Index           =   4
         Begin VB.Menu regAlterarValor_ECF_Daruma 
            Caption         =   "Método regAlterarValor_ECF_Daruma"
            Index           =   0
         End
         Begin VB.Menu regLogin_ECF_Daruma 
            Caption         =   "Método regLogin_ECF_Daruma"
            Index           =   1
         End
         Begin VB.Menu regECFAguardarImpressao_ECF_Daruma 
            Caption         =   "Método regECFAguardarImpressao_ECF_Daruma"
            Index           =   2
         End
         Begin VB.Menu regECFArquivoLeitura_ECF_Daruma 
            Caption         =   "Método regECFArquivoLeitura_ECF_Daruma"
            Index           =   3
         End
         Begin VB.Menu regECFAuditoria_ECF_Daruma 
            Caption         =   "Método regECFAuditoria_ECF_Daruma"
            Index           =   4
         End
         Begin VB.Menu regECFCaracterSeparador_ECF_Daruma 
            Caption         =   "Método regECFCaracterSeparador_ECF_Daruma"
            Index           =   5
         End
         Begin VB.Menu regECFMaxFechamentoAutomatico_ECF_Daruma 
            Caption         =   "Método regECFMaxFechamentoAutomatico_ECF_Daruma"
            Index           =   6
         End
         Begin VB.Menu regECFReceberAvisoEmArquivo_ECF_Daruma 
            Caption         =   "Método regECFReceberAvisoEmArquivo_ECF_Daruma"
            Index           =   7
         End
         Begin VB.Menu regECFReceberErroEmArquivo_ECF_Daruma 
            Caption         =   "Método regECFReceberErroEmArquivo_ECF_Daruma"
            Index           =   8
         End
         Begin VB.Menu regECFReceberInfoEstendida_ECF_Daruma 
            Caption         =   "Método regECFReceberInfoEstendida_ECF_Daruma"
            Index           =   9
         End
         Begin VB.Menu regECFReceberInfoEstendidaEmArquivo_ECF_Daruma 
            Caption         =   "Método regECFReceberInfoEstendidaEmArquivo_ECF_Daruma"
            Index           =   10
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "AtoCotepe"
         Index           =   5
         Begin VB.Menu regAtocotepe_ECF_Daruma 
            Caption         =   "Método regAtocotepe_ECF_Daruma"
            Index           =   0
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "Sintegra"
         Index           =   6
         Begin VB.Menu regSintegra_ECF_Daruma 
            Caption         =   "Método regSintegra_ECF_Daruma"
            Index           =   0
         End
      End
      Begin VB.Menu mnuRegistry 
         Caption         =   "Especiais"
         Index           =   7
         Begin VB.Menu eDefinirProduto_Daruma 
            Caption         =   "Método eDefinirProduto_Daruma"
            Index           =   0
         End
         Begin VB.Menu eDefinirModoRegistro_Daruma 
            Caption         =   "Método eDefinirModoRegistro_Daruma"
            Index           =   1
         End
         Begin VB.Menu eRetornarAviso_ECF_Daruma 
            Caption         =   "Método eRetornarAviso_ECF_Daruma"
            Index           =   2
         End
         Begin VB.Menu eRetornarErro_ECF_Daruma 
            Caption         =   "Método eRetornarErro_ECF_Daruma"
            Index           =   3
         End
         Begin VB.Menu eAguardarCompactacao_ECF_Daruma 
            Caption         =   "Método eAguardarCompactacao_ECF_Daruma"
            Index           =   4
         End
      End
   End
   Begin VB.Menu mnuGeracaoArquivos 
      Caption         =   "Geração de Arquivos"
      Begin VB.Menu mnurGerarEspelhoMFD_ECF_Daruma 
         Caption         =   "Método rGerarEspelhoMFD_ECF_Daruma"
      End
      Begin VB.Menu rGerarRelatorio_ECF_Daruma 
         Caption         =   "Método rGerarRelatorio_ECF_Daruma(MFD-PAF,MF-PAF, Nota Fiscais Estaduais e Sintegra)"
         Index           =   0
      End
      Begin VB.Menu rGerarRelatorioOffline_ECF_Daruma 
         Caption         =   "Método rGerarRelatorioOffline_ECF_Daruma(MFD-PAF,MF-PAF, Nota Fiscais Estaduais e Sintegra)"
         Index           =   1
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
      Begin VB.Menu Tab_Indice_Tecnico_Produção 
         Caption         =   "Tab. Indice Tecnico Produção"
         Index           =   16
      End
   End
   Begin VB.Menu mnuExemplosGeral 
      Caption         =   "Exemplos"
      Index           =   1
      Begin VB.Menu Teste_de_Consumo_de_MFD 
         Caption         =   "Teste de Consumo de MFD"
         Index           =   0
      End
   End
End
Attribute VB_Name = "FR_MenuImpressoraFiscal_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Arq_MFD_Click(Index As Integer)
FR_FISCAL_MenuFiscal_ArquivoMFD.Show
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()

End Sub

Private Sub confCadastrar_ECF_Daruma_Click()
FR_FISCAL_confCadastrar_ECF_Daruma.Show
End Sub

Private Sub confCadastrarPadrao_ECF_Daruma_Click()
FR_FISCAL_confCadastrarPadrao_ECF_Daruma.Show
End Sub

Private Sub confCFBPProgramarUF_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Digite a UF Desejada:", "DarumaFramework", "SP")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = confCFBPProgramarUF_ECF_Daruma(boTexto)
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub confProgramarAvancoPapel_ECF_Daruma_Click()
MsgBox ("NÃo Implementado no Exemplo")
End Sub

Private Sub confProgramarIDLoja_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Identifique a loja:", "DarumaFramework", "Loja01")
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         'iRetorno = confProgramarIDLoja_ECF_Daruma( boTexto)
        DarumaFramework_Mostrar_Retorno_ECF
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
        DarumaFramework_Mostrar_Retorno_ECF
      End If

End Sub

Private Sub DAV_Emitidos_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub eAbrirGaveta_ECF_Daruma_Click()
iRetorno = eAbrirGaveta_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub eAcionarGuilhotina_ECF_Daruma_Click()
FR_FISCAL_eAcionarGuilhotina_ECF_Daruma.Show
End Sub

Private Sub eAguardarCompactacao_ECF_Daruma_Click(Index As Integer)

  'iRetorno = eAguardarCompactacao_ECF_Daruma
  DarumaFramework_Mostrar_Retorno_ECF

End Sub

Private Sub eDefinirModoRegistro_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com modo Registro:", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eDefinirModoRegistro_Daruma(Str_Valor_Produto_Chave)
         DarumaFramework_Mostrar_Retorno_ECF
      End If
              
End Sub

Private Sub eDefinirProduto_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Produto:", "Daruma Framework", "FISCAL")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eDefinirProduto_Daruma(Str_Valor_Produto_Chave)
         DarumaFramework_Mostrar_Retorno_ECF
      End If
           
End Sub

Private Sub Encerrantes_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub eRetornarAviso_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Numero de Aviso:", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eRetornarAviso_ECF_Daruma(CStr(Str_Valor_Produto_Chave))
         DarumaFramework_Mostrar_Retorno_ECF
      End If
      
End Sub

Private Sub eRetornarErro_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Numero de Erro:", "Daruma Framework", "1")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
         MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eRetornarErro_ECF_Daruma(CStr(Str_Valor_Produto_Chave))
         DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub


Private Sub Espelho_MFD_Click(Index As Integer)
FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.Show
End Sub

Private Sub Estoque_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub iCFAbrir_ECF_Daruma_Click()
FR_FISCAL_iCFAbrir_ECF_Daruma.Show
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

Private Sub iCFCancelarUltimoItem_ECF_Daruma_Click()
iRetorno = iCFCancelarUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF

End Sub


Private Sub iCFLancarAcrescimoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarAcrescimoItem_ECF_Daruma.Show
End Sub

Private Sub iCFLancarAcrescimoUltimoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA.Show
End Sub

Private Sub iCFLancarDescontoItem_ECF_Daruma_Click()
FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA.Show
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

Private Sub iCNFAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCNFAbrirPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelar_ECF_Daruma_Click()
iRetorno = iCNFCancelar_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelarAcrescimoItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarAcrescimoItem_ECF_Daruma.Show
End Sub

Private Sub iCNFCancelarAcrescimoltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarAcrescimoUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelarAcrescimoSubtotal_ECF_Daruma_Click()
iRetorno = CancelarAcrescimoSubTotal_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelarDescontoItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarDescontoItem_ECF_Daruma.Show
End Sub

Private Sub iCNFCancelarDescontoSubtotal_ECF_Daruma_Click()
iRetorno = iCNFCancelarDescontoSubtotal_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelarDescontoUltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarDescontoUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFCancelarItem_ECF_Daruma_Click()
FR_FISCAL_iCNFCancelarItem_ECF_Daruma.Show
End Sub

Private Sub iCNFCancelarUltimoItem_ECF_Daruma_Click()
iRetorno = iCNFCancelarUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFEfetuarPagamento_ECF_Daruma_Click()
FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma.Show
End Sub

Private Sub iCNFEfetuarPagamentoFormatado_ECF_Daruma_Click()
FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma.Show
End Sub

Private Sub iCNFEfetuarPagamentoPadrao_ECF_Daruma_Click()
iRetorno = iCNFEfetuarPagamentoPadraoE_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub iCNFEncerrar_ECF_Daruma_Click()
FR_FISCAL_iCNFEncerrar_ECF_Daruma.Show
End Sub

Private Sub iCNFEncerrarPadrao_ECF_Daruma_Click()
iRetorno = iCNFEncerrarPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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

Private Sub iCNFTotalizarComprovantePadrao_ECF_Daruma_Click(Index As Integer)
'iRetorno = iCNFTotalizarComprovantePadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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

Private Sub iSangriaPadrao_ECF_Daruma_Click()
iRetorno = iSangriaPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub


Private Sub iSuprimento_ECF_Daruma_Click()
FR_FISCAL_iSuprimento_ECF_Daruma.Show
End Sub

Private Sub iSuprimentoPadrao_ECF_Daruma_Click()
iRetorno = iSuprimentoPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub




Private Sub LMFC_Click(Index As Integer)
FR_FISCAL_MenuFiscal_LMFC.Show
End Sub

Private Sub LMFS_Click(Index As Integer)
FR_FISCAL_MenuFiscal_LMFS.Show
End Sub

Private Sub LX_Click(Index As Integer)
iRetorno = iLeituraX_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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

Private Sub mnuConfiguração_Cupom_Mania_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Entre com o Valor da chave:", "DarumaFramework", "1")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma("ECF\CF\CupomMania", boTexto)
          DarumaFramework_Mostrar_Retorno_ECF
      End If

End Sub

Private Sub mnueTEF_EsperarArquivo_ECF_Daruma_Click()
FR_FISCAL_eTEF_EsperarArquivo_ECF_Daruma.Show
End Sub

Private Sub mnueTEF_SetarFoco_ECF_Daruma_Click()
Dim boTexto As String
 Dim boRetorno As Boolean

  boRetorno = True
  boTexto = InputBox("Entre com o titulo da chave que deseja setar o foco: ", "DarumaFramework", "")
        
      If (boRetorno = False) Or (boTexto = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = eTEF_SetarFoco_ECF_Daruma(Str_Titulo)
         DarumaFramework_Mostrar_Retorno_ECF
      End If
          
End Sub

Private Sub mnueTEF_TravarTeclado_ECF_Daruma_Click()
iRetorno = rVerificarImpressoraLigada_ECF_Daruma()
        MsgBox "Seu Teclado Ficara Travado por 5 segundos Pressione OK para começar!!!", "DarumaFramework"
        iRetorno = eTEF_TravarTeclado_ECF_Daruma(True)
        System.Threading.Thread.Sleep (5000)
        iRetorno = eTEF_TravarTeclado_ECF_Daruma(False)
        MsgBox "Seu Teclado foi Destravado!!!", "Daruma Framework"
End Sub


Private Sub mnuHorarioVeraoDesabilitar_Click()
iRetorno = confDesabilitarHorarioVerao_ECF_Daruma
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuHorarioVeraoHabilitar_Click()
 iRetorno = confHabilitarHorarioVerao_ECF_Daruma()
 DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCCDAbrir_ECF_Daruma_Click()
FR_FISCAL_iCCDAbrir_ECF_Daruma.Show
End Sub

Private Sub mnuiCCDAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCCDAbrirPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCCDAbrirSimplificado_ECF_Daruma_Click()
FR_FISCAL_iCCDAbrirSimplificado_ECF_Daruma.Show
End Sub


Private Sub mnuiCCDEstornar_ECF_Daruma_Click()
FR_FISCAL_iCCDEstornar_ECF_Daruma.Show
End Sub

Private Sub mnuiCCDEstornarPadrao_ECF_Daruma_Click()
iRetorno = iCCDEstornarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCCDFechar_ECF_Daruma_Click()
 iRetorno = iCCDFechar_ECF_Daruma()
 DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub mnuiCCDImprimirTexto_ECF_Daruma_Click()
FR_FISCAL_iCCDImprimirTexto_ECF_Daruma.Show
End Sub

Private Sub mnuiCFAbrirPadrao_ECF_Daruma_Click()
iRetorno = iCFAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCFCancelar_ECF_Daruma_Click()
iRetorno = iCFCancelar_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCFCancelarAcrescimoSubtotal_ECF_Daruma_Click()
iRetorno = iCFCancelarAcrescimoSubtotal_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub mnuiCFCancelarDescontoSubtotal_ECF_Daruma_Click()
iRetorno = iCFCancelarDescontoSubtotal_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCFCancelarDescontoUltimoItem_ECF_Daruma_Click()
iRetorno = iCFCancelarDescontoUltimoItem_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub mnuiCFEfetuarPagamento_ECF_Daruma_Click()
FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEfetuarPagamentoFormatado_ECF_Daruma_Click()
FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEfetuarPagamentoPadrao_ECF_Daruma_Click()
iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCFEncerrar_ECF_Daruma_Click()
FR_FISCAL_iCFEncerrar_ECF_Daruma.Show
End Sub

Private Sub mnuiCFEncerrarConfigMsg_ECF_Daruma_Click()
FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma.Show

End Sub

Private Sub mnuiCFEncerrarPadrao_ECF_Daruma_Click()
iRetorno = iCFEncerrarPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiCFEncerrarResumido_ECF_Daruma_Click()
iRetorno = iCFEncerrarResumido_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub mnuiCFTotalizarCupomPadrao_ECF_Daruma_Click()
iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiLeituraX_ECF_Daruma_Click()
iRetorno = iLeituraX_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiReducaoZ_ECF_Daruma_Click()
iRetorno = iReducaoZ_ECF_Daruma("", "")
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiRGAbrirPadrao_ECF_Daruma_Click()
iRetorno = iRGAbrirPadrao_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiRGFechar_ECF_Daruma_Click()
iRetono = iRGFechar_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiTEF_Fechar_ECF_Daruma_Click()
iRetorno = iTEF_Fechar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuiTEF_ImprimirResposta_ECF_Daruma_Click()
FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma.Show
End Sub

Private Sub mnuiTEF_ImprimirRespostaCartao_ECF_Daruma_Click()
FR_FISCAL_iTEF_ImprimirRespostaCartao_ECF_Daruma.Show
End Sub

Private Sub mnuModoPreVendaDesabilitar_Click()
iRetorno = confDesabilitarModoPreVenda_ECF_Daruma
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuModoPreVendaHabilitar_Click()
iRetorno = confHabilitarModoPreVenda_ECF_Daruma
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub mnuRetornosStatusECF_Click()
FR_FISCAL_RetornoECF.Show
End Sub

Private Sub mnurGerarEspelhoMFD_ECF_Daruma_Click()
 FR_FISCAL_rGerarEspelhoMFD_ECF_Daruma.Show
End Sub

Private Sub mnurRetornarGTCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
Dim Str_GTCodificado As String

          Str_GTCodificado = Space(38)
        iRetorno = rRetornarGTCodificado_ECF_Daruma(Str_GTCodificado)
        DarumaFramework_Mostrar_Retorno_ECF
        
        
  boTexto = InputBox("GT CODIFICADO", "DarumaFramework", Str_GTCodificado)
End Sub

Private Sub mnurRetornarNumeroSerieCodificado_ECF_Daruma_Click(Index As Integer)
Dim boTexto As String
Dim Str_SerialCodificado As String

         Str_SerialCodificado = Space(60)
        iRetorno = rRetornarNumeroSerieCodificado_ECF_Daruma(Str_SerialCodificado)
        DarumaFramework_Mostrar_Retorno_ECF
                
  boTexto = InputBox("Numero Serial Codificado:", "DarumaFramework", Str_SerialCodificado)
         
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
End Sub

Private Sub mnuTesteVendaItensSemParar_Click(Index As Integer)
FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando.Show
End Sub

Private Sub Movimento_por_ECF_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub rAssinarRSA_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rAssinarRSA_ECF_Daruma.Show
End Sub

Private Sub rCalcularMD5_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rCalcularMD5_ECF_Daruma.Show
End Sub

Private Sub regAlterarValor_ECF_Daruma_Click(Index As Integer)
 Dim Str_Valor_Produto_Chave, Str_Produto_Chave As String
 Dim boRetorno As Boolean
 
  boRetorno = True
  
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "ECF\Auditoria")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "1")
    
      If (boRetorno = False) Or (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF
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
         'iRetorno = regAtocotepe_ECF_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
        
End Sub

Private Sub regCCD_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor, Str_Produto, Str_Chave As String
Dim boRetorno As Boolean
 
 Str_Valor = Space(30)

  boRetorno = True
  
Str_Produto = InputBox("Entre com a chave:", "Daruma Framework", "DocOrigem")
Str_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "19876")

      If (boRetorno = False) Or (Str_Produto = "") Or (Str_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         'iRetorno = regCCDDocOrigem_ECF_Daruma(Str_Produto, Str_Chave)
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
              
End Sub


Private Sub regCFCupomAdicionalDLLConfig_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com o Valor da Chave:", "Daruma Framework", "111111111111111111111", "ECF")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         iRetorno = regCFCupomAdicionalDLLConfig_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
              
End Sub

Private Sub regCFMensagemPromocional_ECF_Daruma_Click(Index As Integer)
Dim Str_Valor_Produto_Chave As String
Dim boRetorno As Boolean
 
  boRetorno = True
  Str_Valor_Produto_Chave = InputBox("Entre com a Mensagem Promocional:", "Daruma Framework", "Obrigado e volte sempre!")

      If (boRetorno = False) Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regCFMensagemPromocional_ECF_Daruma(Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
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
          DarumaFramework_Mostrar_Retorno_ECF
      End If
              
End Sub

Private Sub regRetornaValorChave_DarumaFramework_Click()
Dim Str_Valor, Str_Produto, Str_Chave As String
Dim boRetorno As Boolean
 
 Str_Valor = Space(30)

  boRetorno = True
  Str_Produto = InputBox("Entre com o Produto:", "DarumaFramework", "ECF")
  Str_Chave = InputBox("Entre com a Chave:", "DarumaFramework", "Auditoria")
      If (boRetorno = False) Or (Str_Produto = "") Or (Str_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
         'iRetorno = regRetornaValorChave_DarumaFramework(Str_Produto, Str_Chave, Str_Valor)
          DarumaFramework_Mostrar_Retorno_ECF
          MsgBox ("Valor da Chave = " + Str_Valor)
      End If
       
End Sub

Private Sub rGerarRelatorio_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarRelatorio_ECF_Daruma.Show
End Sub

Private Sub rGerarRelatorioOffline_ECF_Daruma_Click(Index As Integer)
FR_FISCAL_rGerarRelatorioOffline_ECF_Daruma.Show
End Sub

Private Sub rLeituraX_ECF_Daruma_Click()
iRetorno = rLeituraX_ECF_Daruma
DarumaFramework_Mostrar_Retorno_ECF
End Sub


Private Sub Tab_Indice_Tecnico_Produção_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Tab_Prod_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub


Private Sub Transf_Mesas_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub

Private Sub Vendas_do_Período_Click(Index As Integer)
FR_FISCAL_MenuFiscal_Info.Show
End Sub


