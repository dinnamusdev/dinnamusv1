VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmMain 
   BackColor       =   &H8000000C&
   Caption         =   "BemaFI32 - Exemplo de Utilização das Funções da Nova DLL para Impressora Fiscal BemaFi32.dll"
   ClientHeight    =   7170
   ClientLeft      =   165
   ClientTop       =   1020
   ClientWidth     =   11400
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog dlgCommonDialog 
      Left            =   1800
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.StatusBar sbStatusBar 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   0
      Top             =   6900
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   14473
            Text            =   "Status"
            TextSave        =   "Status"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            AutoSize        =   2
            TextSave        =   "17/12/04"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            AutoSize        =   2
            TextSave        =   "14:32"
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuCupomFiscal 
      Caption         =   "Cupom &Fiscal"
      Begin VB.Menu mnuCupomFiscalAbreCupom 
         Caption         =   "A&bre Cupom..."
      End
      Begin VB.Menu mnuCupomFiscalAbreCupomMFD 
         Caption         =   "Abre Cupom MFD..."
      End
      Begin VB.Menu mnuCupomFiscalVendeItem 
         Caption         =   "&Vende Item..."
      End
      Begin VB.Menu mnuCupomFiscalVendeItemDepartamento 
         Caption         =   "Vende Item com &Departamento..."
      End
      Begin VB.Menu mnuCupomFiscalAcrescimoDescontoItemMFD 
         Caption         =   "Acréscimo/Desconto no Item MFD..."
      End
      Begin VB.Menu mnuCupomFiscalCancelaAcrescimoDescontoItemMFD 
         Caption         =   "Cancela Acréscimo/Desconto no Item MFD..."
      End
      Begin VB.Menu mnuCupomFiscalCancelaItemAnterior 
         Caption         =   "Cancela Item &Anterior"
      End
      Begin VB.Menu mnuCupomFiscalCancelaItemGenerico 
         Caption         =   "Cancela Item &Generico..."
      End
      Begin VB.Menu mnuCupomFiscalIniciaFechamentoCupom 
         Caption         =   "&Inicia Fechamento do Cupom..."
      End
      Begin VB.Menu mnuCupomFiscalIniciaFechamentoCupomMFd 
         Caption         =   "Inicia Fechamento do Cupom MFD..."
      End
      Begin VB.Menu mnuCupomFiscaSubTotalizaCupomMFD 
         Caption         =   "SubTotaliza Cupom MFD"
      End
      Begin VB.Menu mnuCupomFiscalAcrescimoDescontoSubtotalMFD 
         Caption         =   "Acréscimo/Desconto no SubTotal MFD..."
      End
      Begin VB.Menu mnuCupomFiscaCancelalAcrescimoDescontoSubtotalMFD 
         Caption         =   "Cancela Acréscimo/Desconto no SubTotal MFD..."
      End
      Begin VB.Menu mnuCupomFiscaTotalizaCupom 
         Caption         =   "Totaliza Cupom MFD"
      End
      Begin VB.Menu mnuCupomFiscalEfetuaFormaPagamento 
         Caption         =   "&Efetua Forma de Pagamento..."
      End
      Begin VB.Menu mnuCupomFiscalEfetuaFormaPagamentoMFD 
         Caption         =   "Efetua Forma de Pagamento MFD..."
      End
      Begin VB.Menu mnuCupomFiscalTerminaFechamentoCupom 
         Caption         =   "&Termina Fechamento do Cupom..."
      End
      Begin VB.Menu mnuCupomFiscalTerminaFechamentoCupomCodigoBarras 
         Caption         =   "Termina Fechamento do Cupom com Código de Barras MFD"
      End
      Begin VB.Menu mnuCupomFiscalFechaCupomResumidamente 
         Caption         =   "Fecha Cupom Re&sumidamente..."
      End
      Begin VB.Menu mnuCupomFiscalCupomAdicional 
         Caption         =   "Cupom Adicional MFD"
      End
      Begin VB.Menu mnuCupomFiscalCancelaCupom 
         Caption         =   "Ca&ncela Cupom"
      End
      Begin VB.Menu mnuCupomFiscalCancelaCupomMFD 
         Caption         =   "Cancela Cupom MFD..."
      End
      Begin VB.Menu mnuCupomFiscalBar0 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCupomFiscalAumentaDescriçãoItem 
         Caption         =   "Au&menta a Descrição do Item..."
      End
      Begin VB.Menu mnuCupomFiscalAutenticacaoDocumentos 
         Caption         =   "Autenticação de Do&cumentos"
      End
      Begin VB.Menu mnuCupomFiscalAutenticacaoDocumentosMFD 
         Caption         =   "Autenticação de Documentos MFD..."
      End
      Begin VB.Menu mnuCupomFiscalEstornoFormaPagamento 
         Caption         =   "Estorno da &Forma de Pagamento..."
      End
      Begin VB.Menu mnuCupomFiscalUsaUnidadeMedida 
         Caption         =   "Usa &Unidade de Medida..."
      End
      Begin VB.Menu mnuCupomFiscalBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCupomFiscalAbreBilhetePassagem 
         Caption         =   "Abre Bilhete de &Passagem..."
      End
      Begin VB.Menu mnuCupomFiscalAbreBilhetePassagemMFD 
         Caption         =   "Abre Bilhete de Passagem MFD..."
      End
      Begin VB.Menu mnuCupomFiscalBar2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSair 
         Caption         =   "Sai&r"
         Shortcut        =   ^{F4}
      End
   End
   Begin VB.Menu mnuOperaçõesNaoFiscais 
      Caption         =   "&Operações não Fiscais"
      Begin VB.Menu mnuRelatórioGerencial 
         Caption         =   "Relatório &Gerencial..."
      End
      Begin VB.Menu mnuAbreRelatórioGerencialMFD 
         Caption         =   "Abre Relatório Gerencial MFD"
      End
      Begin VB.Menu mnuUsaRelatórioGerencialMFD 
         Caption         =   "Usa Relatório Gerencial MFD..."
      End
      Begin VB.Menu mnuFechaRelatórioGerencial 
         Caption         =   "&Fecha Relatório Gerencial"
      End
      Begin VB.Menu mnuRecebimentoNaoFiscal 
         Caption         =   "Re&cebimento não Fiscal..."
      End
      Begin VB.Menu mnuAbreRecebimentoNaoFiscalMFD 
         Caption         =   "Abre Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuEfetuaRecebimentoNaoFiscalMFD 
         Caption         =   "Efetua Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuIniciaFechamentoRecebimentoNaoFiscalMFD 
         Caption         =   "Inicia Fechamento do Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuSubtotalizaRecebimentoNaoFiscalMFD 
         Caption         =   "Subtotaliza Recebimento não Fiscal MFD"
      End
      Begin VB.Menu mnuAcrescimoDescontoSubtotalRecebimentoNaoFiscalMFD 
         Caption         =   "Acréscimo/Desconto no SubTotal do Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuCancelaAcrescimoDescontoRecebimentoNaoFiscalMFD 
         Caption         =   "Cancela Acréscimo/Desconto do Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuTotalizaRecebimentoNaoFiscalMFD 
         Caption         =   "Totaliza Recebimento não Fiscal MFD"
      End
      Begin VB.Menu mnuEfetuaFormaPagamentoRecebimentoNaoFiscalMFD 
         Caption         =   "Efetua Forma Pagamento Recebimento não Fiscal..."
      End
      Begin VB.Menu mnuFechaRecebimentoNaoFiscalMFD 
         Caption         =   "Fecha Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuCancelaRecebimentoNaoFiscalMFD 
         Caption         =   "Cancela Recebimento não Fiscal MFD..."
      End
      Begin VB.Menu mnuAbreComprovanteNãoFiscalVinculado 
         Caption         =   "A&bre Comprovante não Fiscal Vinculado..."
      End
      Begin VB.Menu mnuAbreComprovanteNãoFiscalVinculadoMFD 
         Caption         =   "Abre Comprovante não Fiscal Vinculado MFD..."
      End
      Begin VB.Menu mnuUsaComprovanteNaoFiscalVinculado 
         Caption         =   "U&sa Comprovante não Fiscal Vinculado..."
      End
      Begin VB.Menu mnuFechaComprovanteNaoFiscalVinculado 
         Caption         =   "Fec&ha Comprovante não Fiscal Vinculado"
      End
      Begin VB.Menu mnuReimprimeComprovanteNãoFiscalVinculadoMFD 
         Caption         =   "Reimprime Comprovante não Fiscal Vinculado MFD"
      End
      Begin VB.Menu mnuSegundaViaComprovanteNãoFiscalVinculadoMFD 
         Caption         =   "Segunda Via Comprovante não Fiscal Vinculado MFD"
      End
      Begin VB.Menu mnuEstornoComprovanteNãoFiscalVinculadoMFD 
         Caption         =   "Estorno Comprovante não Fiscal Vinculado MFD"
      End
      Begin VB.Menu mnuSangria 
         Caption         =   "S&angria..."
      End
      Begin VB.Menu mnuSuprimento 
         Caption         =   "S&uprimento..."
      End
   End
   Begin VB.Menu mnuRelatóriosFiscais 
      Caption         =   "&Relatórios Fiscais"
      Begin VB.Menu mnuRelatóriosFiscaisLeituraX 
         Caption         =   "Leitura &X"
      End
      Begin VB.Menu mnuRelatóriosFiscaisLeituraXSerial 
         Caption         =   "Leit&ura X pela Serial"
      End
      Begin VB.Menu mnuRelatóriosFiscaisLeituraMemoriaFiscal 
         Caption         =   "Leitura da Memoria &Fiscal"
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisData 
            Caption         =   "Por &Data..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisDataMFD 
            Caption         =   "Por Data MFD..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisReducao 
            Caption         =   "Por &Redução Z..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisReducaoMFD 
            Caption         =   "Por Redução MFD..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisSerialData 
            Caption         =   "Pela Serial por Da&ta..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisSerialDataMFD 
            Caption         =   "Pela Serial por Data MFD..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisSerialReducao 
            Caption         =   "Pela Serial por Re&dução Z..."
         End
         Begin VB.Menu mnuRelatóriosFiscaisLeituraMemFisSerialReducaoMFD 
            Caption         =   "Pela Serial por Redução Z MFD..."
         End
      End
      Begin VB.Menu mnuRelatóriosFiscaisReducaoZ 
         Caption         =   "Redução &Z"
      End
   End
   Begin VB.Menu mnuInicialização 
      Caption         =   "&Inicialização"
      Begin VB.Menu mnuInicializacaoAlteraMoeda 
         Caption         =   "Altera Símbolo da Moe&da..."
      End
      Begin VB.Menu mnuInicializacaoHorarioVerao 
         Caption         =   "Ativa/Desativa &Horário de Verão"
      End
      Begin VB.Menu mnuInicializacaoNomeiaDepartamento 
         Caption         =   "Nomeia D&epartamento..."
      End
      Begin VB.Menu mnuInicializacaoNomeiaTotalizador 
         Caption         =   "Nomeia T&otalizador não Sujeito ao ICMS..."
      End
      Begin VB.Menu mnuInicializacaoProgramaAliquota 
         Caption         =   "Programa A&líquota..."
      End
      Begin VB.Menu mnuInicializacaoArredondamento 
         Caption         =   "Programa &Arredondamento"
      End
      Begin VB.Menu mnuInicializacaoProgramaCaracter 
         Caption         =   "Programa Caracter &Gráfico para Autenticação..."
      End
      Begin VB.Menu mnuInicializacaoProgramaFormaPagtoMFD 
         Caption         =   "Programa Forma de Pagamento MFD..."
      End
      Begin VB.Menu mnuInicializacaoTruncamento 
         Caption         =   "Programa &Truncamento"
      End
      Begin VB.Menu mnuInicializacaoProgramaRelatorioGerencialMFD 
         Caption         =   "Programa Relatório Gerencial MFD..."
      End
      Begin VB.Menu mnuInicializacaoEspacoLinhas 
         Caption         =   "Programa Es&paço Entre Linhas..."
      End
      Begin VB.Menu mnuInicializacaoImpactoAgulhas 
         Caption         =   "Programa Força de &Impacto das Agulhas..."
      End
      Begin VB.Menu mnuInicializacaoLinhasCupons 
         Caption         =   "Programa Li&nhas Entre Cupons..."
      End
      Begin VB.Menu mnuInicializacaoResetaImpressora 
         Caption         =   "Re&seta Impressora"
      End
      Begin VB.Menu mnuInicializacaoAtivaDesativaAlinhItemEsquerda 
         Caption         =   "Ativa/Desativa Alinhamento da Descrição do Item a Esquerda MFD..."
      End
      Begin VB.Menu mnuInicializacaoAtivaDesativaTravaTeclaONLINE 
         Caption         =   "Ativa/Desativa Travamento da tecla ON-LINE MFD..."
      End
   End
   Begin VB.Menu mnuInformaçõesImpressora 
      Caption         =   "Infor&mações da Impressora"
      Begin VB.Menu mnuInformaçõesImpressoraAcrescimos 
         Caption         =   "Acréscimos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraAliquotasCadastradas 
         Caption         =   "A&líquotas Cadastradas"
      End
      Begin VB.Menu mnuInformaçõesImpressoraAliquotasISS 
         Caption         =   "Ali&quotas de ISS"
      End
      Begin VB.Menu mnuInformaçõesImpressoraCancelamentos 
         Caption         =   "Can&celamentos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraCGCIE 
         Caption         =   "CGC/IE"
      End
      Begin VB.Menu mnuInformaçõesImpressoraContadoresTotNaoFiscais 
         Caption         =   "Contadores dos Totalizadores não Fiscais"
      End
      Begin VB.Menu mnuInformaçõesDadosUltimaReducaoZ 
         Caption         =   "Dados da Última R&edução Z"
      End
      Begin VB.Menu mnuInformaçõesImpressoraDepartamentos 
         Caption         =   "De&partamentos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraDescTotNaoFiscais 
         Caption         =   "Descrição dos Totalizadores não Fiscais"
      End
      Begin VB.Menu mnuInformaçõesImpressoraDescontos 
         Caption         =   "Desc&ontos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraFlagsFiscais 
         Caption         =   "Flags &Fiscais"
      End
      Begin VB.Menu mnuInformaçõesImpressoraFormasPagamento 
         Caption         =   "Formas de Pa&gamento"
      End
      Begin VB.Menu mnuInformaçõesImpressoraGrandeTotal 
         Caption         =   "Grande &Total"
      End
      Begin VB.Menu mnuInformaçõesImpressoraRecebimentos 
         Caption         =   "Leitura dos Recebi&mentos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraNumeroCuponsCancelados 
         Caption         =   "Número de Cupons Cancela&dos"
      End
      Begin VB.Menu mnuInformaçõesImpressoraNumeroReducoes 
         Caption         =   "Número de &Reduções Z"
      End
      Begin VB.Menu mnuInformaçõesImpressoraNumeroSerie 
         Caption         =   "Número de &Série"
      End
      Begin VB.Menu mnuInformaçõesImpressoraNumeroCupom 
         Caption         =   "Número do C&upom"
      End
      Begin VB.Menu mnuInformaçõesImpressoraNumeroUltimoItem 
         Caption         =   "Número do Último &Item Vendido"
      End
      Begin VB.Menu mnuInformaçõesImpressoraSubTotal 
         Caption         =   "Su&b Total do Cupom"
      End
      Begin VB.Menu mnuInformaçõesImpressoraTotalizadoresParciais 
         Caption         =   "Totali&zadores Parciais"
      End
      Begin VB.Menu mnuInformaçõesImpressoraVersao 
         Caption         =   "Versão do Firmware"
      End
      Begin VB.Menu mnuInformaçõesSeparador1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuInformaçõesOutrasInformacoes 
         Caption         =   "Outras Informações da Impressora"
         Begin VB.Menu mnuInformaçõesImpressoraCliche 
            Caption         =   "Clichê do Proprietário"
         End
         Begin VB.Menu mnuInformaçõesImpressoraBilhetePassagem 
            Caption         =   "Contador de Bilhete de Passagem"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadorRelatorioGerencial 
            Caption         =   "Contador de Relatório Gerencial"
         End
         Begin VB.Menu mnuInformaçõesImpressoraDataReducao 
            Caption         =   "Data da Última Redução"
         End
         Begin VB.Menu mnuInformaçõesImpressoraDataMovimento 
            Caption         =   "Data  do Mo&vimento"
         End
         Begin VB.Menu mnuInformaçõesImpressoraDataHora 
            Caption         =   "Data e &Hora da Impressora"
         End
         Begin VB.Menu mnuInformaçõesImpressoraFlagEpromConectada 
            Caption         =   "Flag de Eprom Conectada"
         End
         Begin VB.Menu mnuInformaçõesImpressoraFlagIntTecnica 
            Caption         =   "Flag de Intervenção Técnica"
         End
         Begin VB.Menu mnuInformaçõesImpressoraFlagTruncamento 
            Caption         =   "Flag de Truncamento"
         End
         Begin VB.Menu mnuInformaçõesImpressoraMinutosImprimindo 
            Caption         =   "Minutos Imprimindo"
         End
         Begin VB.Menu mnuInformaçõesImpressoraMinutosLigada 
            Caption         =   "Minutos Ligada"
         End
         Begin VB.Menu mnuInformaçõesImpressoraMoeda 
            Caption         =   "Moeda"
         End
         Begin VB.Menu mnuInformaçõesImpressoraLoja 
            Caption         =   "Número da Loja"
         End
         Begin VB.Menu mnuInformaçõesImpressoraIntervencoesTecnicas 
            Caption         =   "Número de Intervenções Técnicas"
         End
         Begin VB.Menu mnuInformaçõesImpressoraOperacoesNaoFiscais 
            Caption         =   "Número de Operações não Fiscais"
         End
         Begin VB.Menu mnuInformaçõesImpressoraSubstProprietario 
            Caption         =   "Número de Substituições de Proprietário"
         End
         Begin VB.Menu mnuInformaçõesImpressoraCaixa 
            Caption         =   "Número do Caixa"
         End
         Begin VB.Menu mnuInformaçõesImpressoraTipoImpressora 
            Caption         =   "Tipo da Impressora"
         End
         Begin VB.Menu mnuInformaçõesValorFormaPagto 
            Caption         =   "Valor da Forma de Pagamento"
         End
         Begin VB.Menu mnuInformaçõesValorTotalizadorNaoFiscal 
            Caption         =   "Valor do Totalizador não Fiscal"
         End
         Begin VB.Menu mnuInformaçõesImpressoraValorUltimoCupom 
            Caption         =   "Valor Pago no Último Cupom"
         End
         Begin VB.Menu mnuInformaçõesImpressoraVerificaEstadoImpressora 
            Caption         =   "Verifica Estado da Impressora"
         End
      End
      Begin VB.Menu mnuSeparador2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuInformacoesMFD 
         Caption         =   "Informações MFD"
         Begin VB.Menu mnuInformaçõesImpressoraCNPJMFD 
            Caption         =   "CNPJ MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraComprovantesNaoFiscaisNaoEmitidosMFD 
            Caption         =   "Comprovantes não Fiscais não Emitidos MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadorCupomFiscalMFD 
            Caption         =   "Contador de Cupom Fiscal MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadorComprovantesCreditoMFD 
            Caption         =   "Contador de Comprovantes de Crédito MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadorFitaDetalheMFD 
            Caption         =   "Contador de Fita Detalhe MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadorOperacoesNaoFiscaisCanceladasMFD 
            Caption         =   "Contador de Operações não Fiscais Canceladas MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraContadoresTotNaoFiscaisMFD 
            Caption         =   "Contadores dos Totalizadores não Fiscais MFD"
         End
         Begin VB.Menu mnuInformaçõesDadosUltimaReducaoZMFD 
            Caption         =   "Dados da Última Redução Z MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraDataHoraUltimoDocMFD 
            Caption         =   "Data e Hora do Último Documento MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraDescTotNaoFiscaisMFD 
            Caption         =   "Descrição dos Totalizadores não Fiscais MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraFormasPagamentoMFD 
            Caption         =   "Formas de Pagamento MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraInscricaoEstadualMFD 
            Caption         =   "Inscrição Estadual MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraInscricaoMunicipalMFD 
            Caption         =   "Inscrição Municipal MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraRecebimentosMFD 
            Caption         =   "Leitura dos Recebimentos MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraMarcaModeloTipoImpMFD 
            Caption         =   "Marca, Modelo e Tipo da Impressora MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraMinutosEmitindoDocsFiscaisMFD 
            Caption         =   "Minutos Emitindo Documentos Fiscais MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraNumeroSerieMemoriaMFD 
            Caption         =   "Número de Série da Memória MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraNumeroSerieMFD 
            Caption         =   "Número de Série MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraPercentualLivreMemoria 
            Caption         =   "Percentual Livre da Memória MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraReducoesRestantesMFD 
            Caption         =   "Reduções Restantes MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraTamanhoTotalMFD 
            Caption         =   "Tamanho Total da Memória MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraTempoOperacionalMFD 
            Caption         =   "Tempo Operacional MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraTotalLivreMFD 
            Caption         =   "Total Livre MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraTotalizadoresParciaisMFD 
            Caption         =   "Totalizadores Parciais MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraValorFormaPagamentoMFD 
            Caption         =   "Valor da Forma Pagamento MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraValorTotalizadorNaoFiscalMFD 
            Caption         =   "Valor do Totalizador não Fiscal MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraVerificaEstadoImpressoraMFD 
            Caption         =   "Verifica Estado da Impressora MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraVerificaRelatorioGerencialMFD 
            Caption         =   "Verifica Relatório Gerencial MFD"
         End
         Begin VB.Menu mnuInformaçõesImpressoraVersaoMFD 
            Caption         =   "Versão do Firmware MFD"
         End
         Begin VB.Menu mnuInformaçõesVerificaCNFVAberto 
            Caption         =   "Verifica CNFV ou Relatório Gerencial Aberto MFD"
         End
         Begin VB.Menu mnuInformaçõesVerificaTempoCNFVAberto 
            Caption         =   "Verifica Tempo Restante do CNFV ou Relatório Gerencial Aberto MFD"
         End
         Begin VB.Menu mnuInformaçõesUFProprietario 
            Caption         =   "Retorna UF do Proprietário MFD"
         End
         Begin VB.Menu mnuInformaçõesGTReducaoZ 
            Caption         =   "Retorna o GT da Última Redução Z MFD"
         End
         Begin VB.Menu mnuInformaçõesDataMovimentoReducaoZ 
            Caption         =   "Retorna a Data do Movimento da Última Redução Z MFD"
         End
         Begin VB.Menu mnuInformaçõesSubtotalCNFNV 
            Caption         =   "Retorna o Subtotal do Comprovante de Recebimento MFD"
         End
         Begin VB.Menu mnuInformaçõesGTInicialFinal 
            Caption         =   "Retorna o GT Inicial e Final MFD"
         End
         Begin VB.Menu mnuInformaçõesCOOInicialFinal 
            Caption         =   "Retorna o COO Inicial e Final MFD"
         End
         Begin VB.Menu mnuInformaçõesFlagCorte 
            Caption         =   "Verifica o Flag de Corte MFD"
         End
      End
   End
   Begin VB.Menu mnuGavetaDinheiro 
      Caption         =   "&Gaveta de Dinheiro"
      Begin VB.Menu mnuGavetaDinheiroAcionaGaveta 
         Caption         =   "A&ciona Gaveta"
      End
      Begin VB.Menu mnuGavetaDinheiroEstadoGaveta 
         Caption         =   "Verifica E&stado da Gaveta"
      End
   End
   Begin VB.Menu mnuCheque 
      Caption         =   "&Cheque"
      Begin VB.Menu mnuChequeImprimeCheque 
         Caption         =   "Imprime C&heque..."
      End
      Begin VB.Menu mnuChequeImprimeChequeMFD 
         Caption         =   "Imprime Cheque MFD..."
      End
      Begin VB.Menu mnuChequeImprimeCopiaCheque 
         Caption         =   "Imprime Cópia do Cheque"
      End
      Begin VB.Menu mnuChequeLeituraChequeMFD 
         Caption         =   "Leitura do Cheque MFD"
      End
      Begin VB.Menu mnuChequeCancelaCheque 
         Caption         =   "Can&cela Impressão do Cheque"
      End
      Begin VB.Menu mnuChequeProgramaMoedaSingular 
         Caption         =   "Programa Moeda &Singular..."
      End
      Begin VB.Menu mnuChequeProgramaMoedaPlural 
         Caption         =   "Programa Moeda &Plural..."
      End
      Begin VB.Menu mnuChequeStatusCheque 
         Caption         =   "Stat&us do Cheque"
      End
      Begin VB.Menu mnuChequeIncluiCidadeFavorecido 
         Caption         =   "Inclui Ci&dade e Favorecido..."
      End
   End
   Begin VB.Menu mnuRestaurante 
      Caption         =   "R&estaurante"
      Begin VB.Menu mnuRestauranteAbreCupom 
         Caption         =   "A&bre Cupom..."
      End
      Begin VB.Menu mnuRestauranteRegistraVenda 
         Caption         =   "Re&gistra Venda..."
      End
      Begin VB.Menu mnuRestauranteCancelaVenda 
         Caption         =   "Cance&la Venda..."
      End
      Begin VB.Menu mnuRestauranteConferenciaMesa 
         Caption         =   "C&onferência de Mesa..."
      End
      Begin VB.Menu mnuRestauranteAbreConfMesa 
         Caption         =   "Abre Con&ferência de Mesa..."
      End
      Begin VB.Menu mnuRestauranteFechaConfMesa 
         Caption         =   "Fecha Conf&erência de Mesa..."
      End
      Begin VB.Menu mnuRestauranteFechaCupom 
         Caption         =   "Fec&ha Cupom..."
      End
      Begin VB.Menu mnuRestauranteFechaCupomContaDividida 
         Caption         =   "Fecha Cupom Conta &Dividida..."
      End
      Begin VB.Menu subFechaCupomResumido 
         Caption         =   "Fecha Cupom Resumido..."
      End
      Begin VB.Menu mnuRestauranteCancelaCupom 
         Caption         =   "Ca&ncela Cupom"
      End
      Begin VB.Menu mnuRestauranteTransferenciaItens 
         Caption         =   "Transferência de &Itens..."
      End
      Begin VB.Menu mnuRestauranteTransferenciaMesa 
         Caption         =   "Tr&ansferência de Mesa..."
      End
      Begin VB.Menu mnuRestauranteBar0 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRestauranteCardapio 
         Caption         =   "Imprime Cardá&pio"
      End
      Begin VB.Menu mnuRestauranteCardapioSerial 
         Caption         =   "Leitura do Cardápio pela &Serial"
      End
      Begin VB.Menu mnuRestauranteMesasAbertas 
         Caption         =   "&Relatório de Mesas em Aberto"
      End
      Begin VB.Menu mnuRestauranteMesasAbertasSerial 
         Caption         =   "Rela&tório pela Serial de Mesas Abertas"
      End
      Begin VB.Menu mnuRestauranteVendaSerial 
         Caption         =   "Leitura dos Registros de &Venda pela Serial..."
      End
      Begin VB.Menu mnuRestauranteBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRestauranteMemoriaLivre 
         Caption         =   "Verifica &Memória Livre"
      End
   End
   Begin VB.Menu menuOutras 
      Caption         =   "Outra&s"
      Begin VB.Menu subAberturaDoDia 
         Caption         =   "Abertura do &Dia..."
      End
      Begin VB.Menu subDadosSintegra 
         Caption         =   "Dados Sintegra"
      End
      Begin VB.Menu subDownloadMF 
         Caption         =   "Download MF (Memória Fiscal)"
      End
      Begin VB.Menu subDownloadMFD 
         Caption         =   "Download MFD..."
      End
      Begin VB.Menu subFechamentoDoDia 
         Caption         =   "&Fechamento do Dia..."
      End
      Begin VB.Menu subImprimeConfiguracoesDaImpressora 
         Caption         =   "Imprime &Configurações da Impressora"
      End
      Begin VB.Menu subImprimeDepartamentos 
         Caption         =   "Imprime D&epartamentos"
      End
      Begin VB.Menu subMapaResumo 
         Caption         =   "Mapa Resumo"
      End
      Begin VB.Menu subMapaResumoMFD 
         Caption         =   "Mapa Resumo MFD"
      End
      Begin VB.Menu subRegistrosTipo60 
         Caption         =   "Registros Tipo 60"
      End
      Begin VB.Menu subVerificaImpressoraLigada 
         Caption         =   "Verifica Impressora &Ligada"
      End
      Begin VB.Menu subVerificaModoOperacao 
         Caption         =   "Verifica Modo &Operação"
      End
      Begin VB.Menu subAtivaDesativaCorte 
         Caption         =   "Ativa/Desativa Corte Próximo Documento"
      End
      Begin VB.Menu mnuOutrasSeparador1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOutrasHabilitaRetornoEstendidoMFD 
         Caption         =   "Habilita Retorno Estendido MFD"
      End
   End
   Begin VB.Menu mnuUtilidades 
      Caption         =   "Utilidades"
      Begin VB.Menu subBalanca 
         Caption         =   "Balança..."
      End
      Begin VB.Menu subCarne 
         Caption         =   "Carnê..."
      End
   End
   Begin VB.Menu Sobre 
      Caption         =   "So&bre"
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub MDIForm_Load()
    Me.Left = GetSetting(App.Title, "Settings", "MainLeft", 1000)
    Me.Top = GetSetting(App.Title, "Settings", "MainTop", 1000)
    Me.Width = GetSetting(App.Title, "Settings", "MainWidth", 6500)
    Me.Height = GetSetting(App.Title, "Settings", "MainHeight", 6500)
    LocalRetorno = LeParametrosIni("Sistema", "Retorno")
    If LocalRetorno = "-2" Then
        LocalRetorno = "0" 'devolve o retorno na variavel
    Else
        LocalRetorno = Left(LocalRetorno, 1)
    End If
    
    ArqRetorno = LeParametrosIni("Sistema", "Path")
    If Trim(ArqRetorno) <> "" Then
        If Right(ArqRetorno, 1) <> "\" Then
            ArqRetorno = ArqRetorno + "\"
        End If
    End If
    ArqRetorno = ArqRetorno + "Retorno.txt"
    
'    Retorno = Bematech_FI_AbrePortaSerial()
 '   Call VerificaRetornoImpressora("", "", "BemaFI32")
    
  '  If Retorno = -4 Or Retorno = -5 Then
   '     mnuCupomFiscal.Enabled = False
    '    mnuOperaçõesNaoFiscais.Enabled = False
     '   mnuRelatóriosFiscais.Enabled = False
      '  mnuInicialização.Enabled = False
       ' mnuInformaçõesImpressora.Enabled = False
  '      mnuGavetaDinheiro.Enabled = False
   '     mnuCheque.Enabled = False
    '    mnuRestaurante.Enabled = False
     '   menuOutras.Enabled = False
    'End If
        
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    If Me.WindowState <> vbMinimized Then
        SaveSetting App.Title, "Settings", "MainLeft", Me.Left
        SaveSetting App.Title, "Settings", "MainTop", Me.Top
        SaveSetting App.Title, "Settings", "MainWidth", Me.Width
        SaveSetting App.Title, "Settings", "MainHeight", Me.Height
    End If
    Call mnuSair_Click
End Sub


Private Sub mnuAbreComprovanteNãoFiscalVinculado_Click()
    frmAbreComprovanteVinculado.Show 1
End Sub

Private Sub mnuAbreComprovanteNãoFiscalVinculadoMFD_Click()
    frmAbreComprovanteVinculadoMFD.Show 1
End Sub

Private Sub mnuAbreRecebimentoNaoFiscalMFD_Click()
    frmAbreCupomMFD.Tag = "RECEB NAO FISCAL MFD"
    frmAbreCupomMFD.Caption = "Recebimento não Fiscal"
    frmAbreCupomMFD.Show 1
    frmAbreCupomMFD.Tag = ""
    frmAbreCupomMFD.Caption = "Abertura do Cupom"
End Sub

Private Sub mnuAbreRelatórioGerencialMFD_Click()
    Retorno = Bematech_FI_AbreRelatorioGerencialMFD("01")
    Call VerificaRetornoImpressora("", "", "Relatório Gerencial")
End Sub


Private Sub mnuAcrescimoDescontoSubtotalRecebimentoNaoFiscalMFD_Click()
    Load frmIniciaFechamentoCupom
    frmIniciaFechamentoCupom.Caption = "Acréscimo ou Desconto no SubTotal"
    frmIniciaFechamentoCupom.Tag = "ACREDESC SUBTOTAL RECEBIMENTO MFD"
    
    frmIniciaFechamentoCupom.Show 1
    
    frmIniciaFechamentoCupom.Caption = "Inicia o Fechamento do Cupom"
    frmIniciaFechamentoCupom.Tag = ""
End Sub

Private Sub mnuBalanca_Click()

End Sub

Private Sub mnuCancelaAcrescimoDescontoRecebimentoNaoFiscalMFD_Click()
    Load frmCancelamentoAcrescimoDesconto
    frmCancelamentoAcrescimoDesconto.Caption = "Cancelamento de Acréscimo/Desconto no SubTotal"
    frmCancelamentoAcrescimoDesconto.Label1.Visible = False
    frmCancelamentoAcrescimoDesconto.Text1.Visible = False
    frmCancelamentoAcrescimoDesconto.optAcrescimo.Left = 840
    frmCancelamentoAcrescimoDesconto.optDesconto.Left = 840
    frmCancelamentoAcrescimoDesconto.optDesconto.Top = 960
    frmCancelamentoAcrescimoDesconto.Tag = "CANC ACREDESC SUBTOTAL REC MFD"
    
    frmCancelamentoAcrescimoDesconto.Show 1
    frmCancelamentoAcrescimoDesconto.Caption = "Inicia o Fechamento do Cupom"
    frmCancelamentoAcrescimoDesconto.Label1.Visible = True
    frmCancelamentoAcrescimoDesconto.Text1.Visible = True
    frmCancelamentoAcrescimoDesconto.optAcrescimo.Left = 120
    frmCancelamentoAcrescimoDesconto.optDesconto.Left = 1560
    frmCancelamentoAcrescimoDesconto.optDesconto.Top = 480
    frmCancelamentoAcrescimoDesconto.Tag = ""
End Sub

Private Sub mnuCancelaRecebimentoNaoFiscalMFD_Click()
    frmAbreCupomMFD.Tag = "CANC RECEB NAO FISCAL MFD"
    frmAbreCupomMFD.Caption = "Cancelamento do Recebimento não Fiscal"
    frmAbreCupomMFD.Show 1
    frmAbreCupomMFD.Tag = ""
    frmAbreCupomMFD.Caption = "Abertura do Cupom"
End Sub

Private Sub mnuChequeCancelaCheque_Click()
    Retorno = Bematech_FI_CancelaImpressaoCheque()
    Call VerificaRetornoImpressora("", "", "Cancelamento do Cheque")
End Sub

Private Sub mnuChequeImprimeCheque_Click()
    frmCheque.Frame1.Height = 2385
    frmCheque.cmdFechar.Top = 2700
    frmCheque.cmdImprimir.Top = 2700
    frmCheque.Height = 3615
    frmCheque.Show 1
    frmCheque.Frame1.Height = 3015
    frmCheque.cmdFechar.Top = 3300
    frmCheque.cmdImprimir.Top = 3300
    frmCheque.Height = 4245
End Sub

Private Sub mnuChequeImprimeChequeMFD_Click()
    frmCheque.Tag = "MFD"
    frmCheque.Show 1
    frmCheque.Tag = ""
End Sub

Private Sub mnuChequeImprimeCopiaCheque_Click()
    Retorno = Bematech_FI_ImprimeCopiaCheque()
    Call VerificaRetornoImpressora("", "", "Impressão de Cópia do Cheque")
End Sub

Private Sub mnuChequeIncluiCidadeFavorecido_Click()
    frmCidadeFavorecido.Show 1
End Sub


Private Sub mnuChequeLeituraChequeMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************
    
    Dim CodigoCMC7 As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        CodigoCMC7 = Space(1)
    Else
        CodigoCMC7 = Space(36)
    End If

    Retorno = Bematech_FI_LeituraChequeMFD(CodigoCMC7)
    Call VerificaRetornoImpressora("Código CMC7: ", CodigoCMC7, "Leitura do Cheque")
End Sub

Private Sub mnuChequeProgramaMoedaPlural_Click()
    frmMoedaSingular_MoedaPlural.Caption = "Programação da Moeda no Plural"
    frmMoedaSingular_MoedaPlural.lblLabel1 = "Nome da Moeda no Plural:"
    frmMoedaSingular_MoedaPlural.txtMoeda = "Reais"
    frmMoedaSingular_MoedaPlural.txtMoeda.MaxLength = 22
    Funcao = 2
    frmMoedaSingular_MoedaPlural.Show 1
    Funcao = 0
End Sub

Private Sub mnuChequeProgramaMoedaSingular_Click()
    frmMoedaSingular_MoedaPlural.Caption = "Programação da Moeda no Singular"
    frmMoedaSingular_MoedaPlural.lblLabel1 = "Nome da Moeda no Singular:"
    frmMoedaSingular_MoedaPlural.txtMoeda = "Real"
    frmMoedaSingular_MoedaPlural.txtMoeda.MaxLength = 19
    Funcao = 1
    frmMoedaSingular_MoedaPlural.Show 1
    Funcao = 0
End Sub

Private Sub mnuChequeStatusCheque_Click()
    Dim StatusCheque As Integer
    Dim DescricaoStatusCheque As String
    
    StatusCheque = 0
    Retorno = Bematech_FI_VerificaStatusCheque(StatusCheque)
    DescricaoStatusCheque = Str(StatusCheque)
    DescricaoStatusCheque = DescricaoStatusCheque & vbCr & vbLf & vbLf
    DescricaoStatusCheque = DescricaoStatusCheque & AnalisaStatusCheque(StatusCheque)
    
    Call VerificaRetornoImpressora("Status do Cheque: ", DescricaoStatusCheque, "Status do Cheque")
End Sub

Private Sub mnuCupomFiscaCancelalAcrescimoDescontoSubtotalMFD_Click()
    Load frmCancelamentoAcrescimoDesconto
    frmCancelamentoAcrescimoDesconto.Caption = "Cancelamento de Acréscimo/Desconto no SubTotal"
    frmCancelamentoAcrescimoDesconto.Label1.Visible = False
    frmCancelamentoAcrescimoDesconto.Text1.Visible = False
    frmCancelamentoAcrescimoDesconto.optAcrescimo.Left = 840
    frmCancelamentoAcrescimoDesconto.optDesconto.Left = 840
    frmCancelamentoAcrescimoDesconto.optDesconto.Top = 960
    frmCancelamentoAcrescimoDesconto.Tag = "CancAcreDescSubTotal"
    
    frmCancelamentoAcrescimoDesconto.Show 1
    frmCancelamentoAcrescimoDesconto.Caption = "Inicia o Fechamento do Cupom"
    frmCancelamentoAcrescimoDesconto.Label1.Visible = True
    frmCancelamentoAcrescimoDesconto.Text1.Visible = True
    frmCancelamentoAcrescimoDesconto.optAcrescimo.Left = 120
    frmCancelamentoAcrescimoDesconto.optDesconto.Left = 1560
    frmCancelamentoAcrescimoDesconto.optDesconto.Top = 480
    frmCancelamentoAcrescimoDesconto.Tag = ""
    
End Sub

Private Sub mnuCupomFiscalAbreBilhetePassagem_Click()
    frmBilhetePassagem.Show
End Sub

Private Sub mnuCupomFiscalAbreBilhetePassagemMFD_Click()
    frmBilhetePassagemMFD.Show 1
End Sub

Private Sub mnuCupomFiscalAbreCupomMFD_Click()
    frmAbreCupomMFD.Show 1
End Sub

Private Sub mnuCupomFiscalAcrescimoDescontoItemMFD_Click()
    
    Load frmIniciaFechamentoCupom
    frmIniciaFechamentoCupom.Caption = "Acréscimo ou Desconto no Item"
    frmIniciaFechamentoCupom.Height = 3345
    frmIniciaFechamentoCupom.Frame1.Top = 600
    frmIniciaFechamentoCupom.Frame2.Top = 600
    frmIniciaFechamentoCupom.cmdCancelar.Top = 2400
    frmIniciaFechamentoCupom.cmdOK.Top = 2400
    frmIniciaFechamentoCupom.Tag = "AcreDesc MFD"
    
    frmIniciaFechamentoCupom.Show 1
    
    frmIniciaFechamentoCupom.Height = 3345
    frmIniciaFechamentoCupom.Frame1.Top = 600
    frmIniciaFechamentoCupom.Frame2.Top = 600
    frmIniciaFechamentoCupom.cmdCancelar.Top = 2400
    frmIniciaFechamentoCupom.cmdOK.Top = 2400
    frmIniciaFechamentoCupom.Tag = ""
    frmIniciaFechamentoCupom.Caption = "Inicia o Fechamento do Cupom"
    
    
End Sub

Private Sub mnuCupomFiscalAcrescimoDescontoSubtotalMFD_Click()
    Load frmIniciaFechamentoCupom
    frmIniciaFechamentoCupom.Caption = "Acréscimo ou Desconto no SubTotal"
    frmIniciaFechamentoCupom.Tag = "AcreDesc SubTotal MFD"
    
    frmIniciaFechamentoCupom.Show 1
    
    frmIniciaFechamentoCupom.Caption = "Inicia o Fechamento do Cupom"
    frmIniciaFechamentoCupom.Tag = ""
    
End Sub

Private Sub mnuCupomFiscalAutenticacaoDocumentos_Click()
    Retorno = Bematech_FI_Autenticacao()
    Call VerificaRetornoImpressora("", "", "Autenticação de Documentos")
End Sub

Private Sub mnuCupomFiscalAutenticacaoDocumentosMFD_Click()
    frmDepartamentoTotalizador.Caption = "Autenticação"
    frmDepartamentoTotalizador.lblIndice = "Avanço de Linha:"
    frmDepartamentoTotalizador.lblDescricao = "Texto:"
    frmDepartamentoTotalizador.txtDescricao.MaxLength = 48
    Funcao = 4
    frmDepartamentoTotalizador.Show 1
    Funcao = 0
End Sub

Private Sub mnuCupomFiscalCancelaAcrescimoDescontoItemMFD_Click()
    frmCancelamentoAcrescimoDesconto.Show 1
End Sub

Private Sub mnuCupomFiscalCancelaCupomMFD_Click()
    frmAbreCupomMFD.Tag = "CancelaCupomMFD"
    frmAbreCupomMFD.Caption = "Cancelamento do Cupom"
    frmAbreCupomMFD.Show 1
    frmAbreCupomMFD.Tag = ""
    frmAbreCupomMFD.Caption = "Abertura do Cupom"
End Sub

Private Sub mnuCupomFiscalCupomAdicional_Click()
    Retorno = Bematech_FI_CupomAdicionalMFD()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Adicional")
End Sub

Private Sub mnuCupomFiscalEfetuaFormaPagamentoMFD_Click()
    frmEfetuaFormaPagamento.Tag = "FormaPagtoMFD"
    frmEfetuaFormaPagamento.Height = 2925
    frmEfetuaFormaPagamento.Frame1.Height = 2415
    frmEfetuaFormaPagamento.txtParcelas.Visible = True
    
    frmEfetuaFormaPagamento.Show 1
    
    frmEfetuaFormaPagamento.Tag = ""
    frmEfetuaFormaPagamento.Height = 2160
    frmEfetuaFormaPagamento.Frame1.Height = 1680
    frmEfetuaFormaPagamento.txtParcelas.Visible = False
    
End Sub

Private Sub mnuCupomFiscalIniciaFechamentoCupomMFd_Click()
    frmIniciaFechamentoRecebimentoMFD.Tag = "CUPOM MFD"
    frmIniciaFechamentoRecebimentoMFD.Caption = "Inicia o Fechamento do Cupom"
    frmIniciaFechamentoRecebimentoMFD.Show 1
    frmIniciaFechamentoRecebimentoMFD.Tag = ""
    frmIniciaFechamentoRecebimentoMFD.Caption = "Inicia o Fechamento do Recebimento não Fiscal"
End Sub


Private Sub mnuCupomFiscalTerminaFechamentoCupomCodigoBarras_Click()
        
    Dim Codigo As String
    
    'Tipo do código - EAN13, EAN8, CODABAR, etc...
    'Altura  - valor inteiro entre 1 e 255. O default é 162
    'Largura - valor inteiro entre 0 e 2:
    '          0 - barras finas
    '          1 - médias (default)
    '          2 - grossas
    '
    'PosicaoCaracteres - 0 - nao imprime os carac.
    '                    1 - carac. acima do codigo
    '                    2 - carac. abaixo do codigo
    '                    3 - acima e abaixo
    '
    'Fonte             - 0 - Normal
    '                    1 - Condensado
    '
    'Margem            - valor entre 0 e 575: O valor default é 0.
    'CorrecaoErros     - valor numérico entre 0-8
    'Colunas           - valor numérico entre 0-30
    '                    (0 - Utiliza o maximo de colunas que o mecanismo permitir)
    '
    'Obs: os parametros CorrecaoErros e Colunas são utilizados apenas no
    '     código PDF-417
    
'    Retorno = Bematech_FI_TerminaFechamentoCupomCodigoBarrasMFD("Bematech - Nosso Negocio é automação comercial", _
'                        "EAN13", "123456789012", 100, 1, 0, 0, 30, 0, 0)
'
 '   Codigo = Codigo + " !#$%&'()*+,-./0123456789:;<=>?@ABCDEFGHIJKLMNOPQRSTUVWXYZ"
  '  Codigo = Codigo + "[\]^_`abcdefghijklmnopqrstuvwxyz{|}~€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”"
   ' Codigo = Codigo + "•–—˜™š›œžŸ ¡¢£¤¥¦§¨©ª«¬­®¯°±²³´µ¶·¸¹º»¼½¾¿ÀÁÂÃÄÅÆÇÈÉÊËÌÍÎ"
    'Codigo = Codigo + "ÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæçèéêëìíîïðñòóôõö÷øùúûüýþÿ"
    
    'Retorno = Bematech_FI_TerminaFechamentoCupomCodigoBarrasMFD("", _
     '                   "PDF417", Codigo, 100, 1, 0, 0, 30, 5, 0)
                        
    'Call VerificaRetornoImpressora("", "", "Fechamento do Cupom")
    
    frmCodigoBarra.Show 1
    
End Sub

Private Sub mnuCupomFiscaSubTotalizaCupomMFD_Click()
    Retorno = Bematech_FI_SubTotalizaCupomMFD()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "SubTotalização do Cupom")
End Sub

Private Sub mnuCupomFiscaTotalizaCupom_Click()
    Retorno = Bematech_FI_TotalizaCupomMFD()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Totalização do Cupom")
End Sub

Private Sub mnuEfetuaFormaPagamentoRecebimentoNaoFiscalMFD_Click()
    frmEfetuaFormaPagamento.Tag = "FormaPagtoMFD"
    frmEfetuaFormaPagamento.Height = 2925
    frmEfetuaFormaPagamento.Frame1.Height = 2415
    frmEfetuaFormaPagamento.txtParcelas.Visible = True
    
    frmEfetuaFormaPagamento.Show 1
    
    frmEfetuaFormaPagamento.Tag = ""
    frmEfetuaFormaPagamento.Height = 2160
    frmEfetuaFormaPagamento.Frame1.Height = 1680
    frmEfetuaFormaPagamento.txtParcelas.Visible = False
End Sub

Private Sub mnuEfetuaRecebimentoNaoFiscalMFD_Click()
    frmRecebimentoNaoFiscalMFD.Show 1
End Sub

Private Sub mnuEstornoComprovanteNãoFiscalVinculadoMFD_Click()
    frmAbreCupomMFD.Tag = "ESTORNO VINCULADO MFD"
    frmAbreCupomMFD.Caption = "Cancelamento do Recebimento não Fiscal"
    frmAbreCupomMFD.Show 1
    frmAbreCupomMFD.Tag = ""
    frmAbreCupomMFD.Caption = "Abertura do Cupom"
End Sub

Private Sub mnuFechaComprovanteNaoFiscalVinculado_Click()
    Retorno = Bematech_FI_FechaComprovanteNaoFiscalVinculado()
    Call VerificaRetornoImpressora("", "", "Fechamento do Comprovante Não Fiscal Vinculado")
End Sub

Private Sub mnuCupomFiscalAumentaDescriçãoItem_Click()
    frmAumentandoDescricaoItem.Show 1
End Sub

Private Sub mnuCupomFiscalUsaUnidadeMedida_Click()
    frmUnidadeMedida_SimboloMoeda.Caption = "Utilização da Unidade de Medida"
    frmUnidadeMedida_SimboloMoeda.lblLabel1 = "Unidade de Medida:"
    Funcao = 1
    frmUnidadeMedida_SimboloMoeda.Show 1
    Funcao = 0
End Sub

Private Sub mnuCupomFiscalEstornoFormaPagamento_Click()
    frmEstornoFormaPagamento.Show 1
    End Sub

Private Sub mnuCupomFiscalFechaCupomResumidamente_Click()
    frmFechaCupomResumido.Caption = "Fecha Cupom Resumido"
    frmFechaCupomResumido.Show 1
    End Sub

Private Sub mnuCupomFiscalTerminaFechamentoCupom_Click()
    frmTerminaFechamentoCupom.Show 1
End Sub

Private Sub mnuCupomFiscalEfetuaFormaPagamento_Click()
    frmEfetuaFormaPagamento.Show 1
End Sub

Private Sub mnuCupomFiscalIniciaFechamentoCupom_Click()
    frmIniciaFechamentoCupom.Show
End Sub

Private Sub mnuCupomFiscalCancelaCupom_Click()
    Retorno = Bematech_FI_CancelaCupom()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
End Sub

Private Sub mnuCupomFiscalCancelaItemGenerico_Click()
    frmCancelaItemGenerico.Show 1
End Sub

Private Sub mnuCupomFiscalCancelaItemAnterior_Click()
    Retorno = Bematech_FI_CancelaItemAnterior()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
End Sub

Private Sub mnuCupomFiscalVendeItemDepartamento_Click()
    frmVendaItemDepartamento.Show
End Sub

Private Sub mnuCupomFiscalVendeItem_Click()
    frmVendaItem.Show
End Sub

Private Sub mnuCupomFiscalAbreCupom_Click()
    frmCGC_CPF.Show 1
End Sub

Private Sub mnuFechaRecebimentoNaoFiscalMFD_Click()
    frmTerminaFechamentoCupom.Caption = "Termina o Fechamento do Recebimento"
    frmTerminaFechamentoCupom.Tag = "FECHAMENTO RECEBIMENTO MFD"
    frmTerminaFechamentoCupom.Show 1
    frmTerminaFechamentoCupom.Caption = "Termina o Fechamento do Cupom"
    frmTerminaFechamentoCupom.Tag = ""
End Sub

Private Sub mnuFechaRelatórioGerencial_Click()
    Retorno = Bematech_FI_FechaRelatorioGerencial()
    Call VerificaRetornoImpressora("", "", "Fechamento do Relatório Gerencial")
End Sub


Private Sub mnuGavetaDinheiroAcionaGaveta_Click()
    Retorno = Bematech_FI_AcionaGaveta()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Acionamento da Gaveta")
End Sub

Private Sub mnuGavetaDinheiroEstadoGaveta_Click()
    Dim EstadoGaveta As Integer
    EstadoGaveta = 0
    Retorno = Bematech_FI_VerificaEstadoGaveta(EstadoGaveta)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("Estado da Gaveta: ", Str(EstadoGaveta), "Estado da Gaveta")
End Sub



Private Sub mnuInformaçõesCOOInicialFinal_Click()
   Dim cCOOInicial As String
   Dim cCOOFinal As String
   Dim cRetGT As String
   cCOOInicial = Space(6)
   cCOOFinal = Space(6)
   Retorno = Bematech_FI_InicioFimCOOsMFD(cCOOInicial, cCOOFinal)
   cRetGT = "COO Inicial: " & cCOOInicial & Chr(13) & "COO Final: " & cCOOFinal
   Call VerificaRetornoImpressora(" ", cRetGT, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesDadosUltimaReducaoZ_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim DadosReducao As String
    Dim DadosReducaoAux As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        DadosReducao = Space(1)
    Else
        DadosReducao = Space(631)
    End If

    Retorno = Bematech_FI_DadosUltimaReducao(DadosReducao)
    DadosReducaoAux = vbCr & vbLf & vbLf & DadosReducao
    Call VerificaRetornoImpressora("Dados da Ultima Redução: ", DadosReducaoAux, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesDadosUltimaReducaoZMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim DadosReducao As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        DadosReducao = Space(1)
    Else
        DadosReducao = Space(1278)
    End If

    Retorno = Bematech_FI_DadosUltimaReducaoMFD(DadosReducao)
    Call VerificaRetornoImpressora("Dados da Ultima Redução: " + vbCr & vbLf & vbLf, DadosReducao, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesDataMovimentoReducaoZ_Click()
   Dim cDataMovimento As String
   cDataMovimento = Space(6)
   Retorno = Bematech_FI_DataMovimentoUltimaReducaoMFD(cDataMovimento)
   Call VerificaRetornoImpressora("Data Movimento Última Redução Z: ", cDataMovimento, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesFlagCorte_Click()
   Dim iFlag As Integer
   Retorno = Bematech_FI_VerificaFlagCorteMFD(iFlag)
   Call VerificaRetornoImpressora("Flag de Corte: ", Str(iFlag), "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesGTInicialFinal_Click()
   Dim cGTInicial As String
   Dim cGTFinal As String
   Dim cRetGT As String
   cGTInicial = Space(18)
   cGTFinal = Space(18)
   Retorno = Bematech_FI_InicioFimGTsMFD(cGTInicial, cGTFinal)
   cRetGT = "GT Inicial: " & cGTInicial & Chr(13) & "GT Final: " & cGTFinal
   Call VerificaRetornoImpressora(" ", cRetGT, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesGTReducaoZ_Click()
   Dim cGT As String
   cGT = Space(18)
   Retorno = Bematech_FI_GrandeTotalUltimaReducaoMFD(cGT)
   Call VerificaRetornoImpressora("GT Última Redução Z: ", cGT, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraAcrescimos_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ValorAcrescimos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ValorAcrescimos = Space(1)
    Else
        ValorAcrescimos = Space(14)
    End If

    Retorno = Bematech_FI_Acrescimos(ValorAcrescimos)
    ValorAcrescimos = Mid(ValorAcrescimos, 1, 12) & "," & Mid(ValorAcrescimos, 13, 2)
    Call VerificaRetornoImpressora("Valor dos Acréscimos: ", ValorAcrescimos, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraAliquotasCadastradas_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Aliquotas As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Aliquotas = Space(1)
    Else
        Aliquotas = Space(79)
    End If

    Retorno = Bematech_FI_RetornoAliquotas(Aliquotas)
    Call VerificaRetornoImpressora("Alíquotas Cadastradas: ", Aliquotas, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraAliquotasISS_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Aliquotas As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Aliquotas = Space(1)
    Else
        Aliquotas = Space(79)
    End If

    Retorno = Bematech_FI_VerificaAliquotasIss(Aliquotas)
    Call VerificaRetornoImpressora("Alíquotas de ISS: ", Aliquotas, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraBilhetePassagem_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ContadorBilhete As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ContadorBilhete = Space(1)
    Else
        ContadorBilhete = Space(6)
    End If
    
    Retorno = Bematech_FI_ContadorBilhetePassagem(ContadorBilhete)
    Call VerificaRetornoImpressora("Contador de Bilhete de Passagem: ", ContadorBilhete, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraCaixa_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroCaixa As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroCaixa = Space(1)
    Else
        NumeroCaixa = Space(4)
    End If
    
    Retorno = Bematech_FI_NumeroCaixa(NumeroCaixa)
    Call VerificaRetornoImpressora("Número do Caixa: ", NumeroCaixa, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraCancelamentos_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************
    
    Dim ValorCancelamentos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ValorCancelamentos = Space(1)
    Else
        ValorCancelamentos = Space(14)
    End If

    Retorno = Bematech_FI_Cancelamentos(ValorCancelamentos)
    ValorCancelamentos = Mid(ValorCancelamentos, 1, 12) & "," & Mid(ValorCancelamentos, 13, 2)
    Call VerificaRetornoImpressora("Valor dos Cancelamentos: ", ValorCancelamentos, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraCGCIE_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim CGC As String
    Dim IE  As String
    Dim CGCIE As String
            
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        CGC = Space(1)
        IE = Space(1)
    Else
        CGC = Space(18)
        IE = Space(15)
    End If
    
    Retorno = Bematech_FI_CGC_IE(CGC, IE)
    CGCIE = "CGC: " & CGC & vbCrLf _
    & " IE    : " & IE
    Call VerificaRetornoImpressora(" ", CGCIE, "Informações da Impressora")
   
End Sub

Private Sub mnuInformaçõesImpressoraCliche_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Cliche As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Cliche = Space(1)
    Else
        Cliche = Space(186)
    End If
    
    Retorno = Bematech_FI_ClicheProprietario(Cliche)
    Call VerificaRetornoImpressora("Cliche do Proprietario: " + vbCrLf, Cliche, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraCNPJMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim CNPJ As String
            
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        CNPJ = Space(1)
    Else
        CNPJ = Space(20)
    End If
    
    Retorno = Bematech_FI_CNPJMFD(CNPJ)
    Call VerificaRetornoImpressora(" ", "CNPJ : " + CNPJ, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraComprovantesNaoFiscaisNaoEmitidosMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Comprovantes As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Comprovantes = Space(1)
    Else
        Comprovantes = Space(4)
    End If
    
    Retorno = Bematech_FI_ComprovantesNaoFiscaisNaoEmitidosMFD(Comprovantes)
    Call VerificaRetornoImpressora("Comprovantes não Fiscais não Emitidos: ", Comprovantes, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadorComprovantesCreditoMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Comprovantes As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Comprovantes = Space(1)
    Else
        Comprovantes = Space(4)
    End If
    
    Retorno = Bematech_FI_ContadorComprovantesCreditoMFD(Comprovantes)
    Call VerificaRetornoImpressora("Contador de Comprovantes de Crédito: ", Comprovantes, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadorCupomFiscalMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ContadorCupom As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ContadorCupom = Space(1)
    Else
        ContadorCupom = Space(6)
    End If
    
    Retorno = Bematech_FI_ContadorCupomFiscalMFD(ContadorCupom)
    Call VerificaRetornoImpressora("Contador de Cupom Fiscal: ", ContadorCupom, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadoresTotNaoFiscais_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(44)
    End If
    
    Retorno = Bematech_FI_ContadoresTotalizadoresNaoFiscais(Totalizadores)
    Call VerificaRetornoImpressora("Contadores não Fiscais: ", Totalizadores, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadoresTotNaoFiscaisMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(149)
    End If
    
    Retorno = Bematech_FI_ContadoresTotalizadoresNaoFiscaisMFD(Totalizadores)
    Call VerificaRetornoImpressora("Contadores não Fiscais: ", Totalizadores, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadorFitaDetalheMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ContadorFitaDetalhe As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ContadorFitaDetalhe = Space(1)
    Else
        ContadorFitaDetalhe = Space(6)
    End If
    
    Retorno = Bematech_FI_ContadorFitaDetalheMFD(ContadorFitaDetalhe)
    Call VerificaRetornoImpressora("Contador de Fita Detalhe: ", ContadorFitaDetalhe, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadorOperacoesNaoFiscaisCanceladasMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ContadorNaoFiscais As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ContadorNaoFiscais = Space(1)
    Else
        ContadorNaoFiscais = Space(4)
    End If
    
    Retorno = Bematech_FI_ContadorOperacoesNaoFiscaisCanceladasMFD(ContadorNaoFiscais)
    Call VerificaRetornoImpressora("Operações não Fiscais Canceladas: ", ContadorNaoFiscais, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraContadorRelatorioGerencial_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ContadorRelatorios As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ContadorRelatorios = Space(1)
    Else
        ContadorRelatorios = Space(6)
    End If
    
    Retorno = Bematech_FI_ContadorRelatoriosGerenciaisMFD(ContadorRelatorios)
    Call VerificaRetornoImpressora("Contador de Relatórios Gerenciais: ", ContadorRelatorios, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraDataHora_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Data As String
    Dim Hora As String
    Dim DataHora As String
    
    If (LocalRetorno = "1") Then
        Data = Space(1)
        Hora = Space(1)
    Else
        Data = Space(6)
        Hora = Space(6)
    End If
    
    Retorno = Bematech_FI_DataHoraImpressora(Data, Hora)
    DataHora = Mid(Data, 1, 2) & "/" & Mid(Data, 3, 2) & "/" & Mid(Data, 5, 2) & "  " _
    & Mid(Hora, 1, 2) & ":" & Mid(Hora, 3, 2) & ":" & Mid(Hora, 5, 2)
    Call VerificaRetornoImpressora("Data e Hora da Impressora: ", DataHora, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraDataHoraUltimoDocMFD_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim DataHoraAux As String
    Dim DataHora As String
    
    If (LocalRetorno = "1") Then
        DataHoraAux = Space(1)
    Else
        DataHoraAux = Space(12)
    End If
    
    Retorno = Bematech_FI_DataHoraUltimoDocumentoMFD(DataHoraAux)
    DataHora = Mid(DataHoraAux, 1, 2) & "/" & Mid(DataHoraAux, 3, 2) & "/" & Mid(DataHoraAux, 5, 2) & "  " _
    & Mid(DataHoraAux, 7, 2) & ":" & Mid(DataHoraAux, 9, 2) & ":" & Mid(DataHoraAux, 11, 2)
    Call VerificaRetornoImpressora("Data e Hora do Último Documento Emitido: ", DataHora, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraDataMovimento_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim DataMovimento As String
    
    If (LocalRetorno = "1") Then
        DataMovimento = Space(1)
    Else
        DataMovimento = Space(6)
    End If
    
    Retorno = Bematech_FI_DataMovimento(DataMovimento)
    DataMovimento = Mid(DataMovimento, 1, 2) & "/" & Mid(DataMovimento, 3, 2) & "/" & Mid(DataMovimento, 5, 2)
    Call VerificaRetornoImpressora("Data do Movimento: ", DataMovimento, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraDataReducao_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim DataReducao As String
    
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Data As String
    Dim Hora As String
    Dim DataHora As String
    
    If (LocalRetorno = "1") Then
        Data = Space(1)
        Hora = Space(1)
    Else
        Data = Space(6)
        Hora = Space(6)
    End If
    
    Retorno = Bematech_FI_DataHoraReducao(Data, Hora)
    DataHora = Mid(Data, 1, 2) & "/" & Mid(Data, 3, 2) & "/" & Mid(Data, 5, 2) & "  " _
    & Mid(Hora, 1, 2) & ":" & Mid(Hora, 3, 2) & ":" & Mid(Hora, 5, 2)
    Call VerificaRetornoImpressora("Data e Hora da Redução: ", DataHora, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraDepartamentos_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Departamentos As String
    Dim DepartamentosAux As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Departamentos = Space(1)
    Else
        Departamentos = Space(1019)
    End If

    Retorno = Bematech_FI_VerificaDepartamentos(Departamentos)
    DepartamentosAux = vbCr & vbLf & vbLf & Departamentos
    Call VerificaRetornoImpressora("Departamentos: ", DepartamentosAux, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraDescontos_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ValorDescontos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ValorDescontos = Space(1)
    Else
        ValorDescontos = Space(14)
    End If

    Retorno = Bematech_FI_Descontos(ValorDescontos)
    ValorDescontos = Mid(ValorDescontos, 1, 12) & "," & Mid(ValorDescontos, 13, 2)
    Call VerificaRetornoImpressora("Valor dos Descontos: ", ValorDescontos, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraDescTotNaoFiscais_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(179)
    End If
    
    Retorno = Bematech_FI_VerificaTotalizadoresNaoFiscais(Totalizadores)
    Call VerificaRetornoImpressora("Totalizadores não Fiscais: " + vbCrLf, Totalizadores, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraDescTotNaoFiscaisMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(599)
    End If
    
    Retorno = Bematech_FI_VerificaTotalizadoresNaoFiscaisMFD(Totalizadores)
    Call VerificaRetornoImpressora("Totalizadores não Fiscais: " + vbCrLf, Totalizadores, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraFlagEpromConectada_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************
    Dim Flag As String
    
    Flag = Space(1)

    Retorno = Bematech_FI_VerificaEpromConectada(Flag)
    
    If Flag = "1" Then
        Flag = "Conectada"
    Else
        Flag = "desconectada"
    End If
    Call VerificaRetornoImpressora("Eprom: ", Flag, "Informações da Impressora")
End Sub


Private Sub mnuInformaçõesImpressoraFlagIntTecnica_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Flag As String
    
    Flag = Space(1)

    Retorno = Bematech_FI_VerificaModoOperacao(Flag)
    
    If Flag = "1" Then
        Flag = "Normal"
    Else
        Flag = "Intervenção Técnica"
    End If
    Call VerificaRetornoImpressora("Modo de Operação: ", Flag, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraFlagsFiscais_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim FlagFiscal As Integer
    Dim DescricaoFlagFiscal As String
    
    FlagFiscal = 0
    
    Retorno = Bematech_FI_FlagsFiscais(FlagFiscal)
    DescricaoFlagFiscal = Str(FlagFiscal)
    DescricaoFlagFiscal = DescricaoFlagFiscal & vbCr & vbLf & vbLf
    DescricaoFlagFiscal = DescricaoFlagFiscal & AnalisaFlagsFiscais(FlagFiscal)
    
    Call VerificaRetornoImpressora("Flag Fiscal: ", DescricaoFlagFiscal, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraFlagTruncamento_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Flag As String
    
    Flag = Space(1)

    Retorno = Bematech_FI_VerificaTruncamento(Flag)
    
    If Flag = "1" Then
        Flag = "Truncamento"
    Else
        Flag = "Arredondamento"
    End If
    Call VerificaRetornoImpressora("Truncamento/Arredondamento: ", Flag, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraFormasPagamento_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Formas As String
    Dim FormasAux As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Formas = Space(1)
    Else
        Formas = Space(3016)
    End If
    
    Retorno = Bematech_FI_VerificaFormasPagamento(Formas)
    FormasAux = vbCr & vbLf & vbLf & Formas
    Call VerificaRetornoImpressora("Formas de Pagamento: ", FormasAux, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraFormasPagamentoMFD_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Formas As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Formas = Space(1)
    Else
        Formas = Space(919)
    End If
    
    Retorno = Bematech_FI_VerificaFormasPagamentoMFD(Formas)
    Call VerificaRetornoImpressora("Formas de Pagamento: " + vbCr & vbLf & vbLf, Formas, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraGrandeTotal_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim GrandeTotal As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        GrandeTotal = Space(1)
    Else
        GrandeTotal = Space(18)
    End If

    Retorno = Bematech_FI_GrandeTotal(GrandeTotal)
    GrandeTotal = Mid(GrandeTotal, 1, 16) & "," & Mid(GrandeTotal, 17, 2)
    Call VerificaRetornoImpressora("Valor do Grande Total: ", GrandeTotal, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraInscricaoEstadualMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Iscricao As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Iscricao = Space(1)
    Else
        Iscricao = Space(20)
    End If
    
    Retorno = Bematech_FI_InscricaoEstadualMFD(Iscricao)
    Call VerificaRetornoImpressora("Inscrição Estadual: ", Iscricao, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraInscricaoMunicipalMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Iscricao As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Iscricao = Space(1)
    Else
        Iscricao = Space(20)
    End If
    
    Retorno = Bematech_FI_InscricaoMunicipalMFD(Iscricao)
    Call VerificaRetornoImpressora("Inscrição Municipal: ", Iscricao, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraIntervencoesTecnicas_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroIntervencao As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroIntervencao = Space(1)
    Else
        NumeroIntervencao = Space(4)
    End If
    
    Retorno = Bematech_FI_NumeroIntervencoes(NumeroIntervencao)
    Call VerificaRetornoImpressora("Número de Intervenções Técnicas: ", NumeroIntervencao, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraLoja_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroLoja As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroLoja = Space(1)
    Else
        NumeroLoja = Space(4)
    End If
    
    Retorno = Bematech_FI_NumeroLoja(NumeroLoja)
    Call VerificaRetornoImpressora("Número da Loja: ", NumeroLoja, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraMarcaModeloTipoImpMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Marca As String
    Dim Modelo As String
    Dim Tipo As String
    Dim Temp As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Marca = Space(1)
        Modelo = Space(1)
        Tipo = Space(1)
        
    Else
        Marca = Space(15)
        Modelo = Space(20)
        Tipo = Space(7)
    End If
    
    Retorno = Bematech_FI_MarcaModeloTipoImpressoraMFD(Marca, Modelo, Tipo)
    Temp = "Marca   : " + Marca + vbLf + _
           " Modelo : " + Modelo + vbLf + _
           " Tipo      : " + Tipo
    Call VerificaRetornoImpressora(" ", Temp, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraMinutosEmitindoDocsFiscaisMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Minutos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Minutos = Space(1)
    Else
        Minutos = Space(4)
    End If
    
    Retorno = Bematech_FI_MinutosEmitindoDocumentosFiscaisMFD(Minutos)
    Call VerificaRetornoImpressora("Minutos Emitindo Documentos Fiscais: ", Minutos, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraMinutosImprimindo_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim MinutosImprimindo As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        MinutosImprimindo = Space(1)
    Else
        MinutosImprimindo = Space(4)
    End If
    
    Retorno = Bematech_FI_MinutosImprimindo(MinutosImprimindo)
    Call VerificaRetornoImpressora("Minutos Imprimindo: ", MinutosImprimindo, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraMinutosLigada_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim MinutosLigada As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        MinutosLigada = Space(1)
    Else
        MinutosLigada = Space(4)
    End If
    
    Retorno = Bematech_FI_MinutosLigada(MinutosLigada)
    Call VerificaRetornoImpressora("Minutos Ligada: ", MinutosLigada, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraMoeda_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Moeda As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Moeda = Space(1)
    Else
        Moeda = Space(2)
    End If
    
    Retorno = Bematech_FI_SimboloMoeda(Moeda)
    Call VerificaRetornoImpressora("Símbolo da Moeda: ", Moeda, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraNumeroCupom_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroCupom As String
    Dim RetornoStatus As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroCupom = Space(1)
    Else
        NumeroCupom = Space(6)
    End If
    
    Retorno = Bematech_FI_NumeroCupom(NumeroCupom)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("Número do Último Cupom: ", _
         NumeroCupom, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraNumeroCuponsCancelados_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroCancelamentos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroCancelamentos = Space(1)
    Else
        NumeroCancelamentos = Space(4)
    End If

    Retorno = Bematech_FI_NumeroCuponsCancelados(NumeroCancelamentos)
    Call VerificaRetornoImpressora("Número de Cupons Cancelados: ", NumeroCancelamentos, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraNumeroReducoes_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Reducoes As String
    Dim TituloJanela As String

    TituloJanela = "Retorno de Informações da Impressora"
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Reducoes = Space(4)
    Else
        Reducoes = Space(4)
    End If
    
    Retorno = Bematech_FI_NumeroReducoes(Reducoes)
    Call VerificaRetornoImpressora("Número de Reduções: ", Reducoes, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraNumeroSerie_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroSerie As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroSerie = Space(1)
    Else
        NumeroSerie = Space(15)
    End If
    
    Retorno = Bematech_FI_NumeroSerie(NumeroSerie)
    Call VerificaRetornoImpressora("Número de Série: ", NumeroSerie, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraNumeroSerieMemoriaMFD_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroSerie As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroSerie = Space(1)
    Else
        NumeroSerie = Space(20)
    End If
    
    Retorno = Bematech_FI_NumeroSerieMemoriaMFD(NumeroSerie)
    Call VerificaRetornoImpressora("Número de Série da MFD: ", NumeroSerie, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraNumeroSerieMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroSerie As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroSerie = Space(1)
    Else
        NumeroSerie = Space(20)
    End If
    
    Retorno = Bematech_FI_NumeroSerieMFD(NumeroSerie)
    Call VerificaRetornoImpressora("Número de Série: ", NumeroSerie, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraNumeroUltimoItem_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim UltimoItem As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        UltimoItem = Space(1)
    Else
        UltimoItem = Space(4)
    End If

    Retorno = Bematech_FI_UltimoItemVendido(UltimoItem)
    Call VerificaRetornoImpressora("Número do Último Item: ", UltimoItem, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraOperacoesNaoFiscais_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroOperacoes As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroOperacoes = Space(1)
    Else
        NumeroOperacoes = Space(6)
    End If
    
    Retorno = Bematech_FI_NumeroOperacoesNaoFiscais(NumeroOperacoes)
    Call VerificaRetornoImpressora("Número de Operações não Fiscais: ", NumeroOperacoes, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraPercentualLivreMemoria_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim PercentualLivre As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        PercentualLivre = Space(1)
    Else
        PercentualLivre = Space(6)
    End If

    Retorno = Bematech_FI_PercentualLivreMFD(PercentualLivre)
    Call VerificaRetornoImpressora("Percentual Livre da MFD: ", PercentualLivre, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraRecebimentos_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Recebimentos As String
    Dim RecebimentosAux As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Recebimentos = Space(1)
    Else
        Recebimentos = Space(2200)
    End If

    Retorno = Bematech_FI_VerificaRecebimentoNaoFiscal(Recebimentos)
    RecebimentosAux = vbCr & vbLf & vbLf & Recebimentos
    Call VerificaRetornoImpressora("Recebimentos: ", RecebimentosAux, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraRecebimentosMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Recebimentos As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Recebimentos = Space(1)
    Else
        Recebimentos = Space(1077)
    End If

    Retorno = Bematech_FI_VerificaRecebimentoNaoFiscalMFD(Recebimentos)
    Call VerificaRetornoImpressora("Recebimentos: " + vbCr & vbLf & vbLf, Recebimentos, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraReducoesRestantesMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Reducoes As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Reducoes = Space(1)
    Else
        Reducoes = Space(4)
    End If

    Retorno = Bematech_FI_ReducoesRestantesMFD(Reducoes)
    Call VerificaRetornoImpressora("Reduções Restantes: ", Reducoes, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraSubstProprietario_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim NumeroSubstituicoes As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        NumeroSubstituicoes = Space(1)
    Else
        NumeroSubstituicoes = Space(4)
    End If
    
    Retorno = Bematech_FI_NumeroSubstituicoesProprietario(NumeroSubstituicoes)
    Call VerificaRetornoImpressora("Número de Substituições de Proprietário: ", NumeroSubstituicoes, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraSubTotal_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim SubTotal As String
    
    If (LocalRetorno = "1") Then
        SubTotal = Space(1)
    Else
        SubTotal = Space(14)
    End If
    
    Retorno = Bematech_FI_SubTotal(SubTotal)
    SubTotal = Mid(SubTotal, 1, 12) & "," & Mid(SubTotal, 13, 2)
    Call VerificaRetornoImpressora("Sub Total do Cupom: ", SubTotal, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraTamanhoTotalMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim TamMFD As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        TamMFD = Space(1)
    Else
        TamMFD = Space(10)
    End If

    Retorno = Bematech_FI_TamanhoTotalMFD(TamMFD)
    Call VerificaRetornoImpressora("Tamanho da MFD: ", TamMFD, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraTempoOperacionalMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim TempoOperacional As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        TempoOperacional = Space(1)
    Else
        TempoOperacional = Space(4)
    End If

    Retorno = Bematech_FI_TempoOperacionalMFD(TempoOperacional)
    Call VerificaRetornoImpressora("Tempo Operacional: ", TempoOperacional, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraTipoImpressora_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim TipoImpressora As Integer
    Dim Impressora As String
            
    Retorno = Bematech_FI_VerificaTipoImpressora(TipoImpressora)
    
    Select Case TipoImpressora
        Case 1: Impressora = "Impressora fiscal, gaveta, autenticaçao"
        Case 2: Impressora = "Impressora fiscal, gaveta, cutter"
        Case 3: Impressora = "Impressora fiscal, presenter, autenticaçao"
        Case 4: Impressora = "Impressora fiscal, presenter, cutter"
        Case 5: Impressora = "Impressora bilhete de passagem, gaveta, autenticaçao"
        Case 6: Impressora = "Impressora bilhete de passagem, gaveta, cutter"
        Case 7: Impressora = "Impressora bilhete de passagem, presenter, autenticaçao"
        Case 8: Impressora = "Impressora bilhete de passagem, presenter, cutter"
    End Select
    
    Call VerificaRetornoImpressora("Tipo da Impressora : ", Impressora, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraTotalizadoresParciais_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(445)
    End If

    Retorno = Bematech_FI_VerificaTotalizadoresParciais(Totalizadores)
    Call VerificaRetornoImpressora("Totalizadores Parciais: ", Totalizadores, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraTotalizadoresParciaisMFD_Click()

'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Totalizadores As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Totalizadores = Space(1)
    Else
        Totalizadores = Space(889)
    End If

    Retorno = Bematech_FI_VerificaTotalizadoresParciaisMFD(Totalizadores)
    Call VerificaRetornoImpressora("Totalizadores Parciais: ", Totalizadores, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraTotalLivreMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim TotalLivreMFD As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        TotalLivreMFD = Space(1)
    Else
        TotalLivreMFD = Space(10)
    End If

    Retorno = Bematech_FI_TotalLivreMFD(TotalLivreMFD)
    Call VerificaRetornoImpressora("Total Livre da MFD: ", TotalLivreMFD, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraValorFormaPagamentoMFD_Click()
    frmLeituraValorFormaPagto.Caption = "Leitura do Valor do Totalizador Não Fiscal"
    frmLeituraValorFormaPagto.Tag = "VALOR FORMA MFD"
    frmLeituraValorFormaPagto.lblTexto = "Totalizador:"
    frmLeituraValorFormaPagto.Text1.MaxLength = 19
    frmLeituraValorFormaPagto.Text1 = "Totalizador"
    frmLeituraValorFormaPagto.Show
    frmLeituraValorFormaPagto.Tag = ""
End Sub

Private Sub mnuInformaçõesImpressoraValorTotalizadorNaoFiscalMFD_Click()
    frmLeituraValorFormaPagto.Caption = "Leitura do Valor do Totalizador Não Fiscal"
    frmLeituraValorFormaPagto.Tag = "VALOR TOT MFD"
    frmLeituraValorFormaPagto.lblTexto = "Totalizador:"
    frmLeituraValorFormaPagto.Text1.MaxLength = 19
    frmLeituraValorFormaPagto.Text1 = "Totalizador"
    frmLeituraValorFormaPagto.Show
    frmLeituraValorFormaPagto.Tag = ""
End Sub

Private Sub mnuInformaçõesImpressoraValorUltimoCupom_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim ValorUltimoCupom As String
    Dim StringValor As String
    Dim ValorCupom As Variant
      
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        ValorUltimoCupom = Space(1)
    Else
        ValorUltimoCupom = Space(14)
    End If
    
    Retorno = Bematech_FI_ValorPagoUltimoCupom(ValorUltimoCupom)
    ValorCupom = CLng(ValorUltimoCupom)
    If (ValorCupom = 0) Then
        ValorUltimoCupom = "0,00"
    Else
        StringValor = CStr(ValorCupom)
        ValorUltimoCupom = Mid(StringValor, 1, Len(StringValor) - 2) + ","
        ValorUltimoCupom = ValorUltimoCupom + Mid(StringValor, Len(StringValor) - 1, 2)
    End If
    
    Call VerificaRetornoImpressora("Valor pago no último cupom: ", ValorUltimoCupom, "Informações da Impressora")

End Sub

Private Sub mnuInformaçõesImpressoraVerificaEstadoImpressora_Click()
    Dim ACK As Integer
    Dim ST1 As Integer
    Dim ST2 As Integer
    
    Retorno = Bematech_FI_VerificaEstadoImpressora(ACK, ST1, ST2)
    If Retorno = 1 Or Retorno = -27 Then
        MsgBox "Estado da Impressora: " + Str(ACK) + "," + Str(ST1) + "," + Str(ST2), vbOKOnly, "Informações da Impressora"
    Else
        Call VerificaRetornoImpressora("Estado da Impressora: ", Str(ACK) + "," + Str(ST1) + "," + Str(ST2), "Informações da Impressora")
    End If
End Sub

Private Sub mnuInformaçõesImpressoraVerificaEstadoImpressoraMFD_Click()
    Dim ACK As Integer
    Dim ST1 As Integer
    Dim ST2 As Integer
    Dim ST3 As Integer
    
    Retorno = Bematech_FI_VerificaEstadoImpressoraMFD(ACK, ST1, ST2, ST3)
    If Retorno = 1 Or Retorno = -27 Then
        MsgBox "Estado da Impressora: " + Str(ACK) + "," + Str(ST1) + "," + Str(ST2) + "," + Str(ST3), vbOKOnly, "Informações da Impressora"
    Else
        Call VerificaRetornoImpressora("Estado da Impressora: ", Str(ACK) + "," + Str(ST1) + "," + Str(ST2), "Informações da Impressora")
    End If
End Sub

Private Sub mnuInformaçõesImpressoraVerificaRelatorioGerencialMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim Gerencial As String
  
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        Gerencial = Space(1)
    Else
        Gerencial = Space(659)
    End If
    
    Retorno = Bematech_FI_VerificaRelatorioGerencialMFD(Gerencial)
    Call VerificaRetornoImpressora("Relatório Gerencial: ", Gerencial, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraVersao_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim VersaoFirmware As String
  
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        VersaoFirmware = Space(1)
    Else
        VersaoFirmware = Space(4)
    End If
    
    Retorno = Bematech_FI_VersaoFirmware(VersaoFirmware)
    VersaoFirmware = Mid(VersaoFirmware, 1, 2) & "." & Mid(VersaoFirmware, 3, 2)
    Call VerificaRetornoImpressora("Versão do Firmware: ", VersaoFirmware, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesImpressoraVersaoMFD_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim VersaoFirmware As String
  
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        VersaoFirmware = Space(1)
    Else
        VersaoFirmware = Space(6)
    End If
    
    Retorno = Bematech_FI_VersaoFirmwareMFD(VersaoFirmware)
    VersaoFirmware = Mid(VersaoFirmware, 1, 2) & "." & Mid(VersaoFirmware, 3, 2) & "." & Mid(VersaoFirmware, 5, 2)
    Call VerificaRetornoImpressora("Versão do Firmware: ", VersaoFirmware, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesSubtotalCNFNV_Click()
   Dim cSubTotal As String
   cSubTotal = Space(14)
   Retorno = Bematech_FI_SubTotalComprovanteNaoFiscalMFD(cSubTotal)
   Call VerificaRetornoImpressora("SubTotal Comprovante: ", cSubTotal, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesUFProprietario_Click()
   Dim cUF As String
   cUF = Space(2)
   Retorno = Bematech_FI_UFProprietarioMFD(cUF)
   Call VerificaRetornoImpressora("UF Proprietário: ", cUF, "Informações da Impressora")
End Sub

Private Sub mnuInformaçõesValorFormaPagto_Click()
    frmLeituraValorFormaPagto.Caption = "Leitura do Valor da Forma de Pagamento"
    frmLeituraValorFormaPagto.lblTexto = "Forma de Pagamento:"
    frmLeituraValorFormaPagto.Text1.MaxLength = 16
    frmLeituraValorFormaPagto.Text1 = "Dinheiro"
    frmLeituraValorFormaPagto.Show
End Sub

Private Sub mnuInformaçõesValorTotalizadorNaoFiscal_Click()
    frmLeituraValorFormaPagto.Caption = "Leitura do Valor de Totalizador Não Fiscal"
    frmLeituraValorFormaPagto.lblTexto = "Totalizador:"
    frmLeituraValorFormaPagto.Text1.MaxLength = 19
    frmLeituraValorFormaPagto.Text1 = "Totalizador"
    frmLeituraValorFormaPagto.Show
End Sub

Private Sub mnuInformaçõesVerificaCNFVAberto_Click()
   Dim iStatus As Integer
   Dim cMensagem As String
   
   Retorno = Bematech_FI_StatusEstendidoMFD(iStatus)
   If iStatus >= 128 Then
      iStatus = iStatus - 128
   End If

   If iStatus >= 64 Then
      iStatus = iStatus - 64
      cMensagem = cMensagem + "Estorno de Comprovante de Débito ou Crédito permitido " + Chr(13) + Chr(10)
   End If

   If iStatus >= 32 Then
      iStatus = iStatus - 32
      cMensagem = cMensagem + "Permite cancelamento do CNF" + Chr(13) + Chr(10)
   End If

   If iStatus >= 16 Then
      iStatus = iStatus - 16
   End If

   If iStatus >= 8 Then
      iStatus = iStatus - 8
      cMensagem = cMensagem + "Totalizando Cupom" + Chr(13) + Chr(10)
   End If

   If iStatus >= 4 Then
      iStatus = iStatus - 4
      cMensagem = cMensagem + "Relatório Gerencial Aberto" + Chr(13) + Chr(10)
   End If

   If iStatus >= 2 Then
      iStatus = iStatus - 2
      cMensagem = cMensagem + "Comprovante de Débito ou Crédito Aberto " + Chr(13) + Chr(10)
   End If
                               
   If iStatus >= 1 Then
      iStatus = iStatus - 1
      cMensagem = cMensagem + "Comprovante Não-Fiscal Aberto" + Chr(13) + Chr(10)
   End If
   
   If cMensagem <> "" Then
      MsgBox cMensagem, vbInformation + vbOKOnly, "Informações da Impressora"
   Else
      MsgBox "Sem Status de Retorno", vbInformation + vbOKOnly, "Informações da Impressora"
   End If
   
End Sub

Private Sub mnuInformaçõesVerificaTempoCNFVAberto_Click()
   Dim cTempo As String
   cTempo = Space(4)
   Retorno = Bematech_FI_TempoRestanteComprovanteMFD(cTempo)
   Call VerificaRetornoImpressora("Tempo Restante: ", cTempo, "Informações da Impressora")
End Sub

Private Sub mnuIniciaFechamentoRecebimentoNaoFiscalMFD_Click()
    frmIniciaFechamentoRecebimentoMFD.Show 1
End Sub

Private Sub mnuInicializacaoAlteraMoeda_Click()
    frmUnidadeMedida_SimboloMoeda.Caption = "Alteração do Símbolo da Moeda"
    frmUnidadeMedida_SimboloMoeda.lblLabel1 = "Símbolo da Moeda:"
    Funcao = 2
    frmUnidadeMedida_SimboloMoeda.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoArredondamento_Click()
    Retorno = Bematech_FI_ProgramaArredondamento()
    Call VerificaRetornoImpressora("", "", "Arredondamento")
End Sub

Private Sub mnuInicializacaoAtivaDesativaAlinhItemEsquerda_Click()
    frmEspacoLinhaCupom.Caption = "Ativa/Desativa Alinhamento Descrição do Item a Esquerda"
    frmEspacoLinhaCupom.Frame2.Visible = True
    frmEspacoLinhaCupom.Frame1.Visible = False
    Funcao = 4
    frmEspacoLinhaCupom.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoAtivaDesativaTravaTeclaONLINE_Click()
    frmEspacoLinhaCupom.Caption = "Ativa/Desativa Travamento da Tecla ON-LINE"
    frmEspacoLinhaCupom.Frame2.Visible = True
    frmEspacoLinhaCupom.Frame1.Visible = False
    Funcao = 5
    frmEspacoLinhaCupom.Show 1
    Funcao = 0
End Sub
Private Sub mnuInicializacaoEspacoLinhas_Click()
    frmEspacoLinhaCupom.Caption = "Programação de Espaço Entre Linhas"
    frmEspacoLinhaCupom.Frame1.Visible = True
    frmEspacoLinhaCupom.Frame2.Visible = False
    frmEspacoLinhaCupom.lblTexto = "Número de Espaços:"
    Funcao = 2
    frmEspacoLinhaCupom.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoHorarioVerao_Click()
    Retorno = Bematech_FI_ProgramaHorarioVerao()
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Programação do Horário de Verão")
End Sub

Private Sub mnuInicializacaoImpactoAgulhas_Click()
    frmImpactoAgulhas.Show 1
End Sub

Private Sub mnuInicializacaoLinhasCupons_Click()
    frmEspacoLinhaCupom.Caption = "Programação de Linhas Entre Cupons"
    frmEspacoLinhaCupom.Frame1.Visible = True
    frmEspacoLinhaCupom.Frame2.Visible = False
    frmEspacoLinhaCupom.lblTexto = "Número de Linhas:"
    Funcao = 1
    frmEspacoLinhaCupom.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoNomeiaDepartamento_Click()
    frmDepartamentoTotalizador.Caption = "Programação de Departamento"
    frmDepartamentoTotalizador.lblDescricao = "Departamento:"
    frmDepartamentoTotalizador.txtDescricao.MaxLength = 10
    Funcao = 1
    frmDepartamentoTotalizador.Show 1
    Funcao = 0
End Sub


Private Sub mnuInicializacaoNomeiaTotalizador_Click()
    frmDepartamentoTotalizador.Caption = "Programação de Totalizador não Sujeito ao ICMS"
    frmDepartamentoTotalizador.lblDescricao = "Totalizador:"
    frmDepartamentoTotalizador.txtDescricao.MaxLength = 19
    Funcao = 2
    frmDepartamentoTotalizador.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoProgramaAliquota_Click()
    frmAliquota.Show 1
End Sub

Private Sub mnuInicializacaoProgramaCaracter_Click()
    frmProgramaCaracterGrafico.Show 1
End Sub

Private Sub mnuInicializacaoProgramaFormaPagtoMFD_Click()
    frmProgramaFormaPagamentoMFD.Show 1
End Sub

Private Sub mnuInicializacaoProgramaRelatorioGerencialMFD_Click()
    frmDepartamentoTotalizador.Caption = "Nomeia Relatório Gerencial"
    frmDepartamentoTotalizador.lblDescricao = "Descrição:"
    frmDepartamentoTotalizador.txtDescricao.MaxLength = 17
    Funcao = 3
    frmDepartamentoTotalizador.Show 1
    Funcao = 0
End Sub

Private Sub mnuInicializacaoResetaImpressora_Click()
    Retorno = Bematech_FI_ResetaImpressora()
    Call VerificaRetornoImpressora("", "", "Resetando a Impressora")
End Sub

Private Sub mnuInicializacaoTruncamento_Click()
    Retorno = Bematech_FI_ProgramaTruncamento()
    Call VerificaRetornoImpressora("", "", "Truncamento")
End Sub

Private Sub mnuOutrasHabilitaRetornoEstendidoMFD_Click()
    If mnuOutrasHabilitaRetornoEstendidoMFD.Caption = "Habilita Retorno Estendido MFD" Then
        Bematech_FI_HabilitaDesabilitaRetornoEstendidoMFD ("1")
        mnuOutrasHabilitaRetornoEstendidoMFD.Caption = "Desabilita Retorno Estendido MFD"
        RetornoEstendidoHabilitado = True
    Else
        Bematech_FI_HabilitaDesabilitaRetornoEstendidoMFD ("0")
        mnuOutrasHabilitaRetornoEstendidoMFD.Caption = "Habilita Retorno Estendido MFD"
        RetornoEstendidoHabilitado = False
    End If

End Sub

Private Sub mnuRecebimentoNaoFiscal_Click()
    frmRecebimentoNaoFiscal.Show 1
End Sub

Private Sub mnuReimprimeComprovanteNãoFiscalVinculadoMFD_Click()
    Retorno = Bematech_FI_ReimpressaoNaoFiscalVinculadoMFD()
    Call VerificaRetornoImpressora("", "", "Reimpressao do Comprovante não Fiscal Vinculado")
End Sub

Private Sub mnuRelatórioGerencial_Click()
    frmRelatorioGerencial.Show 1
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisData_Click()
    frmLeituraMemoriaData.Caption = "Leitura da Memória Fiscal por Data"
    Funcao = 1
    frmLeituraMemoriaData.Show 1
    Funcao = 0
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisDataMFD_Click()
    frmLeituraMemoriaFiscalMFD.Tag = "DATA"
    frmLeituraMemoriaFiscalMFD.Caption = "Leitura da Memória Fiscal por Data"
    frmLeituraMemoriaFiscalMFD.Label1.Caption = "Data Inicial: "
    frmLeituraMemoriaFiscalMFD.Label2.Caption = "Data Final: "
    frmLeituraMemoriaFiscalMFD.Text1(0).MaxLength = 10
    frmLeituraMemoriaFiscalMFD.Text1(1).MaxLength = 10
    frmLeituraMemoriaFiscalMFD.Show 1
    frmLeituraMemoriaFiscalMFD.Tag = ""
    frmLeituraMemoriaFiscalMFD.Label1.Caption = "Redução Inicial: "
    frmLeituraMemoriaFiscalMFD.Label2.Caption = "Redução Final: "
    frmLeituraMemoriaFiscalMFD.Text1(0).MaxLength = 4
    frmLeituraMemoriaFiscalMFD.Text1(1).MaxLength = 4
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisReducao_Click()
    frmLeituraMemoriaReducao.Caption = "Leitura da Memória Fiscal por Redução Z"
    Funcao = 1
    frmLeituraMemoriaReducao.Show 1
    Funcao = 0
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisReducaoMFD_Click()
    frmLeituraMemoriaFiscalMFD.Tag = "REDUCAO"
    frmLeituraMemoriaFiscalMFD.Caption = "Leitura da Memória Fiscal por Redução"
    frmLeituraMemoriaFiscalMFD.Show 1
    frmLeituraMemoriaFiscalMFD.Tag = ""
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisSerialData_Click()
    frmLeituraMemoriaData.Caption = "Leitura da Memória Fiscal pela Serial por Data"
    Funcao = 2
    frmLeituraMemoriaData.Show 1
    Funcao = 0
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisSerialDataMFD_Click()
    frmLeituraMemoriaFiscalMFD.Tag = "DATA SERIAL"
    frmLeituraMemoriaFiscalMFD.Caption = "Leitura da Memória Fiscal pela Serial por Data"
    frmLeituraMemoriaFiscalMFD.Label1.Caption = "Data Inicial: "
    frmLeituraMemoriaFiscalMFD.Label2.Caption = "Data Final: "
    frmLeituraMemoriaFiscalMFD.Text1(0).MaxLength = 10
    frmLeituraMemoriaFiscalMFD.Text1(1).MaxLength = 10
    frmLeituraMemoriaFiscalMFD.Show 1
    frmLeituraMemoriaFiscalMFD.Tag = ""
    frmLeituraMemoriaFiscalMFD.Label1.Caption = "Redução Inicial: "
    frmLeituraMemoriaFiscalMFD.Label2.Caption = "Redução Final: "
    frmLeituraMemoriaFiscalMFD.Text1(0).MaxLength = 4
    frmLeituraMemoriaFiscalMFD.Text1(1).MaxLength = 4
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisSerialReducao_Click()
    frmLeituraMemoriaReducao.Caption = "Leitura da Memória Fiscal pela Serial por Redução Z"
    Funcao = 2
    frmLeituraMemoriaReducao.Show 1
    Funcao = 0
End Sub

Private Sub mnuRelatóriosFiscaisLeituraMemFisSerialReducaoMFD_Click()
    frmLeituraMemoriaFiscalMFD.Tag = "REDUCAO SERIAL"
    frmLeituraMemoriaFiscalMFD.Caption = "Leitura da Memória Fiscal pela Serial por Redução"
    frmLeituraMemoriaFiscalMFD.Show 1
    frmLeituraMemoriaFiscalMFD.Tag = ""
End Sub

Private Sub mnuRelatóriosFiscaisLeituraX_Click()
    Retorno = Bematech_FI_LeituraX()
    Call VerificaRetornoImpressora("", "", "Leitura X")
End Sub

Private Sub mnuRelatóriosFiscaisLeituraXSerial_Click()
    Screen.MousePointer = vbHourglass
    Retorno = Bematech_FI_LeituraXSerial()
    If VerificaRetornoImpressora("", "", "Leitura X pela Serial") Then
        Call ExibeArquivoRetorno
    End If
    Screen.MousePointer = vbNormal
End Sub


Private Sub mnuRelatóriosFiscaisReducaoZ_Click()
    'Os parâmetros opcionais são para alterar
    'a hora da impressora em até + ou - 5 min.
    'para isso deve-se passar os parâmetros "Data" e "Hora"
    
    Retorno = Bematech_FI_ReducaoZ("", "")
    Call VerificaRetornoImpressora("", "", "Redução Z")
End Sub

Private Sub mnuRestauranteAbreConfMesa_Click()
    frmAbreConferenciaMesa.Show 1
End Sub

Private Sub mnuRestauranteAbreCupom_Click()
    frmAbreCupomRestaurante.Show 1
End Sub

Private Sub mnuRestauranteCancelaCupom_Click()
    ' a função para cancelar o cupom na impressora restaurante
    ' é o mesmo da impressora normal.
    
    Retorno = Bematech_FI_CancelaCupom()
    Call VerificaRetornoImpressora("", "", "Cancelamento do Cupom")
End Sub

Private Sub mnuRestauranteCancelaVenda_Click()
    frmRegistroVenda.Caption = "Cancelamento de Venda"
    Funcao = 2
    frmRegistroVenda.Show 1
    Funcao = 0
End Sub

Private Sub mnuRestauranteCardapio_Click()
    Retorno = Bematech_FIR_ImprimeCardapio()
    Call VerificaRetornoImpressora("", "", "Impressão do Cardápio")
End Sub

Private Sub mnuRestauranteCardapioSerial_Click()
    Retorno = Bematech_FIR_CardapioPelaSerial()
    Call VerificaRetornoImpressora("", "", "Leitura do Cardápio pela Serial")
End Sub

Private Sub mnuRestauranteConferenciaMesa_Click()
    frmConferenciaMesa.Show 1
End Sub

Private Sub mnuRestauranteFechaConfMesa_Click()
    frmFechaConferenciaMesa.Show 1
End Sub

Private Sub mnuRestauranteFechaCupom_Click()
    frmFechaCupomRestaurante.Show 1
End Sub

Private Sub mnuRestauranteFechaCupomContaDividida_Click()
    frmFechaCupomContaDividida.Show 1
End Sub


Private Sub mnuRestauranteMemoriaLivre_Click()
'*************************************************************
'*
'*  Obs.: Nessas funções de retorno de informações da
'*  impressora você tem a opção de escolher se o retorno
'*  virá na própria variável ou se será gravado no arquivo
'*  retorno.txt no diretório especificado no arquivo ini.
'*
'*  IMPORTANTE: Veja o tópico "Arquivo de Configuração
'*  BemaFi32.ini" na documentação da Dll para maiores
'*  informações
'*
'************************************************************

    Dim MemoriaLivre As String
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        MemoriaLivre = Space(1)
    Else
        MemoriaLivre = Space(6)
    End If
    
    Retorno = Bematech_FIR_VerificaMemoriaLivre(MemoriaLivre)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("Memória disponível: ", _
         MemoriaLivre, "Retorno de Memória Livre")
End Sub

Private Sub mnuRestauranteMesasAbertas_Click()
    frmRelatorioMesasAbertas.Show 1
End Sub

Private Sub mnuRestauranteMesasAbertasSerial_Click()
    Retorno = Bematech_FIR_RelatorioMesasAbertasSerial()
    Call VerificaRetornoImpressora("", "", "Relatório pela Serial de Mesas em Aberto")
End Sub

Private Sub mnuRestauranteRegistraVenda_Click()
    frmRegistroVenda.Caption = "Registro de Venda"
    Funcao = 1
    frmRegistroVenda.Show 1
    Funcao = 0
End Sub

Private Sub mnuRestauranteTransferenciaItens_Click()
    frmTransferenciaItens.Show 1
End Sub

Private Sub mnuRestauranteTransferenciaMesa_Click()
    frmTransferenciaMesa.Show 1
End Sub

Private Sub mnuRestauranteVendaSerial_Click()
    frmRegistroVendaSerial.Show 1
End Sub

Private Sub mnuSair_Click()
    Retorno = Bematech_FI_FechaPortaSerial()
    End
End Sub

Private Sub mnuSangria_Click()
    frmSangria.Show 1
End Sub

Private Sub mnuSegundaViaComprovanteNãoFiscalVinculadoMFD_Click()
    Retorno = Bematech_FI_SegundaViaNaoFiscalVinculadoMFD()
    Call VerificaRetornoImpressora("", "", "Segunda Via do Comprovante não Fiscal Vinculado")
End Sub

Private Sub mnuSubtotalizaRecebimentoNaoFiscalMFD_Click()
    Retorno = Bematech_FI_SubTotalizaRecebimentoMFD()
    Call VerificaRetornoImpressora("", "", "Subtotalização do Recebimento não Fiscal")
End Sub

Private Sub mnuSuprimento_Click()
    frmSuprimento.Show 1
End Sub

Private Sub mnuTotalizaRecebimentoNaoFiscalMFD_Click()
    Retorno = Bematech_FI_TotalizaRecebimentoMFD()
    Call VerificaRetornoImpressora("", "", "Totalização do Recebimento não Fiscal")
End Sub

Private Sub mnuUsaComprovanteNaoFiscalVinculado_Click()
    frmUsaComprovanteVinculado.Show 1
End Sub

Private Sub mnuUsaRelatórioGerencialMFD_Click()
    frmRelatorioGerencial.Tag = "GERENCIAL MFD"
    frmRelatorioGerencial.Show 1
    frmRelatorioGerencial.Tag = ""
End Sub

Private Sub Sobre_Click()
   MsgBox "Aplicativo de exemplo para o uso da BEMAFI32.DLL" + Chr(13) + _
          "(DLL de Alto-nível padrão Bematech)" + Chr(13) + Chr(13) + _
          "                        Versão 3.0", vbOKOnly + vbInformation, "Sobre"
End Sub

Private Sub subAberturaDoDia_Click()
   frmAberturaDoDia.Show 1
End Sub


Private Sub subAtivaDesativaCorte_Click()
   Retorno = Bematech_FI_AtivaDesativaCorteProximoMFD()
   Call VerificaRetornoImpressora("", "", "Informações Impressora")
End Sub

Private Sub subBalanca_Click()
    frmBalanca.Show 1
    
    
End Sub

Private Sub subCarne_Click()
    FormCarne.Show 1
End Sub

Private Sub subDadosSintegra_Click()
    frmLeituraMemoriaData.Caption = "Dados para a Geração do Relatório Sintegra"
    Funcao = 3
    frmLeituraMemoriaData.Show 1
    Funcao = 0
End Sub

Private Sub subDownloadMF_Click()
    Screen.MousePointer = vbHourglass
    Retorno = Bematech_FI_DownloadMF(App.Path + "\Download.MF")
    Call VerificaRetornoImpressora("", "", "Download MF")
    Screen.MousePointer = vbNormal
End Sub

Private Sub subDownloadMFD_Click()
    frmDownloadMFD.Show 1
End Sub

Private Sub subFechaCupomResumido_Click()
 frmFechaCupomResumido.Caption = "Fecha Cupom Resumido Restaurante"
 frmFechaCupomResumido.Show 1
End Sub

Private Sub subFechamentoDoDia_Click()
    If MsgBox("Esse relatório irá executar uma redução Z. Se a impressora já estiver lacrada, não poderá mais ser usada até às 23:59:59 hs. Você realmente deseja emitir esse relatório?", vbYesNo + vbExclamation + vbDefaultButton2, "Atenção") = vbNo Then
        Exit Sub
    End If
    
    Retorno = Bematech_FI_FechamentoDoDia()
    Call VerificaRetornoImpressora("", "", "Fechamento do Dia")
End Sub

Private Sub subImprimeConfiguracoesDaImpressora_Click()
    Retorno = Bematech_FI_ImprimeConfiguracoesImpressora()
    Call VerificaRetornoImpressora("", "", "Configurações da Impressora")
End Sub

Private Sub subImprimeDepartamentos_Click()
    Retorno = Bematech_FI_ImprimeDepartamentos()
    Call VerificaRetornoImpressora("", "", "Departamentos")
End Sub


Private Sub subMapaResumo_Click()
    Screen.MousePointer = vbHourglass
    Retorno = Bematech_FI_MapaResumo()
    If VerificaRetornoImpressora("", "", "Mapa Resumo") Then
        Call ExibeArquivoRetorno
    End If
    Screen.MousePointer = vbNormal
End Sub

Private Sub subMapaResumoMFD_Click()
    Screen.MousePointer = vbHourglass
    Retorno = Bematech_FI_MapaResumoMFD()
    If VerificaRetornoImpressora("", "", "Mapa Resumo") Then
        Call ExibeArquivoRetorno
    End If
    Screen.MousePointer = vbNormal
End Sub

Private Sub subRegistrosTipo60_Click()
    Screen.MousePointer = vbHourglass
    Retorno = Bematech_FI_RegistrosTipo60
    If VerificaRetornoImpressora("", "", "Registros Tipo 60") Then
        Call ExibeArquivoRetorno
    End If
    Screen.MousePointer = vbNormal

End Sub

Private Sub subVerificaImpressoraLigada_Click()
    Retorno = Bematech_FI_VerificaImpressoraLigada()
    If Retorno = -6 Then
       MsgBox "A Impressora se encontra DESLIGADA.", vbInformation + vbOKOnly, "Atenção"
    Else
       MsgBox "A Impressora se encontra LIGADA.", vbInformation + vbOKOnly, "Atenção"
    End If
    Call VerificaRetornoImpressora("", "", "Impressora Fiscal")
End Sub

Private Sub subVerificaModoOperacao_Click()
    Dim sModo As String
    sModo = Space(1)
    Retorno = Bematech_FI_VerificaModoOperacao(sModo)
    If sModo = "1" Then
       MsgBox "A Impressora se encontra em Operação Normal.", vbInformation + vbOKOnly, "Atenção"
    Else
       MsgBox "A Impressora se encontra em Intervenção Técnica.", vbInformation + vbOKOnly, "Atenção"
       Call VerificaRetornoImpressora("", "", "Modo Operação")
    End If
End Sub
