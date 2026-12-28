VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDemoFit 
   Caption         =   "Demo Fit"
   ClientHeight    =   5685
   ClientLeft      =   4155
   ClientTop       =   3210
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   ScaleHeight     =   5685
   ScaleWidth      =   9225
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.StatusBar stsBarraStatus 
      Align           =   2  'Align Bottom
      Height          =   345
      Left            =   0
      TabIndex        =   0
      Top             =   5340
      Width           =   9225
      _ExtentX        =   16272
      _ExtentY        =   609
      ShowTips        =   0   'False
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   1235
            MinWidth        =   1235
            Text            =   "Status:"
            TextSave        =   "Status:"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   11898
            MinWidth        =   4410
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   2
            TextSave        =   "08/04/2008"
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuPortaSerial 
      Caption         =   "&ECF"
      Begin VB.Menu mnuConectar 
         Caption         =   "&Conectar "
      End
      Begin VB.Menu mnuDesconectar 
         Caption         =   "&Desconectar"
      End
      Begin VB.Menu mnuDivisor01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAbreGaveta 
         Caption         =   "Abre &Gaveta"
      End
      Begin VB.Menu mnuDivisor02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSair 
         Caption         =   "&Sair"
      End
   End
   Begin VB.Menu mnuRelatorios 
      Caption         =   "&Relatórios"
      Begin VB.Menu mnuLeituraX 
         Caption         =   "Leitura &X ..."
      End
      Begin VB.Menu mnuReducaoZ 
         Caption         =   "Redução &Z ..."
      End
      Begin VB.Menu mnuDivisor03 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLeituraFitaDetalhe 
         Caption         =   "Leitura de &Fita Detalhe ..."
      End
      Begin VB.Menu mnuLMF 
         Caption         =   "Leitura da &Memória Fiscal ..."
      End
      Begin VB.Menu mnu_Divisor04 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRelatorioGerencial 
         Caption         =   "Relatório &gerencial ..."
      End
      Begin VB.Menu mnu_Divisor05 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRelatoriosSintegra 
         Caption         =   "Relatórios &Sintera ..."
      End
      Begin VB.Menu mnuDivisor06 
         Caption         =   "-"
      End
      Begin VB.Menu mnu_GeraRFD 
         Caption         =   "Gera &RFD ..."
      End
   End
   Begin VB.Menu mnuStatus 
      Caption         =   "&Status"
      Begin VB.Menu mnuStatusImpressora 
         Caption         =   "&Impressora ..."
      End
      Begin VB.Menu mnuStatusEstadoFiscal 
         Caption         =   "&Estado Fiscal ..."
      End
      Begin VB.Menu mnuStatusCupom 
         Caption         =   "&Cupom ..."
      End
      Begin VB.Menu mnuStatusDataHora 
         Caption         =   "Data e &Hora ECF ..."
      End
      Begin VB.Menu mnuLeituraIndicadores 
         Caption         =   "&Leitura de Indicadores ..."
      End
      Begin VB.Menu mnuDivisor07 
         Caption         =   "-"
      End
      Begin VB.Menu mnuStatusAliquotas 
         Caption         =   "&Alíquotas ..."
      End
      Begin VB.Menu mnuStatusFormasPgto 
         Caption         =   "Formas de &Pagamentos ..."
      End
      Begin VB.Menu mnuStatusTroco 
         Caption         =   "&Troco ..."
      End
      Begin VB.Menu mnuStatusCNFs 
         Caption         =   "Comprovantes &Não Fiscais (CNFs) ..."
      End
      Begin VB.Menu mnuTotalizadoresNaoFiscais 
         Caption         =   "T&otalizadores Não Fiscais ..."
      End
      Begin VB.Menu mnuRelatoriosGerenciais 
         Caption         =   "Relatórios &Gerenciais ..."
      End
      Begin VB.Menu mnuStatusNumItens 
         Caption         =   "Número de &Itens ..."
      End
      Begin VB.Menu mnuDivisor08 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDadosUltimaZ 
         Caption         =   "Dados da Última Redução &Z ..."
      End
      Begin VB.Menu mnuDadosProprietario 
         Caption         =   "Dados do Prop&rietário ..."
      End
      Begin VB.Menu mnuDadosECF 
         Caption         =   "Dados sobre o &Emissor de Cupom Fiscal (ECF) ..."
      End
   End
   Begin VB.Menu mnuProgramacao 
      Caption         =   "Pro&gramações"
      Begin VB.Menu mnuCadastrarAliquotas 
         Caption         =   "Cadastrar &Alíquota ..."
      End
      Begin VB.Menu mnuCadastrarFormasPagto 
         Caption         =   "Cadastrar Formas de &Pagamentos ..."
      End
      Begin VB.Menu mnuCadastrarCNF 
         Caption         =   "Cadastrar Cupom &Não Fiscal ..."
      End
      Begin VB.Menu mnuCadastraRelGerencial 
         Caption         =   "Cadastrar &Relatório Gerencial ..."
      End
      Begin VB.Menu mnuCadastrarDepartamento 
         Caption         =   "Cadastrar &Departamento ..."
      End
      Begin VB.Menu mnuDivisor09 
         Caption         =   "-"
      End
      Begin VB.Menu mnuProgramarHorarioVerao 
         Caption         =   "Programar &Horário de Verão ..."
      End
      Begin VB.Menu mnuAlterarTotalizacao 
         Caption         =   "Alterar forma de &totalização de cupom (Arredondamento/Truncamento)"
      End
   End
   Begin VB.Menu mnuCupom 
      Caption         =   "Cupom &Fiscal"
      Begin VB.Menu mnuAbreCupomFiscal 
         Caption         =   "&Abrir Cupom Fiscal ..."
      End
      Begin VB.Menu mnuVenderItemFiscal 
         Caption         =   "&Vender Item Fiscal ..."
      End
      Begin VB.Menu mnuDescontoItem 
         Caption         =   "Acréscimo/&Desconto em Item Fiscal ..."
      End
      Begin VB.Menu mnuDivisor10 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCancelarItem 
         Caption         =   "Cancelar &Item Fiscal ..."
      End
      Begin VB.Menu mnuCancelarCupon 
         Caption         =   "Cancelar &Cupom Fiscal"
      End
      Begin VB.Menu mnuDivisor11 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAlterarSubtotal 
         Caption         =   "Alterar &Subtotal ..."
      End
      Begin VB.Menu mnuPagamento 
         Caption         =   "&Pagamento ..."
      End
      Begin VB.Menu mnuFinalizaVenda 
         Caption         =   "&Encerra cupom ..."
      End
      Begin VB.Menu mnuDivisor12 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEmissaoCompleta 
         Caption         =   "Emissão completa ..."
      End
   End
   Begin VB.Menu mnuCuponNaoFiscal 
      Caption         =   "Cupom &Não Fiscal"
      Begin VB.Menu mnuAbrirCupomNaoFiscal 
         Caption         =   "&Abrir Cupom Não Fiscal (CNF) ..."
      End
      Begin VB.Menu mnuAbrirCNFVinculado 
         Caption         =   "Abrir Cupom Não Fiscal &Vinculado ..."
      End
      Begin VB.Menu mnuDivisor13 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEmiteItemNF 
         Caption         =   "&Emitir Item Não Fiscal ..."
      End
      Begin VB.Menu mnuDescontoItemNF 
         Caption         =   "Acréscimo/&Desconto em Item Não Fiscal ..."
      End
      Begin VB.Menu mnuUsaCupomNF 
         Caption         =   "&Usa Cupom Não Fiscal ..."
      End
      Begin VB.Menu mnuDivisor14 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCancelaItemNF 
         Caption         =   "Cancelar &Item Não Fiscal ..."
      End
      Begin VB.Menu mnuCancelarCupomNF 
         Caption         =   "Cancelar &Cupom Não Fiscal"
      End
      Begin VB.Menu mnuEstornoCNFVinculado 
         Caption         =   "Esto&rno Cupom Não Fiscal Vinculado ..."
      End
      Begin VB.Menu mnuDivisor15 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAlteraSubtotalNF 
         Caption         =   "Alterar &SubTotal ..."
      End
      Begin VB.Menu mnuPagamentoNF 
         Caption         =   "&Pagamento ..."
      End
      Begin VB.Menu mnuEncerraCNF 
         Caption         =   "Ence&rra cupom ..."
      End
      Begin VB.Menu mnuDivisor16 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSegundaVia 
         Caption         =   "Emitir segunda &Via"
      End
   End
   Begin VB.Menu mnuIF6000TH 
      Caption         =   "&Comandos IF 6000TH"
      Begin VB.Menu mnuImprimeCheque 
         Caption         =   "&Imprime Cheque ..."
      End
      Begin VB.Menu mnuDivisor17 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAutenticaDocumento 
         Caption         =   "&Autentica Documento ..."
      End
      Begin VB.Menu mnuDivisor18 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCortaPapel 
         Caption         =   "&Corta Papel ..."
      End
   End
End
Attribute VB_Name = "frmDemoFit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim Elgin As CElgin

Private Sub Form_Initialize()
    'Cria um objeto da classe CElgin
    Set Elgin = New CElgin
End Sub

Private Sub mnu_GeraRFD_Click()
    frmGeraRFD.Show (1)
End Sub

Private Sub mnuAbreCupomFiscal_Click()
    frmAbrirCupomFiscal.Show (1)
End Sub

Private Sub mnuAbreGaveta_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.AcionaGaveta
    TrataRetorno (iRetorno)
End Sub

Private Sub mnuAbrirCNFVinculado_Click()
frmAbrirCupomNaoFiscalVinculado.Show
End Sub

Private Sub mnuAbrirCupomNaoFiscal_Click()
    frmAbrirCupomNãoFiscal.Show (1)
End Sub

Private Sub mnuAlterarSubtotal_Click()
    frmAlterarSubtotal.Show (1)
End Sub

Private Sub mnuAlterarTotalizacao_Click()
    frmAlterarFormaTotalizacao.Show (1)
End Sub

Private Sub mnuAlteraSubtotalNF_Click()
    frmAlterarSubtotal.Show (1)
End Sub

Private Sub mnuAutenticaDocumento_Click()
    frmAutenticaDocumento.Show (1)
End Sub

Private Sub mnuCadastrarAliquotas_Click()
    frmCadastrarAliquota.Show (1)
End Sub

Private Sub mnuCadastrarCNF_Click()
    frmCadastrarCumpoNaoFiscal.Show (1)
End Sub

Private Sub mnuCadastrarDepartamento_Click()
    frmCadastrarDepartamento.Show (1)
End Sub

Private Sub mnuCadastraRelGerencial_Click()
    frmCadastrarRelatorioGerencial.Show (1)
End Sub

Private Sub mnuCadastrarFormasPagto_Click()
    frmCadastrarFormaPagamento.Show (1)
End Sub

Private Sub mnuCancelaItemNF_Click()
    frmCancelarItem.bOperacaoFiscal = False
    frmCancelarItem.Show (1)
End Sub

Private Sub mnuCancelarCupomNF_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.CancelaCupom
    TrataRetorno (iRetorno)
End Sub

Private Sub mnuCancelarCupon_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.CancelaCupom
    
    TrataRetorno (iRetorno)
End Sub

Private Sub mnuCancelarItem_Click()
    frmCancelarItem.bOperacaoFiscal = True
    frmCancelarItem.Show (1)
    
End Sub

Private Sub mnuConectar_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.AbrePortaSerial
    
    If iRetorno = 0 Then
        MsgBox "Erro na abertura da porta serial", vbCritical, "DemoFit32"
        Exit Sub
    Else
        MsgBox "Conexão realizada com sucesso!", vbOKOnly, "DemoFit32"
    End If
    
End Sub



Private Sub mnuCortaPapel_Click()
    frmCortaPapel.Show (1)
End Sub

Private Sub mnuDadosECF_Click()
    frmStatusECF.Show (1)
End Sub

Private Sub mnuDadosProprietario_Click()
    frmStatusProprietario.Show (1)
End Sub

Private Sub mnuDadosUltimaZ_Click()
    frmDadosUltimaReducaoZ.Show (1)
End Sub

Private Sub mnuDesconectar_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.FechaPortaSerial
    
    If iRetorno = 0 Then
        MsgBox "Erro no fechamento da porta serial", vbCritical, "DemoFit32"
        Exit Sub
    Else
        MsgBox "Desconexão realizada com sucesso!", vbOKOnly, "DemoFit32"
    End If
    
End Sub

Private Sub mnuDescontoItem_Click()
    frmAcrescimoDescontoItem.bOperacaoFiscal = True
    frmAcrescimoDescontoItem.Show (1)
End Sub

Private Sub mnuDescontoItemNF_Click()
    frmAcrescimoDescontoItem.bOperacaoFiscal = False
    frmAcrescimoDescontoItem.Show (1)
End Sub

Private Sub mnuEmissaoCompleta_Click()
    frmVendaFiscalCompleta.Show (1)
End Sub

Private Sub mnuEmiteItemNF_Click()
    frmEmitirItemNaoFiscal.Show (1)
End Sub

Private Sub mnuEncerraCNF_Click()
    frmFinalizaVenda.Show (1)
End Sub

Private Sub mnuEstornoCNFVinculado_Click()
    frmEstornoCNFVinculado.Show (1)
End Sub


Private Sub mnuFinalizaVenda_Click()
    frmFinalizaVenda.Show (1)
End Sub

Private Sub mnuImprimeCheque_Click()
    frmImprimeCheque.Show (1)
End Sub

Private Sub mnuLeituraFitaDetalhe_Click()
    frmLeituraFitaDetalhe.Show (1)
End Sub

Private Sub mnuLeituraMF_MFD_Click()
    frmLeituraMemoriaFiscalMFD.Show (1)
End Sub

Private Sub mnuLeituraIndicadores_Click()
    frmStatusIndicadores.Show (1)
End Sub

Private Sub mnuLeituraX_Click()
    frmLeituraX.Show (1)
    
End Sub

Private Sub mnuLMF_Click()
    frmLeituraMemoriaFiscalMFD.Show (1)
End Sub

Private Sub mnuPagamento_Click()
    frmPagamento.Show (1)
End Sub

Private Sub mnuPagamentoNF_Click()
    frmPagamento.Show (1)
End Sub

Private Sub mnuProgramarHorarioVerao_Click()
    frmProgramaHorarioVerao.Show (1)
End Sub

Private Sub mnuReducaoZ_Click()
    frmReducaoZ.Show (1)
End Sub

Private Sub mnuRelatorioGerencial_Click()
    frmRelatorioGerencial.Show (1)
End Sub

Private Sub mnuRelatoriosGerenciais_Click()
    frmStatusRelatoriosGerenciais.Show (1)
End Sub

Private Sub mnuRelatoriosSintegra_Click()
    frmRelatoriosSintegra.Show (1)
End Sub

Private Sub mnuSair_Click()
    Dim vbMsgBoxResposta As VbMsgBoxResult
    vbMsgBoxResposta = MsgBox("Você tem certeza que deseja sair do programa?", vbYesNo, "DemoFit")
    If (vbMsgBoxResposta = vbYes) Then
        Unload Me
    End If
End Sub

Private Sub mnuSegundaVia_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.EmiteSegundaViaNaoFiscalVinculado
    TrataRetorno (iRetorno)
End Sub

Private Sub mnuStatusAliquotas_Click()
    frmStatusAliquotas.Show (1)
End Sub

Private Sub mnuStatusCNFs_Click()
    frmStatusCNFs.Show
End Sub

Private Sub mnuStatusCupom_Click()
    frmStatusCupom.Show (1)
End Sub

Private Sub mnuStatusDataHora_Click()
    frmStatusDataHora.Show (1)
End Sub

Private Sub mnuStatusEstadoFiscal_Click()
    frmStatusEstadoFiscal.Show (1)
End Sub

Private Sub mnuStatusFormasPgto_Click()
    frmStatusFormasPagamentos.Show (1)
End Sub

Private Sub mnuStatusImpressora_Click()
    frmStatusImpressora.Show (1)
End Sub

Private Sub mnuStatusNumItens_Click()
    frmStatusNumeroItens.Show (1)
End Sub

Private Sub mnuStatusTroco_Click()
    frmStatusTroco.Show (1)
End Sub

Private Sub mnuTotalizadoresNaoFiscais_Click()
    frmStatusTotalizadoreNF.Show (1)
End Sub

Private Sub mnuUsaCupomNF_Click()
    frmUsaCupomNaoFiscal.Show (1)
End Sub

Private Sub mnuVenderItemFiscal_Click()
    frmVenderItemFiscal.Show (1)
End Sub
