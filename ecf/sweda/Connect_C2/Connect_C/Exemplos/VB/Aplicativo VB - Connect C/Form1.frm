VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Aplicativo 1.0 - Interface CONNECT C"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10875
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7275
   ScaleMode       =   0  'User
   ScaleWidth      =   11435.33
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Abrir Gaveta"
      Height          =   495
      Left            =   9300
      TabIndex        =   48
      Top             =   6585
      Width           =   1380
   End
   Begin VB.ListBox List1 
      Height          =   2400
      Left            =   5040
      TabIndex        =   47
      Top             =   3960
      Width           =   5655
   End
   Begin VB.CommandButton Cmd37_DataModo 
      Caption         =   "Data e Modo de Operação"
      Height          =   495
      Left            =   7695
      TabIndex        =   46
      Top             =   6585
      Width           =   1575
   End
   Begin VB.CommandButton Cmd36_Serie 
      Caption         =   "Nº de Série"
      Height          =   495
      Left            =   6285
      TabIndex        =   45
      Top             =   6600
      Width           =   1380
   End
   Begin VB.CommandButton Cmd35_Versao 
      Caption         =   "Versão "
      Height          =   495
      Left            =   4950
      TabIndex        =   44
      Top             =   6600
      Width           =   1305
   End
   Begin VB.Frame Frame10 
      Caption         =   "Retornos do Ecf"
      Height          =   2655
      Left            =   7080
      TabIndex        =   35
      Top             =   1080
      Width           =   3735
      Begin VB.CommandButton Cmd34_ValoresReducao 
         Caption         =   "Valores Após a Redução"
         Height          =   495
         Left            =   2040
         TabIndex        =   43
         Top             =   2040
         Width           =   1575
      End
      Begin VB.CommandButton Cmd33_TotalizadoresDiarios 
         Caption         =   "Totalizadores Diários"
         Height          =   495
         Left            =   120
         TabIndex        =   42
         Top             =   2040
         Width           =   1695
      End
      Begin VB.CommandButton Cmd32_Contadores 
         Caption         =   "Contadores"
         Height          =   495
         Left            =   2040
         TabIndex        =   41
         Top             =   1440
         Width           =   1575
      End
      Begin VB.CommandButton Cmd31_Aliquotas_Totalizadores 
         Caption         =   "Alíquotas e Totalizadores"
         Height          =   495
         Left            =   120
         TabIndex        =   40
         Top             =   1440
         Width           =   1695
      End
      Begin VB.CommandButton Cmd30_DadosUsuario 
         Caption         =   "Dados do Usuário"
         Height          =   495
         Left            =   2040
         TabIndex        =   39
         Top             =   840
         Width           =   1575
      End
      Begin VB.CommandButton Cmd29_Diversos 
         Caption         =   "Retorno Diversos"
         Height          =   495
         Left            =   120
         TabIndex        =   38
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Cmd28_UltimaTransacao 
         Caption         =   "Retorno da Última Transação"
         Height          =   495
         Left            =   2040
         TabIndex        =   37
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton Cmd27_Status 
         Caption         =   "Status do ECF"
         Height          =   495
         Left            =   120
         TabIndex        =   36
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame9 
      Caption         =   "Sintegra"
      Height          =   855
      Left            =   9000
      TabIndex        =   33
      Top             =   240
      Width           =   1815
      Begin VB.CommandButton Cmd26_Sintegra 
         Caption         =   "Sintegra"
         Height          =   495
         Left            =   120
         TabIndex        =   34
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame Frame8 
      Caption         =   "Gerencial"
      Height          =   855
      Left            =   7080
      TabIndex        =   31
      Top             =   240
      Width           =   1815
      Begin VB.CommandButton Cmd25_RelatorioGerencial 
         Caption         =   "Relatório Gerencial"
         Height          =   495
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame Frame7 
      Caption         =   "Memória Fiscal"
      Height          =   2655
      Left            =   2760
      TabIndex        =   26
      Top             =   4440
      Width           =   2055
      Begin VB.CommandButton Cmd24_LMFreducoesSerial 
         Caption         =   "Leitura Serial MF - Reduções"
         Height          =   495
         Left            =   240
         TabIndex        =   30
         Top             =   2040
         Width           =   1575
      End
      Begin VB.CommandButton Cmd23_LMFreducoes 
         Caption         =   "Leitura MF Reduções"
         Height          =   495
         Left            =   240
         TabIndex        =   29
         Top             =   1440
         Width           =   1575
      End
      Begin VB.CommandButton Cmd22_LMFDataSerial 
         Caption         =   "Leitura Serial MF - Data"
         Height          =   495
         Left            =   240
         TabIndex        =   28
         Top             =   840
         Width           =   1575
      End
      Begin VB.CommandButton Cmd21_LMFData 
         Caption         =   "Leitura MF - Data"
         Height          =   495
         Left            =   240
         TabIndex        =   27
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame Frame6 
      Caption         =   "Leituras"
      Height          =   2655
      Left            =   240
      TabIndex        =   21
      Top             =   4440
      Width           =   2175
      Begin VB.CommandButton Cmd20_MFD 
         Caption         =   "Donwload da MFD"
         Height          =   495
         Left            =   240
         TabIndex        =   25
         Top             =   2040
         Width           =   1695
      End
      Begin VB.CommandButton Cmd19_Parametros 
         Caption         =   "Parâmetros do ECF"
         Height          =   495
         Left            =   240
         TabIndex        =   24
         Top             =   1440
         Width           =   1695
      End
      Begin VB.CommandButton Cmd18_X 
         Caption         =   "Leitura X"
         Height          =   495
         Left            =   240
         TabIndex        =   23
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Cmd17_Z 
         Caption         =   "Redução Z"
         Height          =   495
         Left            =   240
         TabIndex        =   22
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Cupom Não-Fiscal"
      Height          =   3495
      Left            =   4920
      TabIndex        =   15
      Top             =   240
      Width           =   2055
      Begin VB.CommandButton Cmd16_Recebimento 
         Caption         =   "Recebimento"
         Height          =   495
         Left            =   240
         TabIndex        =   20
         Top             =   2760
         Width           =   1575
      End
      Begin VB.CommandButton Cmd15_Suprimento 
         Caption         =   "Suprimento"
         Height          =   495
         Left            =   240
         TabIndex        =   19
         Top             =   2160
         Width           =   1575
      End
      Begin VB.CommandButton Cmd14_Sangria 
         Caption         =   "Sangria"
         Height          =   495
         Left            =   240
         TabIndex        =   18
         Top             =   1560
         Width           =   1575
      End
      Begin VB.CommandButton Cmd13_SaidaDeCaixa 
         Caption         =   "Saída de Caixa"
         Height          =   495
         Left            =   240
         TabIndex        =   17
         Top             =   960
         Width           =   1575
      End
      Begin VB.CommandButton Cmd12_Comprovante 
         Caption         =   "Comprovante Não-Fiscal"
         Height          =   495
         Left            =   240
         TabIndex        =   16
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Cupom Vinculado"
      Height          =   2175
      Left            =   2760
      TabIndex        =   11
      Top             =   2160
      Width           =   2055
      Begin VB.CommandButton Cmd11_Estorno 
         Caption         =   "Estorno Vinculado"
         Height          =   495
         Left            =   240
         TabIndex        =   14
         Top             =   1560
         Width           =   1575
      End
      Begin VB.CommandButton Cmd10_ReimpressaoVinculado 
         Caption         =   "Reimpressão Vinculado"
         Height          =   495
         Left            =   240
         TabIndex        =   13
         Top             =   960
         Width           =   1575
      End
      Begin VB.CommandButton Cmd09_Vinculado 
         Caption         =   "Cupom Vinculado"
         Height          =   495
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Cupom Fiscal"
      Height          =   1815
      Left            =   2760
      TabIndex        =   8
      Top             =   240
      Width           =   2055
      Begin VB.CommandButton Cmd08_CancelarCupom 
         Caption         =   "Cancelar Cupom"
         Height          =   495
         Left            =   240
         TabIndex        =   10
         Top             =   960
         Width           =   1575
      End
      Begin VB.CommandButton Cmd07_CupomFiscal 
         Caption         =   "Cupom Fiscal"
         Height          =   495
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Parametrização / MIT"
      Height          =   3015
      Left            =   240
      TabIndex        =   3
      Top             =   1320
      Width           =   2175
      Begin VB.CommandButton Cmd06_ProgramarRelatorio 
         Caption         =   "Programar Título de Relatório Gerencial"
         Height          =   615
         Left            =   240
         TabIndex        =   7
         Top             =   2280
         Width           =   1695
      End
      Begin VB.CommandButton Cmd05_Totalizador_NaoFiscal 
         Caption         =   "Programar Totalizadores Não Fiscais"
         Height          =   735
         Left            =   240
         TabIndex        =   6
         Top             =   1440
         Width           =   1695
      End
      Begin VB.CommandButton Cmd04_MeioPagamento 
         Caption         =   "Programar Meios de Pagamento"
         Height          =   495
         Left            =   240
         TabIndex        =   5
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Cmd03_ProgramarTaxas 
         Caption         =   "Programar Aliquotas"
         Height          =   495
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Inicialização"
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2535
      Begin VB.CommandButton Cmd02_FechaPorta 
         Caption         =   "Fechar Porta"
         Height          =   495
         Left            =   1320
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton Cmd01_AbrePorta 
         Caption         =   "Abre Porta"
         Height          =   495
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function ECF_AcionaGaveta Lib "CONVECF.DLL" () As Integer
Private Declare Function ECF_AbrePortaSerial Lib "CONVECF.DLL" () As Integer
Private Declare Function ECF_FechaPortaSerial Lib "CONVECF.DLL" () As Integer

Private Sub Cmd01_AbrePorta_Click()
    retorno = ECF_AbrePortaSerial
    MsgBox " 'Abre Porta' " & vbCrLf & "Status: " & retorno
End Sub

Private Sub Cmd02_FechaPorta_Click()
    retorno = ECF_FechaPortaSerial
     MsgBox " 'Fecha Porta' " & vbCrLf & "Status: " & retorno
End Sub

Private Sub Cmd03_ProgramarTaxas_Click()
    ''''''Modulo 22 - Programar Aliquotas''''''''''
     
     ProgramarAliquotasTributarias
End Sub

Private Sub Cmd04_MeioPagamento_Click()
''''''Modulo 23 - Programar Meios de Pagamentos''''''''''
    
    ProgramarMeiosPagamento
End Sub

Private Sub Cmd05_Totalizador_NaoFiscal_Click()
''''''Modulo 24 - Programar Totalizadores Não-Fiscais''''''''''

    ProgramarTotalizadoresNaoFiscais
End Sub

Private Sub Cmd06_ProgramarRelatorio_Click()
''''''Modulo 21 - Programar Relatório''''''''''
    
    ProgramarLegendaRelatorio
End Sub



Private Sub Cmd07_CupomFiscal_Click()
''''''Modulo 1 - Cupom Fiscal''''''''''
    CupomFiscal
End Sub



Private Sub Cmd08_CancelarCupom_Click()
''''''Modulo 17 - Cancelar Cupom''''''''''
   CancelarCupom
End Sub


Private Sub Cmd09_Vinculado_Click()
''''''Modulo 19 - Cupom Vinculado''''''''''
    CupomVinculado
End Sub

Private Sub Cmd10_ReimpressaoVinculado_Click()
''''''Modulo 19 - Cupom Vinculado''''''''''
    ReimpressaoVinculado
End Sub

Private Sub Cmd11_Estorno_Click()
''''''Modulo 19 - Cupom Vinculado''''''''''
    EstornoVinculado
End Sub

Private Sub Cmd12_Comprovante_Click()
''''''Modulo 20 - Cupom Não Fiscal''''''''''
    CupomNaoFiscal
End Sub

Private Sub Cmd13_SaidaDeCaixa_Click()
''''''Modulo 20 - Cupom Não Fiscal''''''''''
    CupomNaoFiscalSaidaDeCaixa
End Sub

Private Sub Cmd14_Sangria_Click()
''''''Modulo 20 - Cupom Não Fiscal''''''''''
    SaidaDeCaixa_Sangria
End Sub

Private Sub Cmd15_Suprimento_Click()
''''''Modulo 20 - Cupom Não Fiscal''''''''''
    EntradaSuprimentos
End Sub

Private Sub Cmd16_Recebimento_Click()
''''''Modulo 20 - Cupom Não Fiscal''''''''''
    RecebimentosNaoFiscais
End Sub

Private Sub Cmd17_Z_Click()
''''''Modulo 3 - Redução Z''''''''''
    ReducaoZ
End Sub

Private Sub Cmd18_X_Click()
''''''Modulo 2 - Leitura X''''''''''
    LeituraX
End Sub

Private Sub Cmd19_Parametros_Click()
''''''Modulo 25 - Leitura de Parametros'''''''''
    LeituraDeParametros
End Sub

Private Sub Cmd20_MFD_Click()
''''''Modulo 5 - Download MFD''''''''''
    DownloadMFD
End Sub

Private Sub Cmd21_LMFData_Click()
''''''Modulo 4 - L.M. Fiscal''''''''''
    LMFData
End Sub

Private Sub Cmd22_LMFDataSerial_Click()
''''''Modulo 4 - L.M. Fiscal''''''''''
    LMFDataSerial
End Sub

Private Sub Cmd23_LMFreducoes_Click()
''''''Modulo 4 - L.M. Fiscal''''''''''
    LMFReducao
End Sub

Private Sub Cmd24_LMFreducoesSerial_Click()
''''''Modulo 4 - L.M. Fiscal''''''''''
    LMFReducaoSerial
End Sub

Private Sub Cmd25_RelatorioGerencial_Click()
''''''Modulo 18 - Relatorio Gerencial''''''''''
    RelatorioGerencial
End Sub

Private Sub Cmd26_Sintegra_Click()
''''''Modulo 16 - Sintegra''''''''''
 
 'As funções do Sintegra gera o Arquivo Retorno.txt''''''
 'Com o Padrão Tipo60, ou 60Mestre, ou 60Analitico
    
    RegistrosTipo60
    'RelatorioTipo60Mestre
    'RelatorioTipo60AnaliticoMFD
    
End Sub

Private Sub Cmd27_Status_Click()
''''''Modulo 13 - Status_ECF'''''''''
    List1.Clear
    ImpressoraLigada
    FlagsFiscais
    EstadoImpressora
    RetornoImpressora
    StatusEstendido
End Sub

Private Sub Cmd28_UltimaTransacao_Click()
''''''Modulo 12 - Retorno Ultima Transacao'''''''''
    List1.Clear
    UltimoItemVendido
    SubTotalCF
    SubTotalCNF
    ValorPagoUltimoCupom
    NumeroCupom
    VerificaFormasPagamento
End Sub

Private Sub Cmd29_Diversos_Click()
''''''Modulo 14 - Retorno_Diversos'''''''''
    List1.Clear
    PercentualLivreMFD
    TotalLivreMFD
    ReducoesRestantes
    TamanhoTotalMFD
    DataMovimento
End Sub

Private Sub Cmd30_DadosUsuario_Click()
''''''Modulo 7 - Dados do Usuário'''''''''
    List1.Clear
    CNPJUsuario
    IEUsuario
    NumCaixa
    SimboloMoeda
    ClicheProprietario
End Sub

Private Sub Cmd31_Aliquotas_Totalizadores_Click()
''''''Modulo 8 - Aliq & Tolalizadores não Fiscais'''''''''
    List1.Clear
    Aliquotas
    TotalizadoresNaoFiscais
End Sub

Private Sub Cmd32_Contadores_Click()
''''''Modulo 11 - Contadores'''''''''
    List1.Clear
    NumIntervencoes
    NumCupomFiscal
    NumCuponsCancelados
    OperacoesNaoFiscais
    ContTotalizadoresNaoFiscais
    RGerencial
    NumComprovantesCredito
    OperacoesNFCanceladas
    ContadorMFD
    ContadorRG
    ContadorRZ
End Sub

Private Sub Cmd33_TotalizadoresDiarios_Click()
''''''Modulo 10 - Acumuladores Diários'''''''''
    List1.Clear
    Acrescimos
    Descontos
    ValorFormaPagamento
    ValorTotalizadorNaoFiscal
    VerificaRecebimentoNaoFiscal
    Cancelamentos
    GrandeTotal
    VerificaTotalizadoresParciais
End Sub

Private Sub Cmd34_ValoresReducao_Click()
''''''Modulo 15 - Retorno_Após_Redução'''''''''
    List1.Clear
    DataHoraUltimoDocumento
    DataHoraReducao
    DataMovimentoUltimaReducao
    COOInicialFinal
    GTInicialFinal
    GTUltimaReducao
    DadosUltimaReducao
    MapaResumo
End Sub

Private Sub Cmd35_Versao_Click()
''''''Modulo 6 - Série_Versão'''''''''
    List1.Clear
    VersaoDll
    VersaoFirmwareMFD
End Sub


Private Sub Cmd36_Serie_Click()
''''''Modulo 6 - Série_Versão'''''''''
    List1.Clear
    NumSerieMFD
    SerieMemoriaMFD
End Sub

Private Sub Cmd37_DataModo_Click()
''''''Modulo 9 - Modo & Data'''''''''
    List1.Clear
    DataHora
    ModoOperacao
End Sub


Private Sub Command1_Click()
ECF_AcionaGaveta
End Sub

Private Sub Form_Load()
    retorno = ECF_AbrePortaSerial
    List1.Clear
    
    MsgBox " 'Abre Porta' " & vbCrLf & "Status: " & retorno
    Msg = MsgBox("A Parametrização do Ecf deve ser feita pelo Connect C, para que seja possível emitir todos os documentos." & vbCrLf & "Os seguintes parâmetros devem ser Programados:" & " Alíquotas, Meio de Pagamentos, Totalizadores Não-Fiscal, Legendas de Relatório Gerencial", vbInformation, "CONNECT C")

    
End Sub

Private Sub Form_Unload(Cancel As Integer)
     retorno = ECF_FechaPortaSerial
     
     MsgBox " 'Fecha Porta' " & vbCrLf & "Status: " & retorno
End Sub


