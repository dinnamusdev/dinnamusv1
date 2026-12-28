VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma 
   Caption         =   "FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma"
   ClientHeight    =   3825
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6555
   LinkTopic       =   "FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma"
   ScaleHeight     =   3825
   ScaleWidth      =   6555
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_FecharDocumento 
      Caption         =   "Fechar o Documento"
      Height          =   375
      Left            =   4800
      TabIndex        =   13
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton BT_Tef 
      Caption         =   "Impressão TEF"
      Height          =   375
      Left            =   4800
      TabIndex        =   12
      Top             =   2280
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   7
      Top             =   1200
      Width           =   2295
      Begin VB.OptionButton RB_Sim 
         Caption         =   "SIM"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton RB_Nao 
         Caption         =   "NÃO"
         Height          =   255
         Left            =   1200
         TabIndex        =   8
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.TextBox TB_pathArquivoTEF 
      Height          =   285
      Left            =   240
      TabIndex        =   3
      Text            =   "C:\Tef_Dial\Resp\Intpos.001"
      Top             =   480
      Width           =   3975
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   255
      Left            =   4320
      TabIndex        =   2
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton BT_CupomFiscal 
      Caption         =   "Imp. Cupom Fiscal"
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   1800
      Width           =   1695
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5040
      TabIndex        =   0
      Top             =   3360
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   3120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label5 
      Caption         =   "5) Clique aqui para fechar Vinculado ou Gerencial:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2880
      Width           =   4575
   End
   Begin VB.Label Label4 
      Caption         =   "4) Para impressão da resposta clique aqui:"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   2400
      Width           =   4575
   End
   Begin VB.Label Label1 
      Caption         =   "1) Escolha o Diretorio e o Nome do Arquivo de Resposta:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   4095
   End
   Begin VB.Label Label2 
      Caption         =   "2) Deseja Travar Teclado?"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "3) Para impressão de Cupom Fiscal clique aqui:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   4575
   End
End
Attribute VB_Name = "FR_FISCAL_iTEF_ImprimirResposta_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_CupomFiscal_Click()
Dim Str_Forma_de_Pagamento As String
        Str_Forma_de_Pagamento = "2"
        iRetorno = iCFAbrirPadrao_ECF_Daruma()
        iRetorno = iCFVenderResumido_ECF_Daruma("II", "0,10", "Produto Teste", "789567893456")
        iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
        iRetorno = iCFEfetuarPagamentoFormatado_ECF_Daruma("2", "00000100")
        iRetorno = iCFEncerrarPadrao_ECF_Daruma()
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_FecharDocumento_Click()
Retorno = iTEF_Fechar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub BT_Tef_Click()
Dim Str_Path_Arquivo_Resp_TEF As String

        'Str_Path_Arquivo_Resp_TEF = TB_pathArquivoTEF.Text.Trim()

        'If (RB_Sim.Checked = True) Then'
'
'            iRetorno = iTEF_ImprimirRespostaCartao_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, True, "2", "00000100")
'            DarumaFramework_Mostrar_Retorno_ECF
'        Else
'            iRetorno = iTEF_ImprimirRespostaCartao_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, False, "2", "00000100")
'            DarumaFramework_Mostrar_Retorno_ECF
'        End If
End Sub

