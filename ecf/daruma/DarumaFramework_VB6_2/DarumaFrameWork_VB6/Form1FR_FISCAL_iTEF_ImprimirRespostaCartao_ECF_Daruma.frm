VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_iTEF_ImprimirRespostaCartao_ECF_Daruma 
   Caption         =   "Método iTEF_ImprimirRespostaCartao_ECF_Daruma"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6780
   LinkTopic       =   "FR_FISCAL_iTEF_ImprimirRespostaCartao_ECF_Daruma"
   ScaleHeight     =   5640
   ScaleWidth      =   6780
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_ValorPagto 
      Height          =   285
      Left            =   240
      TabIndex        =   17
      Text            =   "10,00"
      Top             =   2880
      Width           =   2415
   End
   Begin VB.TextBox TB_FormaPagto 
      Height          =   285
      Left            =   240
      TabIndex        =   16
      Text            =   "Cartao"
      Top             =   2280
      Width           =   2415
   End
   Begin VB.CommandButton BT_FecharDocumento 
      Caption         =   "Fechar o Documento"
      Height          =   375
      Left            =   5040
      TabIndex        =   13
      Top             =   4320
      Width           =   1695
   End
   Begin VB.CommandButton BT_Tef 
      Caption         =   "Impressão TEF"
      Height          =   375
      Left            =   5040
      TabIndex        =   12
      Top             =   3840
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   7
      Top             =   1200
      Width           =   2295
      Begin VB.OptionButton RB_Nao 
         Caption         =   "NÃO"
         Height          =   255
         Left            =   1200
         TabIndex        =   9
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton RB_Sim 
         Caption         =   "SIM"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.TextBox TB_pathArquivoTEF 
      Height          =   285
      Left            =   240
      TabIndex        =   3
      Text            =   "C:\Intpos.001"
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
      Left            =   5040
      TabIndex        =   1
      Top             =   3360
      Width           =   1695
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5280
      TabIndex        =   0
      Top             =   5160
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5400
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label7 
      Caption         =   "7) Clique aqui para fechar Vinculado ou Gerencial:"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   4320
      Width           =   4575
   End
   Begin VB.Label Label6 
      Caption         =   "6) Para impressão da resposta clique aqui:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   3840
      Width           =   4575
   End
   Begin VB.Label Label5 
      Caption         =   "5) Para impressão de Cupom Fiscal clique aqui:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   3360
      Width           =   4575
   End
   Begin VB.Label Label4 
      Caption         =   "4) Valor Pagamento:"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   2640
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
      Caption         =   "3) Forma de Pagamento:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   4575
   End
End
Attribute VB_Name = "FR_FISCAL_iTEF_ImprimirRespostaCartao_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_CupomFiscal_Click()
Dim Str_Forma_de_Pagamento As String
Dim Str_Valor_Pagamento As String

        Str_Forma_de_Pagamento = TB_FormaPagto.Text
        Str_Valor_Pagamento = TB_ValorPagto.Text
        iRetorno = iCFAbrirPadrao_ECF_Daruma()
        iRetorno = iCFVenderResumido_ECF_Daruma("II", "0,10", "Produto Teste", "789567893456")
        iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
        iRetorno = iCFEfetuarPagamentoFormatado_ECF_Daruma(Str_Forma_de_Pagamento, Str_Valor_Pagamento)
        iRetorno = iCFEncerrarPadrao_ECF_Daruma()
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_FecharDocumento_Click()
iRetorno = iTEF_Fechar_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Tef_Click()
 Dim Str_Path_Arquivo_Resp_TEF As String
 Dim Str_Forma_de_Pagamento As String
 Dim Str_Valor_Pagamento As String
 Dim Str_Travar_Teclado As String

        Str_Path_Arquivo_Resp_TEF = Trim(TB_pathArquivoTEF.Text)
        Str_Forma_de_Pagamento = TB_FormaPagto.Text
        Str_Valor_Pagamento = TB_ValorPagto.Text
        

        If (RB_Sim.Value = True) Then
            iRetorno = iTEF_ImprimirRespostaCartao_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, "TRUE", Str_Forma_de_Pagamento, Str_Valor_Pagamento)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            iRetorno = iTEF_ImprimirRespostaCartao_ECF_Daruma(Str_Path_Arquivo_Resp_TEF, "FALSE", Str_Forma_de_Pagamento, Str_Valor_Pagamento)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
        
End Sub

