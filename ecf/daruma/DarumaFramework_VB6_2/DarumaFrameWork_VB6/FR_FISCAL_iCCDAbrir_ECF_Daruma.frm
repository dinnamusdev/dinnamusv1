VERSION 5.00
Begin VB.Form FR_FISCAL_iCCDAbrir_ECF_Daruma 
   Caption         =   "Método iCCDAbrir_ECF_Daruma"
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5625
   LinkTopic       =   "FR_FISCAL_iCCDAbrir_ECF_Daruma"
   ScaleHeight     =   4050
   ScaleWidth      =   5625
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Valor 
      Height          =   375
      Left            =   1560
      TabIndex        =   11
      Text            =   "1,00"
      Top             =   1560
      Width           =   3855
   End
   Begin VB.TextBox TB_DocOrigem 
      Height          =   375
      Left            =   1560
      TabIndex        =   10
      Text            =   "999999"
      Top             =   1080
      Width           =   3855
   End
   Begin VB.TextBox TB_Parcelas 
      Height          =   375
      Left            =   1560
      TabIndex        =   9
      Text            =   "01"
      Top             =   600
      Width           =   3855
   End
   Begin VB.TextBox TB_FormaPagto 
      Height          =   375
      Left            =   1560
      TabIndex        =   8
      Text            =   "Cartao"
      Top             =   120
      Width           =   3855
   End
   Begin VB.TextBox TB_Nome 
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Text            =   "Desenvolvedores Daruma"
      Top             =   2520
      Width           =   3855
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Text            =   "Av. Shishima Hifumi , 2911"
      Top             =   3000
      Width           =   3855
   End
   Begin VB.TextBox TB_CPFCNPJ 
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Text            =   "45.170.289/0001-25"
      Top             =   2040
      Width           =   3855
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   1
      Top             =   3600
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Doc. Origem:"
      Height          =   255
      Left            =   480
      TabIndex        =   15
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label Label7 
      Caption         =   "Parcelas:"
      Height          =   255
      Left            =   720
      TabIndex        =   14
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Forma Pagamento:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   960
      TabIndex        =   12
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   960
      TabIndex        =   7
      Top             =   2640
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   720
      TabIndex        =   6
      Top             =   3120
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "CPF/CNPJ:"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   2160
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCCDAbrir_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_FormaPgto As String
 Dim Str_Parcelas As String
 Dim Str_DocOrigem As String
 Dim Str_Valor As String
 Dim Str_CPF As String
 Dim Str_Nome As String
 Dim Str_Endereco As String

        Str_FormaPgto = TB_FormaPagto.Text
        Str_Parcelas = TB_Parcelas.Text
        Str_DocOrigem = TB_DocOrigem.Text
        Str_Valor = TB_Valor.Text
        Str_CPF = TB_CPFCNPJ.Text
        Str_Nome = TB_Nome.Text
        Str_Endereco = TB_Endereco.Text

        iRetorno = iCCDAbrir_ECF_Daruma(Str_FormaPgto, Str_Parcelas, Str_DocOrigem, Str_Valor, Str_CPF, Str_Nome, Str_Endereco)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

