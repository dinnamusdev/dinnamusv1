VERSION 5.00
Begin VB.Form FR_FISCAL_iCCDAbrirSimplificado_ECF_Daruma 
   Caption         =   "Método iCCDAbrirSimplificado_ECF_Daruma"
   ClientHeight    =   2505
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5550
   LinkTopic       =   "FR_FISCAL_iCCDAbrirSimplificado_ECF_Daruma"
   ScaleHeight     =   2505
   ScaleWidth      =   5550
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Valor 
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Text            =   "1,00"
      Top             =   1560
      Width           =   3855
   End
   Begin VB.TextBox TB_DocOrigem 
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Text            =   "999999"
      Top             =   1080
      Width           =   3855
   End
   Begin VB.TextBox TB_Parcelas 
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Text            =   "01"
      Top             =   600
      Width           =   3855
   End
   Begin VB.TextBox TB_FormaPagto 
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Text            =   "Cartao"
      Top             =   120
      Width           =   3855
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Doc. Origem:"
      Height          =   255
      Left            =   480
      TabIndex        =   9
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label Label7 
      Caption         =   "Parcelas:"
      Height          =   255
      Left            =   720
      TabIndex        =   8
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Forma Pagamento:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   960
      TabIndex        =   6
      Top             =   1680
      Width           =   495
   End
End
Attribute VB_Name = "FR_FISCAL_iCCDAbrirSimplificado_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_FormaPgto As String
Dim Str_Parcelas As String
Dim Str_DocOrigem As String
Dim Str_Valor As String

        Str_FormaPgto = TB_FormaPagto.Text
        Str_Parcelas = TB_Parcelas.Text
        Str_DocOrigem = TB_DocOrigem.Text
        Str_Valor = TB_Valor.Text

        iRetorno = iCCDAbrirSimplificado_ECF_Daruma(Str_FormaPgto, Str_Parcelas, Str_DocOrigem, Str_Valor)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

