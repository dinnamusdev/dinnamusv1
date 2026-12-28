VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma"
   ClientHeight    =   1425
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5535
   LinkTopic       =   "FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma"
   ScaleHeight     =   1425
   ScaleWidth      =   5535
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   3
      Top             =   960
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   2
      Top             =   960
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "1,00"
      Top             =   480
      Width           =   1095
   End
   Begin VB.TextBox TB_Forma_Pagamento 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Text            =   "Dinheiro"
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Valor :"
      Height          =   255
      Left            =   960
      TabIndex        =   5
      Top             =   480
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Forma Pgto:"
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFEfetuarPagamentoFormatado_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Forma_Pagamento, Str_Valor As String

        Str_Forma_Pagamento = TB_Forma_Pagamento.Text
        Str_Valor = TB_Valor.Text

        iRetorno = iCFEfetuarPagamentoFormatado_ECF_Daruma(Str_Forma_Pagamento, Str_Valor)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
