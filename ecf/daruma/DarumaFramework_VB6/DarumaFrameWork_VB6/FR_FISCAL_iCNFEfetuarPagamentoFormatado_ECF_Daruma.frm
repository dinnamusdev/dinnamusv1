VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma"
   ClientHeight    =   1410
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4950
   LinkTopic       =   "FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma"
   ScaleHeight     =   1410
   ScaleWidth      =   4950
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TB_Forma_Pagamento 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Text            =   "Dinheiro"
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1440
      TabIndex        =   2
      Text            =   "1,00"
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   1
      Top             =   960
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1800
      TabIndex        =   0
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Forma Pgto:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Valor :"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   615
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFEfetuarPagamentoFormatado_ECF_Daruma"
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

        iRetorno = iCNFEfetuarPgtoFormatado_ECF(Str_Forma_Pagamento, Str_Valor)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
