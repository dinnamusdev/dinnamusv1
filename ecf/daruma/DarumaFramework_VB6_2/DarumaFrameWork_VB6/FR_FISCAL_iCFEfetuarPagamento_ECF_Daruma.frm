VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma 
   Caption         =   "Método iCFEfetuarPagamento_ECF_Daruma"
   ClientHeight    =   2145
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9195
   LinkTopic       =   "FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma"
   ScaleHeight     =   2145
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Informacao_Adicional 
      Height          =   405
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   6
      Text            =   "FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma.frx":0000
      Top             =   960
      Width           =   7215
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   5880
      TabIndex        =   3
      Top             =   1560
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   7560
      TabIndex        =   2
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Text            =   "1,00"
      Top             =   600
      Width           =   1935
   End
   Begin VB.TextBox TB_Forma_Pagamento 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Text            =   "Dinheiro"
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Informação Adicional :"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Valor :"
      Height          =   255
      Left            =   1200
      TabIndex        =   5
      Top             =   600
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Forma Pgto:"
      Height          =   255
      Left            =   840
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFEfetuarPagamento_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Forma_Pagamento, Str_Valor, Str_Informacao_Adicional As String

        Str_Forma_Pagamento = TB_Forma_Pagamento.Text
        Str_Valor = TB_Valor.Text
        Str_Informacao_Adicional = TB_Informacao_Adicional.Text

        iRetorno = iCFEfetuarPagamento_ECF_Daruma(Str_Forma_Pagamento, Str_Valor, Str_Informacao_Adicional)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
