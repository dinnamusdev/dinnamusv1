VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma 
   Caption         =   "Método iCNFEfetuarPagamento_ECF_Daruma"
   ClientHeight    =   3450
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma"
   ScaleHeight     =   3450
   ScaleWidth      =   5490
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   4
      Top             =   2880
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   2880
      Width           =   1455
   End
   Begin VB.TextBox TB_Forma_Pagamento 
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Text            =   "Dinheiro"
      Top             =   120
      Width           =   3375
   End
   Begin VB.TextBox TB_Informacao_Adicional 
      Height          =   1575
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma.frx":0000
      Top             =   1080
      Width           =   3375
   End
   Begin VB.TextBox TB_Valor 
      Height          =   375
      Left            =   1800
      TabIndex        =   0
      Text            =   "0,10"
      Top             =   600
      Width           =   3375
   End
   Begin VB.Label Label4 
      Caption         =   "Forma Pagto:"
      Height          =   255
      Left            =   720
      TabIndex        =   7
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Informação Adicional:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Valor"
      Height          =   255
      Left            =   1320
      TabIndex        =   5
      Top             =   720
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFEfetuarPagamento_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Forma_Pagamento As String
Dim Str_Valor As String
Dim Str_Informacao_Adicional As String

        Str_Forma_Pagamento = TB_Forma_Pagamento.Text
        Str_Valor = TB_Valor.Text
        Str_Informacao_Adicional = TB_Informacao_Adicional.Text

        iRetorno = iCNFEfetuarPagamento_ECF_Daruma(Str_Forma_Pagamento, Str_Valor, Str_Informacao_Adicional)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

