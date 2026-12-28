VERSION 5.00
Begin VB.Form FR_FISCAL_ iEstornarPagamento_ECF_Daruma 
   Caption         =   "Método iEstornarPagamento_ECF_Daruma"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8490
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   8490
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6720
      TabIndex        =   9
      Top             =   3600
      Width           =   1095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   5280
      TabIndex        =   8
      Top             =   3600
      Width           =   1095
   End
   Begin VB.TextBox TB_Mensagem 
      Height          =   285
      Left            =   360
      MaxLength       =   84
      TabIndex        =   7
      Text            =   "Forma de pagamento estornada."
      Top             =   3000
      Width           =   7695
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   360
      MaxLength       =   12
      TabIndex        =   5
      Text            =   "1,00"
      Top             =   2160
      Width           =   2535
   End
   Begin VB.TextBox TB_FormaEfetiva 
      Height          =   285
      Left            =   360
      MaxLength       =   20
      TabIndex        =   3
      Text            =   "Cheque"
      Top             =   1320
      Width           =   2535
   End
   Begin VB.TextBox TB_FormaEstornar 
      Height          =   285
      Left            =   360
      MaxLength       =   20
      TabIndex        =   1
      Text            =   "Dinheiro"
      Top             =   480
      Width           =   2535
   End
   Begin VB.Label Label4 
      Caption         =   "Mensagem Livre"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Valor"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Forma de Pagamento Efetiva"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1080
      Width           =   2535
   End
   Begin VB.Label Label1 
      Caption         =   "Forma de Pagamento a Estornar"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   2535
   End
End
Attribute VB_Name = "FR_FISCAL_ iEstornarPagamento_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_FormaEstornar As String
Dim Str_FormaEfetiva As String
Dim Str_Valor As String
Dim Str_Mensagem As String

    Str_FormaEstornar = TB_FormaEstornar.Text
    Str_FormaEfetiva = TB_FormaEfetiva.Text
    Str_Valor = TB_Valor.Text
    Str_Mensagem = TB_Mensagem.Text
    
    iRetorno = iEstornarPagamento_ECF_Daruma(Str_FormaEstornar, Str_FormaEfetiva, Str_Valor, Str_Mensagem)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

