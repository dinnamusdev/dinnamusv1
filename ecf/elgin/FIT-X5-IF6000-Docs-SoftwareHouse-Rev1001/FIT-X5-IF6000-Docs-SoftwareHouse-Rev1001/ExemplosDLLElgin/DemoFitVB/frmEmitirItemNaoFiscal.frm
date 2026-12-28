VERSION 5.00
Begin VB.Form frmEmitirItemNaoFiscal 
   Caption         =   "Emitir item não fiscal"
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4335
   LinkTopic       =   "Form1"
   ScaleHeight     =   2250
   ScaleWidth      =   4335
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2400
      TabIndex        =   5
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton btnEmitir 
      Caption         =   "Emitir"
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox edtValor 
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Top             =   960
      Width           =   1935
   End
   Begin VB.TextBox edtCodigo 
      Height          =   375
      Left            =   1920
      TabIndex        =   2
      Top             =   480
      Width           =   1935
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
      Height          =   195
      Left            =   360
      TabIndex        =   1
      Top             =   1080
      Width           =   405
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Código não fiscal:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   600
      Width           =   1260
   End
End
Attribute VB_Name = "frmEmitirItemNaoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnEmitir_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.EfetuaRecebimentoNaoFiscal(edtCodigo.Text, edtValor.Text)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
