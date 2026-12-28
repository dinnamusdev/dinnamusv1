VERSION 5.00
Begin VB.Form frmAbrirCupomNaoFiscalVinculado 
   Caption         =   "Abrir Cupom Não Fiscal Vinculado"
   ClientHeight    =   3105
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4875
   LinkTopic       =   "Form1"
   ScaleHeight     =   3105
   ScaleWidth      =   4875
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2640
      TabIndex        =   7
      Top             =   2400
      Width           =   1455
   End
   Begin VB.CommandButton btnAbrir 
      Caption         =   "Abrir"
      Height          =   375
      Left            =   720
      TabIndex        =   6
      Top             =   2400
      Width           =   1455
   End
   Begin VB.TextBox edtNumCupom 
      Height          =   375
      Left            =   2160
      TabIndex        =   5
      Top             =   1440
      Width           =   1935
   End
   Begin VB.TextBox edtValor 
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   840
      Width           =   1935
   End
   Begin VB.TextBox edtMeioPagamento 
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Número cupom:"
      Height          =   195
      Left            =   720
      TabIndex        =   2
      Top             =   1560
      Width           =   1125
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
      Height          =   195
      Left            =   720
      TabIndex        =   1
      Top             =   960
      Width           =   405
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Meio pagamento:"
      Height          =   195
      Left            =   720
      TabIndex        =   0
      Top             =   360
      Width           =   1230
   End
End
Attribute VB_Name = "frmAbrirCupomNaoFiscalVinculado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAbrir_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.AbreCupomNaoFiscalVinculado(edtMeioPagamento.Text, edtValor.Text, edtNumCupom.Text)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

