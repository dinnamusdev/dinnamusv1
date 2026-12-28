VERSION 5.00
Begin VB.Form frmAbrirCupomNãoFiscal 
   Caption         =   "Abrir cupom não fiscal"
   ClientHeight    =   2460
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4545
   LinkTopic       =   "Form1"
   ScaleHeight     =   2460
   ScaleWidth      =   4545
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2520
      TabIndex        =   7
      Top             =   1920
      Width           =   1455
   End
   Begin VB.CommandButton btnAbrir 
      Caption         =   "Abrir"
      Height          =   375
      Left            =   600
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
   End
   Begin VB.TextBox edtEndereco 
      Height          =   375
      Left            =   1200
      TabIndex        =   5
      Top             =   1200
      Width           =   2775
   End
   Begin VB.TextBox edtNome 
      Height          =   375
      Left            =   1200
      TabIndex        =   4
      Top             =   720
      Width           =   2775
   End
   Begin VB.TextBox edtCGC 
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   240
      Width           =   2775
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Endereço:"
      Height          =   195
      Left            =   360
      TabIndex        =   2
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Nome:"
      Height          =   195
      Left            =   360
      TabIndex        =   1
      Top             =   840
      Width           =   465
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "CGC:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   375
   End
End
Attribute VB_Name = "frmAbrirCupomNãoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAbrir_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.AbreCupomNaoFiscal(edtCGC.Text, edtNome.Text, edtEndereco.Text)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
