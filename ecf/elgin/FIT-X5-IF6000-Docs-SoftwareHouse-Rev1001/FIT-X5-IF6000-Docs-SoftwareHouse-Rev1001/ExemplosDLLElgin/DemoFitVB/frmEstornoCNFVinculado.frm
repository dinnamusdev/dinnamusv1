VERSION 5.00
Begin VB.Form frmEstornoCNFVinculado 
   Caption         =   "Estorno Cupom Não Fiscal Vinculado"
   ClientHeight    =   2220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4095
   LinkTopic       =   "Form1"
   ScaleHeight     =   2220
   ScaleWidth      =   4095
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2520
      TabIndex        =   7
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Ok"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   1215
   End
   Begin VB.TextBox edtEndereco 
      Height          =   375
      Left            =   960
      TabIndex        =   5
      Top             =   1080
      Width           =   3015
   End
   Begin VB.TextBox edtNome 
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   600
      Width           =   2415
   End
   Begin VB.TextBox edtCGC 
      Height          =   375
      Left            =   960
      TabIndex        =   3
      Top             =   120
      Width           =   2415
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "CPF:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "frmEstornoCNFVinculado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.EstornoNaoFiscalVinculado(edtCGC.Text, edtNome.Text, edtEndereco.Text)
    TrataRetorno (iRetorno)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
