VERSION 5.00
Begin VB.Form frmAbrirCupomFiscal 
   Caption         =   "Abrir cupom fiscal"
   ClientHeight    =   2670
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4920
   LinkTopic       =   "Form1"
   ScaleHeight     =   2670
   ScaleWidth      =   4920
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtEndereco 
      Height          =   405
      Left            =   1320
      TabIndex        =   3
      Top             =   1200
      Width           =   3255
   End
   Begin VB.TextBox edtNomeCliente 
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Top             =   720
      Width           =   3255
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2760
      TabIndex        =   5
      Top             =   2040
      Width           =   1455
   End
   Begin VB.CommandButton btnAbrir 
      Caption         =   "Abrir"
      Height          =   375
      Left            =   720
      TabIndex        =   4
      Top             =   2040
      Width           =   1455
   End
   Begin VB.TextBox edtCPF_CNPJ 
      Height          =   375
      Left            =   1320
      TabIndex        =   1
      Top             =   240
      Width           =   3255
   End
   Begin VB.Label Label3 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Nome Cliente:"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "CNPJ / CPF:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "frmAbrirCupomFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAbrir_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.AbreCupomFiscal(edtCPF_CNPJ.Text, edtNomeCliente.Text, edtEndereco.Text)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

