VERSION 5.00
Begin VB.Form frmCadastrarCumpoNaoFiscal 
   Caption         =   "Cadastrar Cupom Não Fiscal"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4395
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   4395
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtNome 
      Height          =   375
      Left            =   1080
      TabIndex        =   4
      Top             =   840
      Width           =   2655
   End
   Begin VB.TextBox edtIndice 
      Height          =   375
      Left            =   1080
      TabIndex        =   2
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   720
      TabIndex        =   1
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Índice:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   360
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   960
      Width           =   615
   End
End
Attribute VB_Name = "frmCadastrarCumpoNaoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
    Dim iIndice As Integer
    Dim iRetorno As Integer
    If (edtIndice.Text <> "") Then
        iIndice = CInt(edtIndice.Text)
    End If
    'iRetorno = Elgin.NomeiaCupomNaoFiscal(iIndice, edtNome.Text)
    iRetorno = Elgin.CadastraTotalizadorNaoFiscal(edtIndice.Text, edtNome.Text)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
