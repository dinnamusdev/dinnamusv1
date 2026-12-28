VERSION 5.00
Begin VB.Form frmCadastrarFormaPagamento 
   Caption         =   "Cadastrar forma pagamento"
   ClientHeight    =   2055
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3780
   LinkTopic       =   "Form1"
   ScaleHeight     =   2055
   ScaleWidth      =   3780
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2040
      TabIndex        =   4
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CheckBox cbVinculado 
      Caption         =   "Permite Vinculado"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   1695
   End
   Begin VB.TextBox edtNome 
      Height          =   375
      Left            =   960
      TabIndex        =   1
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Nome:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   615
   End
End
Attribute VB_Name = "frmCadastrarFormaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOK_Click()
    Dim iRetorno As Integer
    Dim strNomePagamento As String
    Dim strFlagVinculado As String
    
    strNomePagamento = edtNome.Text
    
    If (cbVinculado.Value) Then
        strFlagVinculado = "1"
    Else
        strFlagVinculado = "0"
    End If
    
    iRetorno = Elgin.ProgramaFormaPagamento(strNomePagamento, strFlagVinculado)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

