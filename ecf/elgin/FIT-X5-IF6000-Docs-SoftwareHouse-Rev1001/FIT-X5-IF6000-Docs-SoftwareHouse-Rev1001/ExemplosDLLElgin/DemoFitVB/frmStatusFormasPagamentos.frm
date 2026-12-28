VERSION 5.00
Begin VB.Form frmStatusFormasPagamentos 
   Caption         =   "Status das formas de pagamento"
   ClientHeight    =   3945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5460
   LinkTopic       =   "Form1"
   ScaleHeight     =   3945
   ScaleWidth      =   5460
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   960
      TabIndex        =   2
      Top             =   3240
      Width           =   1575
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox edtFormaPagamento 
      BackColor       =   &H80000011&
      Height          =   2655
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   240
      Width           =   4935
   End
End
Attribute VB_Name = "frmStatusFormasPagamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strFormasPagamentos As String
    strFormasPagamentos = Space(3016)
    iRetorno = Elgin.VerificaStatusFormasPagamento(strFormasPagamentos)
    edtFormaPagamento.Text = strFormasPagamentos
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
