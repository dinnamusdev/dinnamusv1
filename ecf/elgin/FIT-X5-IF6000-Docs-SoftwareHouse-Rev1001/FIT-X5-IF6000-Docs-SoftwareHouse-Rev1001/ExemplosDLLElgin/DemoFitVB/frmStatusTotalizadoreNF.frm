VERSION 5.00
Begin VB.Form frmStatusTotalizadoreNF 
   Caption         =   "Status dos Totalizadores Não Fiscais"
   ClientHeight    =   3810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   LinkTopic       =   "Form1"
   ScaleHeight     =   3810
   ScaleWidth      =   5400
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtTotalizadoresNF 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   2655
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   240
      Width           =   4935
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   3240
      Width           =   1575
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   960
      TabIndex        =   0
      Top             =   3240
      Width           =   1575
   End
End
Attribute VB_Name = "frmStatusTotalizadoreNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strTotalizadoresNF As String
    strTotalizadoresNF = Space(599)
    iRetorno = Elgin.VerificaTotalizadoresNaoFiscais(strTotalizadoresNF)
    edtTotalizadoresNF.Text = strTotalizadoresNF
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
