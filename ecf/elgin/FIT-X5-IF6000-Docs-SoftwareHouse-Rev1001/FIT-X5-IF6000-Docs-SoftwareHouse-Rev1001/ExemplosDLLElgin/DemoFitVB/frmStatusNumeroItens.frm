VERSION 5.00
Begin VB.Form frmStatusNumeroItens 
   Caption         =   "Status de número de itens"
   ClientHeight    =   1815
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1815
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   1200
      Width           =   1455
   End
   Begin VB.TextBox edtNumItens 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   435
      Left            =   2760
      TabIndex        =   1
      Top             =   360
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Número de itens do cupom:"
      Height          =   255
      Left            =   600
      TabIndex        =   0
      Top             =   600
      Width           =   2055
   End
End
Attribute VB_Name = "frmStatusNumeroItens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strNumItens As String
    
    strNumItens = Space(4)
    iRetorno = Elgin.VerificaStatusNumItens(strNumItens)
    edtNumItens.Text = strNumItens
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
