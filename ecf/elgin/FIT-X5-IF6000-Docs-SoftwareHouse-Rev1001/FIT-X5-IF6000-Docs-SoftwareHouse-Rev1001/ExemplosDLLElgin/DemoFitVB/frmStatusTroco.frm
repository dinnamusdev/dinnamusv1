VERSION 5.00
Begin VB.Form frmStatusTroco 
   Caption         =   "Status de troco do dia"
   ClientHeight    =   1680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4050
   LinkTopic       =   "Form1"
   ScaleHeight     =   1680
   ScaleWidth      =   4050
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.TextBox edtTroco 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2280
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Valor do troco do dia: R$"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   1935
   End
End
Attribute VB_Name = "frmStatusTroco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strTroco As String
    
    strTroco = Space(14)
    iRetorno = Elgin.VerificaStatusTroco(strTroco)
    edtTroco.Text = strTroco
       
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
