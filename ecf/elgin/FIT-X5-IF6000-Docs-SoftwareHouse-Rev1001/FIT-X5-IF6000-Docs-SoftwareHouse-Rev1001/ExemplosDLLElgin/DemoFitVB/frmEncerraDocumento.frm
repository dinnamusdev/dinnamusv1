VERSION 5.00
Begin VB.Form frmFinalizaVenda 
   Caption         =   "Finaliza Venda"
   ClientHeight    =   2865
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7080
   LinkTopic       =   "Form1"
   ScaleHeight     =   2865
   ScaleWidth      =   7080
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   4680
      TabIndex        =   3
      Top             =   2160
      Width           =   1335
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   1920
      TabIndex        =   2
      Top             =   2160
      Width           =   1335
   End
   Begin VB.TextBox edtMensagem 
      Height          =   1575
      Left            =   1920
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "frmEncerraDocumento.frx":0000
      Top             =   360
      Width           =   4095
   End
   Begin VB.Label Label1 
      Caption         =   "Texto promocional:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   1455
   End
End
Attribute VB_Name = "frmFinalizaVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOK_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.FinalizaVenda(edtMensagem.Text)
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
