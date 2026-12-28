VERSION 5.00
Begin VB.Form frmUsaCupomNaoFiscal 
   Caption         =   "Usa cupom não fiscal"
   ClientHeight    =   2910
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4575
   LinkTopic       =   "Form1"
   ScaleHeight     =   2910
   ScaleWidth      =   4575
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3240
      TabIndex        =   3
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox edtTexto 
      Height          =   1695
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "frmUsaCupomNaoFiscal.frx":0000
      Top             =   480
      Width           =   4335
   End
   Begin VB.Label Label1 
      Caption         =   "Texto livre:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   855
   End
End
Attribute VB_Name = "frmUsaCupomNaoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.UsaComprovanteNaoFiscal(edtTexto.Text)
    
    TrataRetorno (iRetorno)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
