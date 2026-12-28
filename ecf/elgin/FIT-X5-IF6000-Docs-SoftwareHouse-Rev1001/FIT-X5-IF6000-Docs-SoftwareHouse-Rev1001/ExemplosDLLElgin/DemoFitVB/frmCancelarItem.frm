VERSION 5.00
Begin VB.Form frmCancelarItem 
   Caption         =   "Cancelar Item"
   ClientHeight    =   1470
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3420
   LinkTopic       =   "Form1"
   ScaleHeight     =   1470
   ScaleWidth      =   3420
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnCancelarItem 
      Caption         =   "Cancelar Item"
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox edtNumItem 
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Text            =   "1"
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Número do Item:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   240
      Width           =   1170
   End
End
Attribute VB_Name = "frmCancelarItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bOperacaoFiscal As Boolean


Private Sub btnCancelarItem_Click()
    Dim iRetorno As Integer
    
    If (bOperacaoFiscal) Then
        iRetorno = Elgin.CancelaItemGenerico(edtNumItem.Text)
    Else
        iRetorno = Elgin.CancelaItemNaoFiscal(edtNumItem.Text)
    End If
        
        
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

