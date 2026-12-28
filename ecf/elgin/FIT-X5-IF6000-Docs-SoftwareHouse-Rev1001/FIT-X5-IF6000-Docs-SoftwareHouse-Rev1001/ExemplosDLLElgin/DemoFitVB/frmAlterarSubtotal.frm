VERSION 5.00
Begin VB.Form frmAlterarSubtotal 
   Caption         =   "Alterar subtotal"
   ClientHeight    =   4230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   ScaleHeight     =   4230
   ScaleWidth      =   3735
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2040
      TabIndex        =   10
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "OK"
      Height          =   375
      Left            =   360
      TabIndex        =   9
      Top             =   3600
      Width           =   1215
   End
   Begin VB.TextBox edtValor 
      Height          =   375
      Left            =   1800
      TabIndex        =   8
      Top             =   2760
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo da Operação:"
      Height          =   975
      Left            =   240
      TabIndex        =   4
      Top             =   1680
      Width           =   3255
      Begin VB.OptionButton rbValor 
         Caption         =   "Valor"
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton rbPorcentagem 
         Caption         =   "Porcentagem"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Operação:"
      Height          =   855
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   3255
      Begin VB.OptionButton rbDesconto 
         Caption         =   "Desconto"
         Height          =   255
         Left            =   1680
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton rbAcrescimo 
         Caption         =   "Acréscimo"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Cancelar acréscimo/desconto no subtotal"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3375
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Valor/Porcentagem:"
      Height          =   195
      Left            =   240
      TabIndex        =   7
      Top             =   2880
      Width           =   1425
   End
End
Attribute VB_Name = "frmAlterarSubtotal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOK_Click()
    Dim iRetorno As Integer
    Dim strOperacao As String
    Dim strTipoOperacao As String
    
    If (rbAcrescimo.Value) Then
        strOperacao = "A"
    Else
        strOperacao = "D"
    End If
    
    If (rbValor.Value) Then
        strTipoOperacao = "$"
    Else
        strTipoOperacao = "%"
    End If
            
    iRetorno = Elgin.AlteraSubtotal(strOperacao, strTipoOperacao, edtValor.Text)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
