VERSION 5.00
Begin VB.Form frmAcrescimoDescontoItem 
   Caption         =   "Acréscimo/Desconto Item "
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4755
   LinkTopic       =   "Form1"
   ScaleHeight     =   3855
   ScaleWidth      =   4755
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2520
      TabIndex        =   11
      Top             =   3240
      Width           =   1575
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   600
      TabIndex        =   10
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox edtValor 
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Text            =   "10,00"
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo da Operação:"
      Height          =   855
      Left            =   600
      TabIndex        =   5
      Top             =   1560
      Width           =   3495
      Begin VB.OptionButton rbValor 
         Caption         =   "Valor"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   480
         Width           =   975
      End
      Begin VB.OptionButton rbPorcentagem 
         Caption         =   "Porcentagem"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.TextBox edtNumItem 
      Height          =   375
      Left            =   1920
      TabIndex        =   4
      Text            =   "1"
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Operação:"
      Height          =   855
      Left            =   600
      TabIndex        =   0
      Top             =   120
      Width           =   3495
      Begin VB.OptionButton rbDesconto 
         Caption         =   "Desconto"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton rbAcrescimo 
         Caption         =   "Acréscimo"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Valor/Porcentagem:"
      Height          =   195
      Left            =   600
      TabIndex        =   8
      Top             =   2640
      Width           =   1425
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Número do Item:"
      Height          =   195
      Left            =   600
      TabIndex        =   3
      Top             =   1200
      Width           =   1170
   End
End
Attribute VB_Name = "frmAcrescimoDescontoItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bOperacaoFiscal As Boolean

Private Sub btnOK_Click()
    Dim iRetorno As Integer
    Dim strOperacao As String
    Dim strTipoOperacao As String
    
    If (rbAcrescimo.Value) Then
        strOperacao = "A"
    Else
        strOperacao = "D"
    End If
    
    If (rbPorcentagem.Value) Then
        strTipoOperacao = "%"
    Else
        strTipoOperacao = "$"
    End If
        
    If (bOperacaoFiscal) Then
        iRetorno = Elgin.AcrescimoDescontoItemMFD(edtNumItem.Text, strOperacao, _
                                                strTipoOperacao, edtValor.Text)
    Else
        iRetorno = Elgin.AcrescimoDescontoItemNaoFiscalMFD(edtNumItem.Text, strOperacao, _
                                                strTipoOperacao, edtValor.Text)
    End If
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

