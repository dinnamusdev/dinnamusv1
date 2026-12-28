VERSION 5.00
Begin VB.Form frmVenderItemFiscal 
   Caption         =   "Vender Item Fiscal"
   ClientHeight    =   5070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6975
   LinkTopic       =   "Form1"
   ScaleHeight     =   5070
   ScaleWidth      =   6975
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Itens de Venda"
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6735
      Begin VB.CommandButton btnSair 
         Caption         =   "Sair"
         Height          =   375
         Left            =   3600
         TabIndex        =   22
         Top             =   4080
         Width           =   1455
      End
      Begin VB.CommandButton btnVender 
         Caption         =   "Vender"
         Height          =   375
         Left            =   960
         TabIndex        =   21
         Top             =   4080
         Width           =   1455
      End
      Begin VB.TextBox edtQuantidade 
         Height          =   375
         Left            =   3840
         TabIndex        =   20
         Text            =   "1"
         Top             =   3360
         Width           =   1335
      End
      Begin VB.TextBox edtUnidade 
         Height          =   375
         Left            =   1080
         MaxLength       =   2
         TabIndex        =   19
         Text            =   "un"
         Top             =   3360
         Width           =   375
      End
      Begin VB.Frame Frame3 
         Caption         =   "Desconto no Item:"
         Height          =   1335
         Left            =   3720
         TabIndex        =   15
         Top             =   1920
         Width           =   2535
         Begin VB.TextBox edtDesconto 
            Height          =   375
            Left            =   240
            TabIndex        =   18
            Top             =   720
            Width           =   1335
         End
         Begin VB.OptionButton rbValor 
            Caption         =   "Valor"
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   480
            Width           =   1215
         End
         Begin VB.OptionButton rbPorcentagem 
            Caption         =   "Porcetagem"
            Height          =   255
            Left            =   240
            TabIndex        =   16
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Valor Unitário:"
         Height          =   1335
         Left            =   360
         TabIndex        =   9
         Top             =   1920
         Width           =   2775
         Begin VB.TextBox edtValorUnitario 
            Height          =   375
            Left            =   720
            TabIndex        =   14
            Text            =   "100"
            Top             =   720
            Width           =   1215
         End
         Begin VB.OptionButton rb3Casas 
            Caption         =   "3"
            Height          =   255
            Left            =   2160
            TabIndex        =   11
            Top             =   360
            Width           =   375
         End
         Begin VB.OptionButton rb2Casas 
            Caption         =   "2"
            Height          =   255
            Left            =   1560
            TabIndex        =   10
            Top             =   360
            Value           =   -1  'True
            Width           =   495
         End
         Begin VB.Label Label7 
            Caption         =   "R$"
            Height          =   255
            Left            =   240
            TabIndex        =   13
            Top             =   840
            Width           =   375
         End
         Begin VB.Label Label6 
            Caption         =   "Casas Decimais:"
            Height          =   255
            Left            =   240
            TabIndex        =   12
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.TextBox edtAliquota 
         Height          =   375
         Left            =   1800
         TabIndex        =   8
         Text            =   "-3"
         Top             =   1320
         Width           =   2175
      End
      Begin VB.TextBox edtDescricao 
         Height          =   375
         Left            =   1800
         TabIndex        =   7
         Text            =   "Refrigerante"
         Top             =   840
         Width           =   4455
      End
      Begin VB.TextBox edtCodProduto 
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Text            =   "1234567890123"
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Quantidade:"
         Height          =   195
         Left            =   2760
         TabIndex        =   5
         Top             =   3480
         Width           =   870
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Unidade:"
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   3480
         Width           =   645
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Alíquota:"
         Height          =   195
         Left            =   360
         TabIndex        =   3
         Top             =   1440
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         Height          =   195
         Left            =   360
         TabIndex        =   2
         Top             =   960
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código do Produto:"
         Height          =   195
         Left            =   360
         TabIndex        =   1
         Top             =   480
         Width           =   1365
      End
   End
End
Attribute VB_Name = "frmVenderItemFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub btnVender_Click()
    Dim iRetorno As Integer
    Dim strNumCasasDecimais As String
    Dim strTipoDesconto As String
    
    If (rb2Casas.Value) Then
        strNumCasasDecimais = "2"
    Else
        strNumCasasDecimais = "3"
    End If
    
    If (rbPorcentagem.Value) Then
        strTipoDesconto = "%"
    Else
        strTipoDesconto = "$"
    End If
    
    iRetorno = Elgin.VendeItemFiscal(edtCodProduto.Text, edtDescricao.Text, edtAliquota.Text, _
                                       edtUnidade.Text, edtQuantidade.Text, strNumCasasDecimais, _
                                       edtValorUnitario.Text, strTipoDesconto, edtDesconto.Text)
                                       
     TrataRetorno (iRetorno)
     
End Sub
