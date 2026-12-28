VERSION 5.00
Begin VB.Form frmStatusCupom 
   Caption         =   "Status Cupom"
   ClientHeight    =   4890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4890
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtData 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   10
      Top             =   1800
      Width           =   2055
   End
   Begin VB.TextBox edtHora 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   9
      Top             =   1320
      Width           =   2055
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2400
      TabIndex        =   15
      Top             =   4200
      Width           =   1575
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   600
      TabIndex        =   14
      Top             =   4200
      Width           =   1575
   End
   Begin VB.TextBox edtQtdItens 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   13
      Top             =   3240
      Width           =   2055
   End
   Begin VB.TextBox edtGrandeTotal 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   12
      Top             =   2760
      Width           =   2055
   End
   Begin VB.TextBox edtSubtotal 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   11
      Top             =   2280
      Width           =   2055
   End
   Begin VB.TextBox edtNumCupom 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   8
      Top             =   840
      Width           =   2055
   End
   Begin VB.TextBox edtNumECF 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   7
      Top             =   360
      Width           =   2055
   End
   Begin VB.Label Label8 
      Caption         =   "Quantidade de Itens:"
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label Label7 
      Caption         =   "Grande Total: R$"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Subtotal: R$"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   2400
      Width           =   975
   End
   Begin VB.Label Label5 
      Caption         =   "Data:"
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label4 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   480
      TabIndex        =   2
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Número do Cupom:"
      Height          =   255
      Left            =   480
      TabIndex        =   1
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Nº do ECF:"
      Height          =   255
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   855
   End
End
Attribute VB_Name = "frmStatusCupom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim strNumCaixa As String
    Dim strNumCupom As String
    Dim strHora As String
    Dim strData As String
    Dim strSubtotal As String
    Dim strGrandeTotal As String
    Dim strQtdItens As String
    Dim iRetorno As Integer
   
    strNumCaixa = Space(4)
    strTipoDocumento = Space(4)
    strNumCupom = Space(12)
    strHora = Space(6)
    strData = Space(6)
    strSubtotal = Space(14)
    strGrandeTotal = Space(18)
    strQtdItens = Space(6)
                                    
    iRetorno = Elgin.VerificaStatusCupom(strNumCaixa, strNumCupom, strHora, _
                                           strData, strSubtotal, strGrandeTotal, strQtdItens)
    TrataRetorno (iRetorno)
    
    edtNumECF.Text = strNumCaixa
    edtNumCupom.Text = strNumCupom
    edtHora.Text = strHora
    edtData.Text = strData
    edtSubtotal.Text = strSubtotal
    edtGrandeTotal.Text = strGrandeTotal
    edtQtdItens.Text = strQtdItens
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
