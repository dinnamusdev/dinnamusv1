VERSION 5.00
Begin VB.Form FR_FISCAL_PreVenda 
   Caption         =   "Pré Venda"
   ClientHeight    =   6360
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9345
   LinkTopic       =   "Form1"
   ScaleHeight     =   6360
   ScaleWidth      =   9345
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Index           =   1
      Left            =   7920
      TabIndex        =   11
      Top             =   5760
      Width           =   1215
   End
   Begin VB.TextBox TB_Valor 
      BackColor       =   &H80000016&
      Height          =   615
      Left            =   6480
      TabIndex        =   10
      Top             =   4920
      Width           =   2655
   End
   Begin VB.TextBox TB_Total 
      BackColor       =   &H80000016&
      Height          =   615
      Left            =   120
      TabIndex        =   9
      Top             =   4920
      Width           =   6135
   End
   Begin VB.CommandButton BT_Cheque 
      Caption         =   "Cheque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8160
      TabIndex        =   8
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton BT_Dinheiro 
      Caption         =   "Dinheiro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7080
      TabIndex        =   7
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton BT_FecharVenda 
      Caption         =   "Fechar Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Index           =   0
      Left            =   7080
      TabIndex        =   6
      Top             =   3360
      Width           =   2055
   End
   Begin VB.CommandButton BT_Cancelar 
      Caption         =   "Cancelar Itens"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7080
      TabIndex        =   5
      Top             =   2400
      Width           =   2055
   End
   Begin VB.TextBox TB_Itens 
      Height          =   3855
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   960
      Width           =   6135
   End
   Begin VB.TextBox TB_NumPreVendas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   41.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   7440
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.Label LB_Porta 
      Caption         =   "."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   375
      Left            =   3120
      TabIndex        =   12
      Top             =   240
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Numero Pré Venda:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7200
      TabIndex        =   2
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Itens Vendidos:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1935
   End
   Begin VB.Label FR_MODEM_ConexaoGPRS 
      Caption         =   "Você está usando a porta: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2895
   End
End
Attribute VB_Name = "FR_FISCAL_PreVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Cancelar_Click()
Dim iValor As Integer
iRetorno = iCFCancelarItem_ECF_Daruma("1")
If iRetorno = 1 Then
iValor = iValor - 10
TB_Itens.Text = TB_Itens.Text + "Cancelamento de Item: 001" + vbCr + vbLf
TB_Itens.Refresh
End If
iRetorno = iCFCancelarItem_ECF_Daruma("5")
    If iRetorno = 1 Then
    iValor = iValor - 10
    TB_Itens.Text = TB_Itens.Text + "Cancelamento de Item: 005" + vbCr + vbLf
    TB_Itens.Refresh
    End If
    iRetorno = iCFCancelarItem_ECF_Daruma("3")
        If iRetorno = 1 Then
        iValor = iValor - 10
        TB_Itens.Text = TB_Itens.Text + "Cancelamento de Item: 003" + vbCr + vbLf
        TB_Itens.Refresh
        End If
TB_Valor.Text = "R$"
TB_Valor.Text = TB_Valor.Text + Conversion.CStr(iValor)
TB_Valor.Text = TB_Valor.Text + "0,00"
BT_Cancelar.Enabled = False
End Sub

Private Sub BT_Cheque_Click()
iRetorno = iCFTotalizarCupom_ECF_Daruma("D$", "0,00")
iRetorno = iCFEfetuarPagamento_ECF_Daruma("Cheque", "100,00", "")
End Sub

Private Sub BT_Dinheiro_Click()
iRetorno = iCFTotalizarCupom_ECF_Daruma("D$", "0,00")
iRetorno = iCFEfetuarPagamento_ECF_Daruma("Dinheiro", "100,00", "")
End Sub

Private Sub BT_Fechar_Click(Index As Integer)
Unload Me
End Sub


Private Sub BT_FecharVenda_Click(Index As Integer)
iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
iRetorno = iCFEncerrarPadrao_ECF_Daruma()
iRetorno = confDesabilitarModoPreVenda_ECF_Daruma()
End Sub

Private Sub Form_Load()
Dim sInform As String
sInform = Space(100)
iRetorno = regRetornaValorChave_DarumaFramework("ECF", "PortaSerial", sInform)
If (iRetorno = 1) Then
LB_Porta.Caption = sInform
End If
End Sub


Private Sub TB_NumPreVendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

Dim iItens As Integer
Dim iValor As Integer
iRetorno = iCFAbrirPadrao_ECF_Daruma()

iValor = 0
iItens = Conversion.CInt(TB_NumPreVendas.Text)
    If iItens >= 50 Then
    iRetorno = confHabilitarModoPreVenda_ECF_Daruma()
    End If
Do While (iItens <> 0)
iRetorno = iCFVender_ECF_Daruma("FF", "1,00", "100,00", "D$", "0,00", "12345678901234", "UN", "Produto")
TB_Itens.Text = TB_Itens.Text + "12345678901234  Produto 1 x 100,00" + vbCrLf
TB_Itens.Refresh
TB_Total.Text = "R$"
iValor = iValor + 10
TB_Total.Text = TB_Total.Text + Conversion.CStr(iValor)
TB_Total.Text = TB_Total.Text + "0,00"
TB_Total.Refresh
iItens = iItens - 1
Loop
BT_Cancelar.Enabled = True
End If
End Sub





