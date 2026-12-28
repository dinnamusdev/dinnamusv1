VERSION 5.00
Begin VB.Form FR_FISCAL_CupomFiscalCompleto 
   Caption         =   "TestedeVendadeItensSemPararBuferizando"
   ClientHeight    =   2505
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5355
   LinkTopic       =   "Form1"
   ScaleHeight     =   2505
   ScaleWidth      =   5355
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3720
      TabIndex        =   7
      Top             =   1920
      Width           =   1335
   End
   Begin VB.CommandButton enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   6
      Top             =   1920
      Width           =   1335
   End
   Begin VB.TextBox qtd_linha 
      Height          =   375
      Left            =   3480
      TabIndex        =   5
      Text            =   "1"
      Top             =   1320
      Width           =   1575
   End
   Begin VB.TextBox qtd_item 
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Text            =   "10"
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox qtd_cupom 
      Height          =   375
      Left            =   3480
      TabIndex        =   1
      Text            =   "1"
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "Vender 0 item em 1 linha apenas?"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   3015
   End
   Begin VB.Label Label2 
      Caption         =   "Quantos itens você deseja em cada cupom?"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   3375
   End
   Begin VB.Label Label1 
      Caption         =   "Quantos cupons você deseja?"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   2415
   End
End
Attribute VB_Name = "FR_FISCAL_CupomFiscalCompleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command2_Click()
Unload Me
End Sub

Private Sub enviar_Click()

Dim x, y, z As Integer
Dim str_aliquota, str_produto, str_preco, str_codigo As String

str_aliquota = "II"
str_produto = "Item Teste"
str_preco = "1,00"
str_codigo = "1234567891"


'For x = 0 To x < StrToInt(qtd_cupom.Text)

iRetorno = iCFAbrirPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

iRetorno = iCFVenderResumido_ECF_Daruma(str_aliquota, str_preco, str_codigo, str_produto)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
'
  ' For y = 0 To y < StrToInt(qtd_item.Text)

    iRetorno = iCFVenderResumido_ECF_Daruma(str_aliquota, str_preco, str_codigo, str_produto)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
   ' Loop

iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

iRetorno = iCFEncerrarPadrao_ECF_Daruma()
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


'Loop






End Sub

