VERSION 5.00
Begin VB.Form FR_FISCAL_confIndiceCadastrar_ECF_Daruma 
   Caption         =   "Método confIndiceCadastrar_ECF_Daruma"
   ClientHeight    =   3105
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   3105
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_indice 
      Height          =   285
      Left            =   1560
      TabIndex        =   8
      Text            =   "1|2|10|11|3"
      Top             =   2040
      Width           =   3735
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   4
      Top             =   2520
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Top             =   2520
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   480
      TabIndex        =   2
      Text            =   "08,00|07,00|S08,00|S07,00|12,00"
      Top             =   1200
      Width           =   4815
   End
   Begin VB.TextBox TB_Separador 
      Height          =   285
      Left            =   480
      TabIndex        =   1
      Text            =   "|"
      Top             =   2040
      Width           =   975
   End
   Begin VB.ComboBox CBO_TipoCadastro 
      Height          =   315
      ItemData        =   "FR_FISCAL_confIndiceCadastrar_ECF_Daruma.frx":0000
      Left            =   480
      List            =   "FR_FISCAL_confIndiceCadastrar_ECF_Daruma.frx":0010
      TabIndex        =   0
      Text            =   "Aliquota"
      Top             =   480
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "Índice:"
      Height          =   255
      Left            =   1560
      TabIndex        =   9
      Top             =   1680
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "Separador:"
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Cadastro:"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_confIndiceCadastrar_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim StrTipoAliquota As String
Dim StrValor As String
Dim StrSeparador As String
Dim StrIndice As String

StrTipoAliquota = CBO_TipoCadastro.Text
StrValor = TB_Valor.Text
StrSeparador = TB_Separador.Text
StrIndice = TB_indice.Text

iRetorno = confIndiceCadastrar_ECF_Daruma(StrTipoAliquota, StrValor, StrSeparados, StrIndice)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub


