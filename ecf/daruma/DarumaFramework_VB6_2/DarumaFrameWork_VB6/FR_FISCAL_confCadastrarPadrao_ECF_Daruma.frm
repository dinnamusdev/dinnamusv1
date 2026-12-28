VERSION 5.00
Begin VB.Form FR_FISCAL_confCadastrarPadrao_ECF_Daruma 
   Caption         =   "Método confCadastrarPadrao_ECF_Daruma"
   ClientHeight    =   1740
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5580
   LinkTopic       =   "FR_FISCAL_confCadastrarPadrao_ECF_Daruma"
   ScaleHeight     =   1740
   ScaleWidth      =   5580
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CBO_TipoCadastro 
      Height          =   315
      ItemData        =   "FR_FISCAL_confCadastrarPadrao_ECF_Daruma.frx":0000
      Left            =   1200
      List            =   "FR_FISCAL_confCadastrarPadrao_ECF_Daruma.frx":0010
      TabIndex        =   4
      Text            =   "Aliquota"
      Top             =   240
      Width           =   1935
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1200
      TabIndex        =   2
      Text            =   "T05,00"
      Top             =   600
      Width           =   3855
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   1
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Cadastro:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   720
      TabIndex        =   3
      Top             =   600
      Width           =   495
   End
End
Attribute VB_Name = "FR_FISCAL_confCadastrarPadrao_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
Dim Str_TipoCadastro As String
Dim Str_Valor As String

        Str_TipoCadastro = CBO_TipoCadastro.Text
        Str_Valor = TB_Valor.Text

        iRetorno = confCadastrarPadrao_ECF_Daruma(Str_TipoCadastro, Str_Valor)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
