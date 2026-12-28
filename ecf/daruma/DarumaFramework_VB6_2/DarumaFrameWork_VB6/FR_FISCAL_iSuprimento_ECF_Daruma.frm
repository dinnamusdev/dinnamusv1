VERSION 5.00
Begin VB.Form FR_FISCAL_iSuprimento_ECF_Daruma 
   Caption         =   "Método iSuprimento_ECF_Daruma"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5475
   LinkTopic       =   "FR_FISCAL_iSuprimento_ECF_Daruma"
   ScaleHeight     =   2130
   ScaleWidth      =   5475
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Mensagem 
      Height          =   1005
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "FR_FISCAL_iSuprimento_ECF_Daruma.frx":0000
      Top             =   600
      Width           =   3015
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   1
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Text            =   "1,00"
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Informação Adicional :"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Valor :"
      Height          =   255
      Left            =   1200
      TabIndex        =   4
      Top             =   240
      Width           =   615
   End
End
Attribute VB_Name = "FR_FISCAL_iSuprimento_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Valor As String
 Dim Str_Mensagem As String

        Str_Valor = TB_Valor.Text
        Str_Mensagem = TB_Mensagem.Text

        iRetorno = iSuprimento_ECF_Daruma(Str_Valor, Str_Mensagem)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
