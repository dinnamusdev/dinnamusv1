VERSION 5.00
Begin VB.Form FR_FISCAL_rRetornarInformacao_ECF_Daruma 
   Caption         =   "Método rRetornarInformacao_ECF_Daruma"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10545
   LinkTopic       =   "FR_FISCAL_rRetornarInformacao_ECF_Daruma"
   ScaleHeight     =   4215
   ScaleWidth      =   10545
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_tam_inf 
      Height          =   285
      Left            =   7800
      TabIndex        =   6
      Text            =   "21"
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox TB_Retorno 
      Height          =   2925
      Left            =   1320
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   480
      Width           =   9135
   End
   Begin VB.TextBox TB_Indice 
      Height          =   285
      Left            =   3720
      TabIndex        =   2
      Text            =   "78"
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4440
      TabIndex        =   1
      Top             =   3600
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Informação    de Retorno:"
      Height          =   1215
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Tamanho da Variavel de Retorno:"
      Height          =   255
      Left            =   5160
      TabIndex        =   5
      Top             =   120
      Width           =   2535
   End
   Begin VB.Label Label1 
      Caption         =   "Indice da Informação desejada:"
      Height          =   255
      Left            =   1320
      TabIndex        =   3
      Top             =   120
      Width           =   2295
   End
End
Attribute VB_Name = "FR_FISCAL_rRetornarInformacao_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Indice As String
 Dim Str_Tamanho As String
 Dim Str_Informacao As String
 
 Str_Informacao = Space(txt_tam_inf.Text)
 
        Str_Indice = TB_Indice.Text
                
        iRetorno = rRetornarInformacao_ECF_Daruma(Str_Indice, Str_Informacao)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

        TB_Retorno.Text = Str_Informacao
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

