VERSION 5.00
Begin VB.Form FR_FISCAL_rRetornarInformacao_ECF_Daruma 
   Caption         =   "FR_FISCAL_rRetornarInformacao_ECF_Daruma"
   ClientHeight    =   4065
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6030
   LinkTopic       =   "FR_FISCAL_rRetornarInformacao_ECF_Daruma"
   ScaleHeight     =   4065
   ScaleWidth      =   6030
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Retorno 
      Height          =   2925
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   6
      Top             =   480
      Width           =   5775
   End
   Begin VB.TextBox TB_Indice 
      Height          =   285
      Left            =   720
      TabIndex        =   3
      Text            =   "78"
      Top             =   120
      Width           =   975
   End
   Begin VB.TextBox TB_Tamanho 
      Height          =   285
      Left            =   3240
      TabIndex        =   2
      Text            =   "20"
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
   Begin VB.Label Label1 
      Caption         =   "Indice: "
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Tamanho:"
      Height          =   255
      Left            =   2400
      TabIndex        =   4
      Top             =   120
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_rRetornarInformacao_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Indice, Str_Tamanho, Str_Informacao As String
        
        Str_Indice = TB_Indice.Text
        Str_Tamanho = TB_Tamanho.Text
        
        Str_Informacao = Space(Str_Tamanho)
        iRetorno = rRetornarInformacao_ECF_Daruma(Str_Indice, Str_Informacao)
        DarumaFramework_Mostrar_Retorno_ECF

        TB_Retorno.Text = Str_Informacao
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Form_Load()

End Sub
