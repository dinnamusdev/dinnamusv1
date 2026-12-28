VERSION 5.00
Begin VB.Form FR_FISCAL_rRetornarInformaçãoSeparador_ECF_Daruma 
   Caption         =   "Método rRetornarInformaçãoSeparador_ECF_Daruma"
   ClientHeight    =   4815
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8580
   LinkTopic       =   "Form1"
   ScaleHeight     =   4815
   ScaleWidth      =   8580
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6840
      TabIndex        =   7
      Top             =   4080
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   5160
      TabIndex        =   6
      Top             =   4080
      Width           =   1335
   End
   Begin VB.TextBox TB_VSignificativo 
      Height          =   285
      Left            =   5280
      TabIndex        =   3
      Text            =   "1"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox TB_Retorno 
      Height          =   2415
      Left            =   240
      TabIndex        =   2
      Top             =   1440
      Width           =   8055
   End
   Begin VB.TextBox TB_Indice 
      Height          =   285
      Left            =   1080
      TabIndex        =   0
      Text            =   "78"
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Retorno da Informação:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   1080
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Valor Significativo:"
      Height          =   255
      Left            =   3840
      TabIndex        =   4
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Indice:"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   615
   End
End
Attribute VB_Name = "FR_FISCAL_rRetornarInformaçãoSeparador_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

Dim Str_Indice As String
Dim Str_VSignificativo As String
Dim Str_RInformacao As String * 10000

    Str_Indice = TB_indice.Text
    Str_VSignificativo = TB_VSignificativo.Text
    
iRetorno = rRetornarInformacaoSeparador_ECF_Daruma(Str_Indice, Str_VSignificativo, Str_RInformacao)
TB_Retorno.Text = Str_RInformacao
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

