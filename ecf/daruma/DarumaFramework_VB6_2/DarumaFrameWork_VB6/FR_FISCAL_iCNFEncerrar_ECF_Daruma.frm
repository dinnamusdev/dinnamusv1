VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFEncerrar_ECF_Daruma 
   Caption         =   "Método iCNFEncerrar_ECF_Daruma"
   ClientHeight    =   2715
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4860
   LinkTopic       =   "FR_FISCAL_iCNFEncerrar_ECF_Daruma"
   ScaleHeight     =   2715
   ScaleWidth      =   4860
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton TB_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1080
      TabIndex        =   3
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   2160
      Width           =   1455
   End
   Begin VB.TextBox TB_Msg_Promocional 
      Height          =   1455
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "FR_FISCAL_iCNFEncerrar_ECF_Daruma.frx":0000
      Top             =   480
      Width           =   4335
   End
   Begin VB.Label Label1 
      Caption         =   "Mensagem Promocional: "
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1935
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFEncerrar_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Enviar_Click()
Dim Str_Mensagem As String

        Str_Mensagem = TB_Msg_Promocional.Text

        iRetorno = iCNFEncerrar_ECF_Daruma(Str_Mensagem)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
