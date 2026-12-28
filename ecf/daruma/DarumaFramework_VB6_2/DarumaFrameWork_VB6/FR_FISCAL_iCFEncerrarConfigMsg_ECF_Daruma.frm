VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma 
   Caption         =   "Método iCFEncerrarConfigMsg_ECF_Daruma"
   ClientHeight    =   1725
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7350
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   7350
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Msg_Promocional 
      Height          =   405
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   2
      Text            =   "FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma.frx":0000
      Top             =   480
      Width           =   7095
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   4200
      TabIndex        =   1
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5760
      TabIndex        =   0
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Mensagem Promocional:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   1815
   End
End
Attribute VB_Name = "FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Mensagem As String

        Str_Mensagem = TB_Msg_Promocional.Text

        iRetorno = iCFEncerrarConfigMsg_ECF_Daruma(Str_Mensagem)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()

End Sub

