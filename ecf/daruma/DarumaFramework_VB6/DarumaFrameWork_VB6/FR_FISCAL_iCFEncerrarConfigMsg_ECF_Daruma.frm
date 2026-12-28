VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma 
   Caption         =   "Form1"
   ClientHeight    =   2175
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5865
   LinkTopic       =   "Form1"
   ScaleHeight     =   2175
   ScaleWidth      =   5865
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Msg_Promocional 
      Height          =   1005
      Left            =   1440
      MultiLine       =   -1  'True
      TabIndex        =   2
      Text            =   "FR_FISCAL_iCFEncerrarConfigMsg_ECF_Daruma.frx":0000
      Top             =   600
      Width           =   3015
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4320
      TabIndex        =   0
      Top             =   1680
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
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()

End Sub
