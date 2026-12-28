VERSION 5.00
Begin VB.Form FR_FISCAL_iCFCancelarItem 
   Caption         =   "Método iCFCancelarItem_ECF_Daruma"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4995
   LinkTopic       =   "FR_FISCAL_iCFCancelarItem"
   ScaleHeight     =   1500
   ScaleWidth      =   4995
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1800
      TabIndex        =   3
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.TextBox TB_NumeroItem 
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Text            =   "001"
      Top             =   360
      Width           =   3255
   End
   Begin VB.Label Label3 
      Caption         =   "Numero do Item:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iCFCancelarItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
  Dim Str_Numero_Item As String

        Str_Numero_Item = TB_NumeroItem.Text
        iRetorno = iCFCancelarItem_ECF_Daruma(Str_Numero_Item)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

