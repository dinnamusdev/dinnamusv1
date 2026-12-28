VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFCancelarDescontoItem_ECF_Daruma 
   Caption         =   "Método iCNFCancelarDescontoItem_ECF_Daruma"
   ClientHeight    =   1320
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6000
   LinkTopic       =   "FR_FISCAL_iCNFCancelarDescontoItem_ECF_Daruma"
   ScaleHeight     =   1320
   ScaleWidth      =   6000
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Indice 
      Height          =   285
      Left            =   2280
      TabIndex        =   2
      Text            =   "001"
      Top             =   240
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   840
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4320
      TabIndex        =   0
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Informe o Numero do Item:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   2775
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFCancelarDescontoItem_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
Dim Str_Item As String

        Str_Item = TB_indice.Text

        iRetorno = iCNFCancelarDescontoItem_ECF_Daruma(Str_Item)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
End Sub
