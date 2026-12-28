VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFCancelarAcrescimoItem_ECF_Daruma 
   Caption         =   "Método iCNFCancelarAcrescimoItem_ECF_Daruma"
   ClientHeight    =   1455
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6030
   LinkTopic       =   "FR_FISCAL_iCNFCancelarAcrescimoItem_ECF_Daruma"
   ScaleHeight     =   1455
   ScaleWidth      =   6030
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   960
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   960
      Width           =   1455
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   2160
      TabIndex        =   0
      Text            =   "001"
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Informe o Numero do Item:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   2775
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFCancelarAcrescimoItem_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
Dim Str_Indice As String

        Str_Indice = TB_ValorDescAcresc

        iRetorno = iCNFCancelarAcrescimoItem_ECF_Daruma(Str_Indice)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

