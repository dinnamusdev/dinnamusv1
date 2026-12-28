VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma"
   ClientHeight    =   1560
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3810
   LinkTopic       =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma"
   ScaleHeight     =   1560
   ScaleWidth      =   3810
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   2280
      TabIndex        =   3
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.ComboBox CBO_TipoAcrescDesc 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma.frx":0000
      Left            =   960
      List            =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma.frx":0010
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   960
      TabIndex        =   0
      Text            =   "1,00"
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label Label4 
      Caption         =   "Tipo:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   600
      Width           =   735
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
  Dim Str_TipoAcrescDesc, Str_ValorAcrescDesc As String

        Str_TipoAcrescDesc = CBO_TipoAcrescDesc.Text
        Str_ValorAcrescDesc = TB_ValorAcrescDesc.Text

        iRetorno = iCNFTotalizarComprovante_ECF(Str_TipoAcrescDesc, Str_ValorAcrescDesc)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
