VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma 
   Caption         =   "Método iCNFTotalizarComprovante_ECF_Daruma"
   ClientHeight    =   1875
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5850
   LinkTopic       =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma"
   ScaleHeight     =   1875
   ScaleWidth      =   5850
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4200
      TabIndex        =   3
      Top             =   1320
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   1320
      Width           =   1455
   End
   Begin VB.ComboBox CBO_TipoAcrescDesc 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma.frx":0000
      Left            =   1440
      List            =   "FR_FISCAL_iCNFTotalizarComprovante_ECF_Daruma.frx":0010
      TabIndex        =   1
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Text            =   "1,00"
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label4 
      Caption         =   "Tipo:"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   720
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
  Dim Str_TipoAcrescDesc As String
  Dim Str_ValorAcrescDesc As String

        Str_TipoAcrescDesc = CBO_TipoAcrescDesc.Text
        Str_ValorAcrescDesc = TB_ValorDescAcresc.Text

        iRetorno = iCNFTotalizarComprovante_ECF_Daruma(Str_TipoAcrescDesc, Str_ValorAcrescDesc)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

