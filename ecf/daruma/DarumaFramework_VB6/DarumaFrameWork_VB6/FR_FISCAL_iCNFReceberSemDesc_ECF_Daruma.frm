VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma"
   ClientHeight    =   1590
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4095
   LinkTopic       =   "FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma"
   ScaleHeight     =   1590
   ScaleWidth      =   4095
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Text            =   "1,00"
      Top             =   600
      Width           =   1815
   End
   Begin VB.ComboBox CBO_TipoDesc_Acresc 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma.frx":0000
      Left            =   1200
      List            =   "FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma.frx":003A
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   840
      TabIndex        =   1
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   2520
      TabIndex        =   0
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label4 
      Caption         =   "Indice:"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   120
      Width           =   615
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFReceberSemDesc_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
  Dim Str_Indice, Str_Valor As String

        Str_Indice = CBO_Indice.Text
        Str_Valor = TB_Valor.Text

        iRetorno = iCNFReceberSemDesc_ECF_Daruma(Str_Indice, Str_Valor)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub
