VERSION 5.00
Begin VB.Form FR_FISCAL_iCNFReceber_ECF_Daruma 
   Caption         =   "Método iCNFReceber_ECF_Daruma"
   ClientHeight    =   2655
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4665
   LinkTopic       =   "FR_FISCAL_iCNFReceber_ECF_Daruma"
   ScaleHeight     =   2655
   ScaleWidth      =   4665
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3120
      TabIndex        =   9
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1440
      TabIndex        =   8
      Top             =   2160
      Width           =   1455
   End
   Begin VB.ComboBox CBO_TipoDesc_Acresc 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCNFReceber_ECF_Daruma.frx":0000
      Left            =   2760
      List            =   "FR_FISCAL_iCNFReceber_ECF_Daruma.frx":0010
      TabIndex        =   7
      Top             =   1200
      Width           =   1215
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   2760
      TabIndex        =   6
      Text            =   "0,10"
      Top             =   1680
      Width           =   1815
   End
   Begin VB.ComboBox CBO_IndiceTotalizador 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCNFReceber_ECF_Daruma.frx":0024
      Left            =   2760
      List            =   "FR_FISCAL_iCNFReceber_ECF_Daruma.frx":005E
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox TB_ValorRecebimento 
      Height          =   285
      Left            =   2760
      TabIndex        =   1
      Text            =   "1,00"
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label4 
      Caption         =   "Tipo Desconto/ Acrescimo:"
      Height          =   255
      Left            =   720
      TabIndex        =   4
      Top             =   1200
      Width           =   2415
   End
   Begin VB.Label Label3 
      Caption         =   "Valor do Recebimento"
      Height          =   255
      Left            =   1080
      TabIndex        =   3
      Top             =   720
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Índice do Totalizador Não Fiscal:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   240
      Width           =   2415
   End
   Begin VB.Label Label1 
      Caption         =   "Valor Desc./Acresc.:"
      Height          =   255
      Left            =   1200
      TabIndex        =   0
      Top             =   1680
      Width           =   2775
   End
End
Attribute VB_Name = "FR_FISCAL_iCNFReceber_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Text2_Change()

End Sub

Private Sub TB_Numero_Item_Click()
  Dim Str_Indice As String
  Dim Str_Valor_Recebimento As String
  Dim Str_Tipo_Desc_Acresc As String
  Dim Str_Valor_Desc_Acresc As String

        Str_Indice = CBO_IndiceTotalizador.Text
        Str_Valor_Recebimento = TB_ValorRecebimento.Text
        Str_Tipo_Desc_Acresc = CBO_TipoDesc_Acresc.Text
        Str_Valor_Desc_Acresc = TB_ValorDescAcresc.Text

        iRetorno = iCNFReceber_ECF_Daruma(Str_Indice, Str_Valor_Recebimento, Str_Tipo_Desc_Acresc, Str_Valor_Desc_Acresc)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
End Sub
