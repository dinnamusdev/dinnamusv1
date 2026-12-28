VERSION 5.00
Begin VB.Form FR_FISCAL_iCFLancarDescontoItem_ECF_Daruma 
   Caption         =   "Método iCFLancarDescontoItem_ECF_Daruma"
   ClientHeight    =   1830
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5625
   LinkTopic       =   "FR_FISCAL_iCFLancarDescontoItem_ECF_Daruma"
   ScaleHeight     =   1830
   ScaleWidth      =   5625
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   7
      Top             =   1320
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4080
      TabIndex        =   6
      Top             =   1320
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor_Desconto 
      Height          =   285
      Left            =   2040
      TabIndex        =   2
      Text            =   "0,01"
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox TB_Tipo_Desconto 
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Text            =   "D$"
      Top             =   480
      Width           =   1575
   End
   Begin VB.TextBox TB_Numero_Item 
      Height          =   285
      Left            =   2040
      TabIndex        =   0
      Text            =   "001"
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Acréscimo:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Acréscimo:"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Número Item:"
      Height          =   255
      Left            =   720
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFLancarDescontoItem_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Num_Item, Str_Tipo_Desconto, Str_Valor_Desconto As String

        Str_Num_Item = TB_Numero_Item.Text
        Str_Tipo_Desconto = TB_Tipo_Desconto.Text
        Str_Valor_Desconto = TB_Valor_Desconto.Text
        iRetorno = iCFLancarDescontoItem_ECF_Daruma(Str_Num_Item, Str_Tipo_Desconto, Str_Valor_Desconto)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

