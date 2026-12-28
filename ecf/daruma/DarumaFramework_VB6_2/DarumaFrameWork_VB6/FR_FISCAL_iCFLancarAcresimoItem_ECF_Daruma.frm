VERSION 5.00
Begin VB.Form FR_FISCAL_iCFLancarAcrescimoItem_ECF_Daruma 
   Caption         =   "Método iCFLancarAcrescimoItem_ECF_Daruma"
   ClientHeight    =   1905
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5670
   LinkTopic       =   "FR_FISCAL_iCFLancarAcresimoItem_ECF_Daruma"
   ScaleHeight     =   1905
   ScaleWidth      =   5670
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Tipo_Acrescimo 
      Height          =   285
      Left            =   1920
      TabIndex        =   7
      Text            =   "D$"
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   6
      Top             =   1320
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3960
      TabIndex        =   5
      Top             =   1320
      Width           =   1455
   End
   Begin VB.TextBox TB_Valor_Acrescimo 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "0,01"
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox TB_NumeroItem 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Text            =   "001"
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Acréscimo:"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Acréscimo:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Número Item:"
      Height          =   255
      Left            =   600
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFLancarAcrescimoItem_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Num_Item, Str_Tipo_Acrescimo, Str_Valor_Acrescimo As String

        Str_Num_Item = TB_NumeroItem.Text
        Str_Tipo_Acrescimo = TB_Tipo_Acrescimo.Text
        Str_Valor_Acrescimo = TB_Valor_Acrescimo.Text

        iRetorno = iCFLancarAcrescimoItem_ECF_Daruma(Str_Num_Item, Str_Tipo_Acrescimo, Str_Valor_Acrescimo)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Num_Item, Str_Tipo_Acrescimo, Str_Valor_Acrescimo As String

        Str_Num_Item = TB_NumeroItem
        Str_Tipo_Acrescimo = TB_Tipo_Acrescimo.Text
        Str_Valor_Acrescimo = TB_Valor_Acrescimo.Text

        iRetorno = iCFLancarAcrescimoItem_ECF_Daruma(Str_Num_Item, Str_Tipo_Acrescimo, Str_Valor_Acrescimo)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

