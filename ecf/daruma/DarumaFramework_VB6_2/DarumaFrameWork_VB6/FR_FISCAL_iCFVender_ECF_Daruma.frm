VERSION 5.00
Begin VB.Form FR_FISCAL_iCFVender_ECF_Daruma 
   Caption         =   "Método iCFVender_ECF_Daruma"
   ClientHeight    =   3720
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5625
   LinkTopic       =   "FR_FISCAL_iCFVender_ECF_Daruma"
   ScaleHeight     =   3720
   ScaleWidth      =   5625
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2400
      TabIndex        =   17
      Top             =   3240
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4080
      TabIndex        =   16
      Top             =   3240
      Width           =   1455
   End
   Begin VB.TextBox TB_Descricao 
      Height          =   285
      Left            =   1920
      TabIndex        =   7
      Text            =   "Bolacha"
      Top             =   2760
      Width           =   3615
   End
   Begin VB.TextBox TB_Unidade_Medida 
      Height          =   285
      Left            =   1920
      TabIndex        =   6
      Text            =   "UN"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox TB_Codigo_Item 
      Height          =   285
      Left            =   1920
      TabIndex        =   5
      Text            =   "7896230301136"
      Top             =   2040
      Width           =   1935
   End
   Begin VB.TextBox TB_Valor_Desc_Acresc 
      Height          =   285
      Left            =   1920
      TabIndex        =   4
      Text            =   "0,00"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox TB_TipoDesc_Acresc 
      Height          =   285
      Left            =   1920
      TabIndex        =   3
      Text            =   "D$"
      Top             =   1320
      Width           =   1575
   End
   Begin VB.TextBox TB_ValorUnitario 
      Height          =   285
      Left            =   1920
      TabIndex        =   2
      Text            =   "0,10"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox TB_Qtde 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "1,000"
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox TB_Aliquota 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Text            =   "I1"
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label8 
      Caption         =   "Descrição:"
      Height          =   375
      Left            =   840
      TabIndex        =   15
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Unidade Medida:"
      Height          =   495
      Left            =   360
      TabIndex        =   14
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Código Item:"
      Height          =   255
      Left            =   720
      TabIndex        =   13
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Valor Desc. /Acresc."
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   1680
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "Tipo Desc. /Acresc."
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Unitátio:"
      Height          =   255
      Left            =   600
      TabIndex        =   10
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Quantidade:"
      Height          =   255
      Left            =   720
      TabIndex        =   9
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Aliquota:"
      Height          =   255
      Left            =   960
      TabIndex        =   8
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FR_FISCAL_iCFVender_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim str_aliquota, Str_Qtde, Str_ValorUnit As String
Dim Str_Tipo_Desc_Acresc, Str_Valor_Desc_Acrec As String
Dim Str_Codigo_Item, Str_UnidadeMedida, Str_Descricao As String
        
        str_aliquota = TB_Aliquota.Text
        Str_Qtde = TB_Qtde.Text
        Str_ValorUnit = TB_ValorUnitario.Text
        Str_Tipo_Desc_Acresc = TB_TipoDesc_Acresc.Text
        Str_Valor_Desc_Acrec = TB_Valor_Desc_Acresc.Text
        Str_Codigo_Item = TB_Codigo_Item.Text
        Str_UnidadeMedida = TB_Unidade_Medida.Text
        Str_Descricao = TB_Descricao.Text

        iRetorno = iCFVender_ECF_Daruma(str_aliquota, Str_Qtde, Str_ValorUnit, Str_Tipo_Desc_Acresc, Str_Valor_Desc_Acrec, Str_Codigo_Item, Str_UnidadeMedida, Str_Descricao)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

