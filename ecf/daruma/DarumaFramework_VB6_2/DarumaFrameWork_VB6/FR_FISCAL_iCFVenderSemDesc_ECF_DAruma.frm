VERSION 5.00
Begin VB.Form FR_FISCAL_iCFVenderSemDesc_ECF_DAruma 
   Caption         =   "Método iCFVenderSemDesc_ECF_Daruma"
   ClientHeight    =   2925
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5340
   LinkTopic       =   "FR_FISCAL_iCFVenderSemDesc_ECF_DAruma"
   ScaleHeight     =   2925
   ScaleWidth      =   5340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   13
      Top             =   2520
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   12
      Top             =   2520
      Width           =   1455
   End
   Begin VB.TextBox TB_Descricao 
      Height          =   285
      Left            =   1680
      TabIndex        =   5
      Text            =   "Bolacha"
      Top             =   2040
      Width           =   3615
   End
   Begin VB.TextBox TB_Unidade_Medida 
      Height          =   285
      Left            =   1680
      TabIndex        =   4
      Text            =   "UN"
      Top             =   1680
      Width           =   735
   End
   Begin VB.TextBox TB_CodigoItem 
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      Text            =   "7896230301136"
      Top             =   1320
      Width           =   1935
   End
   Begin VB.TextBox TB_ValorUnitario 
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      Text            =   "0,10"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox TB_Qtde 
      Height          =   285
      Left            =   1680
      TabIndex        =   1
      Text            =   "1,000"
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox TB_Aliquota 
      Height          =   285
      Left            =   1680
      TabIndex        =   0
      Text            =   "I1"
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label8 
      Caption         =   "Descrição:"
      Height          =   375
      Left            =   600
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Unidade Medida:"
      Height          =   495
      Left            =   120
      TabIndex        =   10
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Código Item:"
      Height          =   255
      Left            =   480
      TabIndex        =   9
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Unitátio:"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Quantidade:"
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Aliquota:"
      Height          =   255
      Left            =   720
      TabIndex        =   6
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FR_FISCAL_iCFVenderSemDesc_ECF_DAruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim str_aliquota, Str_Qtde, Str_ValorUnit As String
        Dim Str_Codigo_Item, Str_UnidadeMedida, Str_Descricao As String

        str_aliquota = TB_Aliquota.Text
        Str_Qtde = TB_Qtde.Text
        Str_ValorUnit = TB_ValorUnitario.Text
        Str_Codigo_Item = TB_CodigoItem.Text
        Str_UnidadeMedida = TB_Unidade_Medida.Text
        Str_Descricao = TB_Descricao.Text
        iRetorno = iCFVenderSemDesc_ECF_Daruma(str_aliquota, Str_Qtde, Str_ValorUnit, Str_Codigo_Item, Str_UnidadeMedida, Str_Descricao)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

