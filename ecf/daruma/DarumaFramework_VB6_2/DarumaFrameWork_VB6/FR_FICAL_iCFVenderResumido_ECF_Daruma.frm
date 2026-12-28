VERSION 5.00
Begin VB.Form FR_FISCAL_iCFVenderResumido_ECF_Daruma 
   Caption         =   "Método iCFVenderResumido_ECF_Daruma"
   ClientHeight    =   2355
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5295
   LinkTopic       =   "FR_FISCAL_iCFVenderResumido_ECF_Daruma"
   ScaleHeight     =   2355
   ScaleWidth      =   5295
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2040
      TabIndex        =   9
      Top             =   1800
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   8
      Top             =   1800
      Width           =   1455
   End
   Begin VB.TextBox TB_Descricao 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Text            =   "Bolacha"
      Top             =   1320
      Width           =   3495
   End
   Begin VB.TextBox TB_Codigo_Item 
      Height          =   285
      Left            =   1440
      TabIndex        =   2
      Text            =   "7896230301136"
      Top             =   960
      Width           =   1935
   End
   Begin VB.TextBox TB_ValorUnitario 
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Text            =   "0,10"
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox TB_Aliquota 
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Text            =   "I1"
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label8 
      Caption         =   "Descrição:"
      Height          =   375
      Left            =   360
      TabIndex        =   7
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Código Item:"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Unitátio:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Aliquota:"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FR_FISCAL_iCFVenderResumido_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim str_aliquota, Str_ValorUnit, Str_Codigo_Item, Str_Descricao As String

        str_aliquota = TB_Aliquota.Text
        Str_ValorUnit = TB_ValorUnitario.Text
        Str_Codigo_Item = TB_Codigo_Item.Text
        Str_Descricao = TB_Descricao.Text

        iRetorno = iCFVenderResumido_ECF_Daruma(str_aliquota, Str_ValorUnit, Str_Codigo_Item, Str_Descricao)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

