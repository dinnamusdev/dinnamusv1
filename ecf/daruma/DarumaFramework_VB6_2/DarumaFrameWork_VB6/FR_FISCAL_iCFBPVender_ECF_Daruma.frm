VERSION 5.00
Begin VB.Form FR_FISCAL_iCFBPVender_ECF_Daruma 
   Caption         =   "Método iCFBPVender_ECF_Daruma"
   ClientHeight    =   2640
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6450
   LinkTopic       =   "FR_FISCAL_iCFBPVender_ECF_Daruma"
   ScaleHeight     =   2640
   ScaleWidth      =   6450
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Descricao 
      Height          =   285
      Left            =   2160
      TabIndex        =   6
      Text            =   "Bagagem"
      Top             =   240
      Width           =   3255
   End
   Begin VB.TextBox TB_Aliquota 
      Height          =   285
      Left            =   2160
      TabIndex        =   5
      Text            =   "II"
      Top             =   600
      Width           =   1935
   End
   Begin VB.TextBox TB_Valor 
      Height          =   285
      Left            =   2160
      TabIndex        =   4
      Text            =   "5,00"
      Top             =   960
      Width           =   1935
   End
   Begin VB.ComboBox CBO_TipoAcrescDesc 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCFBPVender_ECF_Daruma.frx":0000
      Left            =   2160
      List            =   "FR_FISCAL_iCFBPVender_ECF_Daruma.frx":0010
      TabIndex        =   3
      Text            =   "D%"
      Top             =   1320
      Width           =   1575
   End
   Begin VB.TextBox TB_ValorAcrescDesc 
      Height          =   285
      Left            =   2160
      TabIndex        =   2
      Text            =   "0,10"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3240
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4920
      TabIndex        =   0
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "Descrição:"
      Height          =   255
      Left            =   1200
      TabIndex        =   11
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Situação Tributária:"
      Height          =   255
      Left            =   600
      TabIndex        =   10
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label7 
      Caption         =   "Valor:"
      Height          =   255
      Left            =   1560
      TabIndex        =   9
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Tipo Acrescimo/Desconto:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label Label11 
      Caption         =   "Valor Acrescimo/Desconto:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   2175
   End
End
Attribute VB_Name = "FR_FISCAL_iCFBPVender_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Descricao As String
Dim str_aliquota As String
Dim Str_Valor As String
Dim Str_TipoAcrescDesc As String
Dim Str_ValorAcrescDesc As String

        Str_Descricao = TB_Descricao.Text
        str_aliquota = TB_Aliquota.Text
        Str_Valor = TB_Valor.Text
        Str_TipoAcrescDesc = CBO_TipoAcrescDesc.Text
        Str_ValorAcrescDesc = TB_ValorAcrescDesc.Text

        iRetorno = iCFBPVender_ECF_Daruma(str_aliquota, Str_Valor, Str_TipoAcrescDesc, Str_ValorAcrescDesc, Str_Descricao)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Prestadora_Change()

End Sub

