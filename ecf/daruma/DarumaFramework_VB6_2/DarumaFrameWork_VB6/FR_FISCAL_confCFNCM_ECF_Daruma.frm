VERSION 5.00
Begin VB.Form FR_FISCAL_confCFNCM_ECF_Daruma 
   Caption         =   "Método  confCFNCM_ECF_Daruma"
   ClientHeight    =   2865
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4845
   LinkTopic       =   "Form 1"
   ScaleHeight     =   2865
   ScaleWidth      =   4845
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   6
      Top             =   2280
      Width           =   975
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   2280
      Width           =   975
   End
   Begin VB.TextBox TB_Tipo 
      Height          =   285
      Left            =   120
      TabIndex        =   4
      Text            =   "0"
      Top             =   1800
      Width           =   4455
   End
   Begin VB.TextBox TB_NCM 
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Text            =   "1012100"
      Top             =   1080
      Width           =   4455
   End
   Begin VB.Label Label3 
      Caption         =   "Tipo:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Código NCM:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Informe o NCM e o tipo (0 - Nacional ou 1 - Importado) do item que será vendido:"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   4455
   End
End
Attribute VB_Name = "FR_FISCAL_confCFNCM_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Enviar_Click()
Dim Str_CodNCM As String
Dim Str_Tipo As String

Str_CodNCM = TB_NCM.Text
Str_Tipo = TB_Tipo.Text

iRetorno = confCFNCM_ECF_Daruma(Str_CodNCM, Str_Tipo)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub
