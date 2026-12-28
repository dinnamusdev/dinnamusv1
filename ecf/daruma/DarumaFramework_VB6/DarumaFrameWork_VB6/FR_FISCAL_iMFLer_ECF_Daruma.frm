VERSION 5.00
Begin VB.Form FR_FISCAL_iMFLer_ECF_Daruma 
   Caption         =   "FR_FISCAL_iMFLer_ECF_Daruma"
   ClientHeight    =   1770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5325
   LinkTopic       =   "FR_FISCAL_iMFLer_ECF_Daruma"
   ScaleHeight     =   1770
   ScaleWidth      =   5325
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2040
      TabIndex        =   2
      Top             =   1200
      Width           =   1455
   End
   Begin VB.TextBox TB_Parametro_Final 
      Height          =   375
      Left            =   1560
      TabIndex        =   1
      Text            =   "ddMMaaaa"
      Top             =   600
      Width           =   2055
   End
   Begin VB.TextBox TB_Parametro_Inicial 
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Text            =   "ddMMaaaa"
      Top             =   120
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "Parâmetro Final:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Parâmetro Inicial:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iMFLer_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Parametro_Inicial, Str_Parametro_Final As String

        Str_Parametro_Inicial = TB_Parametro_Inicial.Text
        Str_Parametro_Final = TB_Parametro_Final.Text

        iRetorno = iMFLer_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
        DarumaFramework_Mostrar_Retorno_ECF
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub
