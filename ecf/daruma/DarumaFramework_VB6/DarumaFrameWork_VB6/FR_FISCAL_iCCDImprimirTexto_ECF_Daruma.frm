VERSION 5.00
Begin VB.Form FR_FISCAL_iCCDImprimirTexto_ECF_Daruma 
   Caption         =   "FR_FISCAL_iCCDImprimirTexto_ECF_Daruma"
   ClientHeight    =   2580
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6690
   LinkTopic       =   "FR_FISCAL_iCCDImprimirTexto_ECF_Daruma"
   ScaleHeight     =   2580
   ScaleWidth      =   6690
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Texto_Comprovante 
      Height          =   1815
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   2
      Text            =   "FR_FISCAL_iCCDImprimirTexto_ECF_Daruma.frx":0000
      Top             =   240
      Width           =   4815
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3600
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5160
      TabIndex        =   0
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Texto Comprovante:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   2175
   End
End
Attribute VB_Name = "FR_FISCAL_iCCDImprimirTexto_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Texto_Comprovante As String

        Str_Texto_Comprovante = TB_Texto_Comprovante.Text

        iRetorno = iCCDImprimirTexto_ECF_Daruma(Str_Texto_Comprovante)
        DarumaFramework_Mostrar_Retorno_ECF

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Form_Load()

End Sub
