VERSION 5.00
Begin VB.Form FR_FISCAL_iRGImprimirTexto_ECF_Daruma 
   Caption         =   "Método iRGImprimirTexto_ECF_Daruma"
   ClientHeight    =   2505
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6630
   LinkTopic       =   "FR_FISCAL_iRGImprimirTexto_ECF_Daruma"
   ScaleHeight     =   2505
   ScaleWidth      =   6630
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5040
      TabIndex        =   2
      Top             =   2040
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3480
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
   End
   Begin VB.TextBox TB_Texto_Relatorio 
      Height          =   1815
      Left            =   1680
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "FR_FISCAL_iRGImprimirTexto_ECF_Daruma.frx":0000
      Top             =   120
      Width           =   4815
   End
   Begin VB.Label Label3 
      Caption         =   "Texto Livre:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2175
   End
End
Attribute VB_Name = "FR_FISCAL_iRGImprimirTexto_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
  Dim Str_Texto_Relatorio As String
  
        Str_Texto_Relatorio = TB_Texto_Relatorio.Text
                
        iRetorno = iRGImprimirTexto_ECF_Daruma(Str_Texto_Relatorio)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

