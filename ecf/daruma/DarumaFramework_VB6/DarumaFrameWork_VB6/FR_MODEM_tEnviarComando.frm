VERSION 5.00
Begin VB.Form FR_MODEM_tEnviarComando 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método Para Envio de Comandos"
   ClientHeight    =   3900
   ClientLeft      =   7275
   ClientTop       =   4320
   ClientWidth     =   5175
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   5175
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   435
      Left            =   3600
      TabIndex        =   7
      Top             =   3240
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   435
      Left            =   3600
      TabIndex        =   6
      Top             =   2640
      Width           =   1335
   End
   Begin VB.TextBox EB_RespostaModem 
      Height          =   1245
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   1680
      Width           =   2775
   End
   Begin VB.TextBox EB_Tamanho 
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Text            =   "250"
      Top             =   3480
      Width           =   1215
   End
   Begin VB.TextBox EB_ComandoEnviado 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "AT+IPR?"
      Top             =   600
      Width           =   4935
   End
   Begin VB.Label LB_ComandoAT 
      AutoSize        =   -1  'True
      Caption         =   "Ex.: Verifica a Velocidade da Serial: AT+IPR?"
      Height          =   195
      Left            =   1680
      TabIndex        =   8
      Top             =   960
      Width           =   3225
   End
   Begin VB.Label LB_NomeChave 
      AutoSize        =   -1  'True
      Caption         =   "Resposta do Modem, apos conclusao:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   2730
   End
   Begin VB.Label LB_TamanhoComando 
      AutoSize        =   -1  'True
      Caption         =   "Tamanho da Resposta, retornada:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   3120
      Width           =   2430
   End
   Begin VB.Label LB_Parametors 
      AutoSize        =   -1  'True
      Caption         =   "Comando a ser Enviado:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1740
   End
End
Attribute VB_Name = "FR_MODEM_tEnviarComando"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub BT_Fechar_Click()

Unload Me

End Sub
