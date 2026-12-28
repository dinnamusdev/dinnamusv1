VERSION 5.00
Begin VB.Form FR_MODEM_eApagarSms 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método para Apagar Mensagens"
   ClientHeight    =   1875
   ClientLeft      =   7485
   ClientTop       =   4320
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1875
   ScaleWidth      =   4455
   Begin VB.TextBox EB_RespostaModem 
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Top             =   1440
      Width           =   2775
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   1320
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3000
      TabIndex        =   3
      Top             =   480
      Width           =   1335
   End
   Begin VB.TextBox EB_NumeroSMS 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2775
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Resposta Recebida do Modem:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   2250
   End
   Begin VB.Label LB_NumeroSMS 
      AutoSize        =   -1  'True
      Caption         =   "Numero da Mensagem a ser Apagada:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2730
   End
End
Attribute VB_Name = "FR_MODEM_eApagarSms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()


Dim iRetorno As Integer
Dim iNumeroSMS As Integer

If ((EB_NumeroSMS.Text = "") Or (Val(EB_NumeroSMS.Text) = 0)) Then
    MsgBox "É preciso digitar o numero do SMS diferente de 0"
    Else

    iNumeroSMS = Val(EB_NumeroSMS.Text)

iRetorno = eApagarSms_MODEM_DarumaFramework(iNumeroSMS)
If (iRetorno = 1) Then

    MsgBox "Mensagem apagada com sucesso", vbInformation, "Daruma DLL Framework"
    EB_RespostaModem.Text = iRetorno
  Else
    MsgBox "Erro ao apagar a mensagem", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-2":    EB_RespostaModem.Text = "[-2] - Modem retornou erro"
      Case "-1":    EB_RespostaModem.Text = "[-1] - Erro de comunicação serial"
    End Select
  End If
End If

End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub

