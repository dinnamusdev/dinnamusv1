VERSION 5.00
Begin VB.Form FR_MODEM_rLerSMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método Para ler as Mensagens"
   ClientHeight    =   3060
   ClientLeft      =   7680
   ClientTop       =   3915
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   4560
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox EB_RespostaMODEM 
      Height          =   1455
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1440
      Width           =   2535
   End
   Begin VB.TextBox EB_NumeroSMS 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2535
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Resposta Recebida do Modem:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   2250
   End
   Begin VB.Label LB_NumeroSMS 
      AutoSize        =   -1  'True
      Caption         =   "Numero da Mensagem a ser Lida:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2385
   End
End
Attribute VB_Name = "FR_MODEM_rLerSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

Dim iRetorno As Integer
Dim iNumeroSMS As Integer
Dim sResposta As String

sResposta = Space(10000)

If (EB_NumeroSMS.Text = "") Then
    MsgBox "É preciso digitar o numero do SMS a ser lido ou 0 para todos os SMS"
    Else
    iNumeroSMS = Val(EB_NumeroSMS.Text)

iRetorno = rLerSMS_MODEM_DarumaFramework(iNumeroSMS, sResposta)
If (iRetorno = 1) Then

    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    EB_RespostaMODEM.Text = sResposta

  Else
    
    MsgBox "Erro ao listar as mensagens.", vbInformation, "Daruma DLL Framework"
    EB_RespostaMODEM.Text = sResposta

    End If
End If

End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub
