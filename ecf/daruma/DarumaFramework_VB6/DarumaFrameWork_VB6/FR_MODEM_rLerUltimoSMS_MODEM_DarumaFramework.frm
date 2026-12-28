VERSION 5.00
Begin VB.Form FR_MODEM_rLerUltimoSMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método Para ler a Ultima Mensagem "
   ClientHeight    =   2490
   ClientLeft      =   7875
   ClientTop       =   4320
   ClientWidth     =   4995
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2490
   ScaleWidth      =   4995
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3480
      TabIndex        =   2
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox EB_RespostaMODEM 
      Height          =   1695
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   600
      Width           =   3015
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Resposta Recebida do Modem:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2250
   End
End
Attribute VB_Name = "FR_MODEM_rLerUltimoSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

Dim iRetorno As Integer
Dim sResposta As String

sResposta = Space(5000)

iRetorno = rLerUltimoSMS_MODEM_DarumaFramework(sResposta)
If (iRetorno = 1) Then

    MsgBox "Ultima Mensagem Listada com sucesso!", vbInformation, "Daruma DLL Framework"
    EB_RespostaMODEM.Text = sResposta

  Else
    
    MsgBox "Erro ao listar a ultima mensagen.", vbInformation, "Daruma DLL Framework"
    EB_RespostaMODEM.Text = sResposta

End If

End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub
