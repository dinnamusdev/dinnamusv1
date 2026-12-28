VERSION 5.00
Begin VB.Form FR_MODEM_tEnviarSMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método tEnviarSms_MODEM_DarumaFramework"
   ClientHeight    =   3675
   ClientLeft      =   7275
   ClientTop       =   3720
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   4845
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3360
      TabIndex        =   7
      Top             =   3120
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3360
      TabIndex        =   6
      Top             =   2280
      Width           =   1335
   End
   Begin VB.TextBox EB_RespostaModem 
      Height          =   285
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   3240
      Width           =   2895
   End
   Begin VB.TextBox EB_Mensagem 
      Height          =   1215
      Left            =   120
      MaxLength       =   160
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Text            =   "FR_MODEM_tEnviarSMS.frx":0000
      Top             =   1440
      Width           =   2895
   End
   Begin VB.TextBox EB_NumeroTelefone 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "0xxTelefone"
      Top             =   600
      Width           =   3015
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Resposta do Modem:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   2880
      Width           =   1515
   End
   Begin VB.Label LB_Mensagem 
      AutoSize        =   -1  'True
      Caption         =   "Mensagem a ser enviada:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1830
   End
   Begin VB.Label LB_NumeroTelefone 
      AutoSize        =   -1  'True
      Caption         =   "Numero do Telefone:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1500
   End
End
Attribute VB_Name = "FR_MODEM_tEnviarSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Apagar_Click()

EB_NumeroTelefone.Text = ""
EB_Mensagem.Text = ""
EB_RespostaMODEM.Text = ""

End Sub

Private Sub BT_Enviar_Click()

Dim iRetorno As Integer
Dim sNumeroTelefone As String
Dim sMensagem As String
Dim sResposta As String

sNumeroTelefone = EB_NumeroTelefone.Text
sMensagem = EB_Mensagem.Text

If (EB_Mensagem.Text = "") Then
     MsgBox "É preciso digitar o numero do telefone para envio do SMS diferente de 0"
     Else

iRetorno = tEnviarSms_MODEM_DarumaFramework(sNumeroTelefone, sMensagem)
If (iRetorno = 1) Then

    MsgBox "Mensagem Enviada com Sucesso!", vbInformation, "Daruma DLL Framework"
    EB_RespostaMODEM.Text = iRetorno

  Else
    MsgBox "Erro ao enviar a mensagem.", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":    EB_RespostaMODEM.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":    EB_RespostaMODEM.Text = "[-2] - Modem retornou erro"
      Case "-1":    EB_RespostaMODEM.Text = "[-1] - Erro de comunicação serial"
    End Select
    End If
End If

End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_Limpar_Click()
EB_RespostaMODEM.Text = " "
EB_Mensagem.Text = " "
EB_NumeroTelefone.Text = "0xxTelefone"
End Sub
