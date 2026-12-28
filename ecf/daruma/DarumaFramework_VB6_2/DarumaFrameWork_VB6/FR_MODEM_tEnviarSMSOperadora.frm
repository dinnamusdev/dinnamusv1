VERSION 5.00
Begin VB.Form FR_MODEM_tEnviarSMSOperadora 
   Caption         =   "Método tEnviarSms_MODEM_DarumaFramework"
   ClientHeight    =   4815
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5805
   LinkTopic       =   "Form1"
   ScaleHeight     =   4815
   ScaleWidth      =   5805
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_chip 
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Text            =   "SIM1"
      Top             =   1560
      Width           =   4215
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   8
      Top             =   4200
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   4560
      TabIndex        =   7
      Top             =   3600
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   4560
      TabIndex        =   6
      Top             =   3000
      Width           =   1095
   End
   Begin VB.TextBox EB_RespostaModem 
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   4200
      Width           =   4215
   End
   Begin VB.TextBox EB_Mensagem 
      Height          =   1215
      Left            =   120
      MaxLength       =   160
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Text            =   "FR_MODEM_tEnviarSMSOperadora.frx":0000
      Top             =   2400
      Width           =   4215
   End
   Begin VB.TextBox EB_NumeroTelefone 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Text            =   "0xxTelefone"
      Top             =   600
      Width           =   4215
   End
   Begin VB.Label lbl4 
      Caption         =   "Chip para Envio (SIM1 ou SIM2)"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   1200
      Width           =   2535
   End
   Begin VB.Label Label3 
      Caption         =   "Resposta do Modem:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   3840
      Width           =   2415
   End
   Begin VB.Label Label2 
      Caption         =   "Mensagem a ser Enviada"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   2040
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Número do Telefone:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "FR_MODEM_tEnviarSMSOperadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command2_Click()

Dim iRetorno, rRetorno As Integer
Dim sNumeroTelefone As String
Dim sMensagem As String
Dim sResposta As String

rRetorno = regBandejaInicio_MODEM_DarumaFramework(txt_chip.Text)

If (rRetorno <> 1) Then
MsgBox ("Erro durante a fase de definição de operadora!")
Else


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

End If

End Sub

Private Sub Command3_Click()
Unload Me

End Sub

