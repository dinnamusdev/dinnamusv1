VERSION 5.00
Begin VB.Form FR_MODEM_rListarSMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método rListarSMS_MODEM_DarumaFramework"
   ClientHeight    =   2220
   ClientLeft      =   7875
   ClientTop       =   4320
   ClientWidth     =   3885
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   3885
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   5
      Text            =   "FR_MODEM_rListarSMS_MODEM_DarumaFramework.frx":0000
      Top             =   1560
      Width           =   3615
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   1440
      TabIndex        =   4
      Top             =   960
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   2640
      TabIndex        =   3
      Top             =   960
      Width           =   975
   End
   Begin VB.CommandButton BT_Listar 
      Caption         =   "Listar"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   975
   End
   Begin VB.TextBox EB_RespostaMODEM 
      Height          =   375
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   480
      Width           =   3375
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Resposta Recebida do Modem:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2250
   End
End
Attribute VB_Name = "FR_MODEM_rListarSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_Limpar_Click()
EB_RespostaModem.Text = ""

End Sub

Private Sub BT_Listar_Click()
Dim iRetorno As Integer
Dim sResposta As String

sResposta = Space(5000)

iRetorno = rListarSms_MODEM_DarumaFramework()
If (iRetorno = 1) Then

    MsgBox "SMS Listados com sucesso!", vbInformation, "Daruma DLL Framework"
    EB_RespostaModem.Text = iRetorno

  Else
    
    MsgBox "Erro ao listar os SMS!", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":     EB_RespostaModem.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":     EB_RespostaModem.Text = "[-2] - Modem retornou erro"
      Case "-1":     EB_RespostaModem.Text = "[-1] - Erro de comunicação serial"
    End Select
End If
End Sub
