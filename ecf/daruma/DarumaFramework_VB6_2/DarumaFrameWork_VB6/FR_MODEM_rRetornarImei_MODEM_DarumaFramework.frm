VERSION 5.00
Begin VB.Form FR_MODEM_rRetornarImei 
   Caption         =   "Método rRetornarImei_MODEM_DarumaFramework"
   ClientHeight    =   1845
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   ScaleHeight     =   1845
   ScaleWidth      =   6135
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox EB_IMEI 
      Height          =   375
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   720
      Width           =   5415
   End
   Begin VB.CommandButton BT_ObterIMEI 
      Caption         =   "Obter IMEI"
      Height          =   375
      Left            =   480
      TabIndex        =   2
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4920
      TabIndex        =   1
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "IMEI:"
      Height          =   195
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   375
   End
End
Attribute VB_Name = "FR_MODEM_rRetornarImei"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_Limpar_Click()
EB_IMEI.Text = ""

End Sub

Private Sub BT_ObterIMEI_Click()
Dim iRetorno As Integer
Dim sIMEI As String

sIMEI = Space(25)

iRetorno = rRetornarImei_MODEM_DarumaFramework(sIMEI)
If (iRetorno = 1) Then
    EB_IMEI.Text = sIMEI
  Else
    
    MsgBox "Erro ao tentar obter o imei!", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":     EB_IMEI.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":     EB_IMEI.Text = "[-2] - Modem retornou erro"
      Case "-1":     EB_IMEI.Text = "[-1] - Erro de comunicação serial"
    End Select
End If
End Sub
