VERSION 5.00
Begin VB.Form FR_MODEM_rReceberSMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método rReceberSms_MODEM_DarumaFramework"
   ClientHeight    =   5460
   ClientLeft      =   7680
   ClientTop       =   3915
   ClientWidth     =   4950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   4950
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   3600
      TabIndex        =   14
      Top             =   1200
      Width           =   1215
   End
   Begin VB.TextBox EB_Mensagem 
      Enabled         =   0   'False
      Height          =   1215
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   12
      Top             =   3360
      Width           =   2655
   End
   Begin VB.TextBox EB_Hora 
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   2640
      Width           =   2655
   End
   Begin VB.TextBox EB_Data 
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   1920
      Width           =   2655
   End
   Begin VB.TextBox EB_TelefoneOrigem 
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   2655
   End
   Begin VB.TextBox EB_IndiceSMS 
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   480
      Width           =   2655
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton BT_LER 
      Caption         =   "Ler"
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox EB_RespostaMODEM 
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   4920
      Width           =   2655
   End
   Begin VB.Label Label5 
      Caption         =   "Mensagem:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   3120
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2400
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Data:"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Telefone de Origem:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Índice do SMS:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Quantidade de Mensagens no modem:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   4680
      Width           =   2745
   End
End
Attribute VB_Name = "FR_MODEM_rReceberSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_LER_Click()
Dim iRetorno As Integer
Dim sResposta As String
Dim sIndiceSMS As String
Dim sNumFone As String
Dim sData As String
Dim sHora As String
Dim sMsg As String

sIndiceSMS = Space(5)
sNumFone = Space(15)
sData = Space(10)
sHora = Space(10)
sMsg = Space(500)

iRetorno = rReceberSms_MODEM_DarumaFramework(sIndiceSMS, sNumFone, sData, sHora, sMsg)
If (iRetorno > 0) Then
    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    EB_IndiceSMS.Text = ""
    EB_TelefoneOrigem.Text = ""
    EB_Data.Text = ""
    EB_Hora.Text = ""
    EB_Mensagem.Text = ""
    EB_RespostaMODEM.Text = ""
    EB_IndiceSMS.Text = sIndiceSMS
    EB_TelefoneOrigem.Text = sNumFone
    EB_Data.Text = sData
    EB_Hora.Text = sHora
    EB_Mensagem.Text = sMsg
    EB_RespostaMODEM.Text = iRetorno
  Else
    MsgBox "Erro ao listar as mensagens.", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":     EB_RespostaMODEM.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":     EB_RespostaMODEM.Text = "[-2] - Modem retornou erro"
      Case "-1":     EB_RespostaMODEM.Text = "[-1] - Erro de comunicação serial"
      Case "0":      EB_RespostaMODEM.Text = "[0] - Não tem mensagem para ser lida"
    End Select

    End If
End Sub

Private Sub BT_Limpar_Click()
EB_IndiceSMS.Text = ""
EB_TelefoneOrigem.Text = ""
EB_Data.Text = ""
EB_Hora.Text = ""
EB_Mensagem.Text = ""
EB_RespostaMODEM.Text = ""

End Sub
