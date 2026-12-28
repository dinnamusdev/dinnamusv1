VERSION 5.00
Begin VB.Form FR_MODEM_rReceberTodosSms 
   Caption         =   "Método rReceberTodosSms_MODEM_DarumaFramework"
   ClientHeight    =   6615
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6495
   LinkTopic       =   "Form1"
   ScaleHeight     =   6615
   ScaleWidth      =   6495
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox EB_Status 
      Height          =   375
      Left            =   360
      TabIndex        =   16
      Top             =   5040
      Width           =   3735
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4920
      TabIndex        =   14
      Top             =   5880
      Width           =   1215
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   4920
      TabIndex        =   7
      Top             =   4440
      Width           =   1215
   End
   Begin VB.TextBox EB_Mensagem 
      Enabled         =   0   'False
      Height          =   1215
      Left            =   360
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   3360
      Width           =   3735
   End
   Begin VB.TextBox EB_Hora 
      Enabled         =   0   'False
      Height          =   375
      Left            =   360
      TabIndex        =   5
      Top             =   2520
      Width           =   3735
   End
   Begin VB.TextBox EB_Data 
      Enabled         =   0   'False
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1800
      Width           =   3735
   End
   Begin VB.TextBox EB_TelefoneOrigem 
      Enabled         =   0   'False
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   1080
      Width           =   3735
   End
   Begin VB.TextBox EB_IndiceSMS 
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   360
      Width           =   3735
   End
   Begin VB.CommandButton BT_LER 
      Caption         =   "Ler"
      Height          =   375
      Left            =   4920
      TabIndex        =   1
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox EB_RespostaMODEM 
      Enabled         =   0   'False
      Height          =   375
      Left            =   360
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   5880
      Width           =   3735
   End
   Begin VB.Label Label6 
      Caption         =   "Status:"
      Height          =   255
      Left            =   360
      TabIndex        =   15
      Top             =   4800
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Mensagem:"
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   3120
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   360
      TabIndex        =   12
      Top             =   2280
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Data:"
      Height          =   255
      Left            =   360
      TabIndex        =   11
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Telefone de Origem:"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Índice do SMS:"
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Quantidade de Mensagens no modem (Retorno do método):"
      Height          =   195
      Left            =   360
      TabIndex        =   8
      Top             =   5640
      Width           =   4245
   End
End
Attribute VB_Name = "FR_MODEM_rReceberTodosSms"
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
Dim sStatus As String

sIndiceSMS = EB_IndiceSMS.Text
sNumFone = Space(15)
sData = Space(10)
sHora = Space(10)
sMsg = Space(500)
sStatus = Space(10)

iRetorno = rReceberTodosSms_MODEM_DarumaFramework(sIndiceSMS, sNumFone, sData, sHora, sStatus, sMsg)
If (iRetorno > 0) Then
    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    EB_TelefoneOrigem.Text = sNumFone
    EB_Data.Text = sData
    EB_Hora.Text = sHora
    EB_Mensagem.Text = sMsg
    EB_RespostaMODEM.Text = iRetorno
    EB_Status.Text = sStatus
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
EB_Status.Text = ""
End Sub
