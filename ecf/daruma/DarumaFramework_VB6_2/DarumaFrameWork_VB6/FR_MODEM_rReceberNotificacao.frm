VERSION 5.00
Begin VB.Form FR_MODEM_rReceberNotificacao 
   Caption         =   "Método rReceberNotificacao_MODEM_DarumaFramework"
   ClientHeight    =   2925
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   ScaleHeight     =   2925
   ScaleWidth      =   6525
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_Operadora 
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   360
      Width           =   3255
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   5400
      TabIndex        =   5
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5400
      TabIndex        =   4
      Top             =   2280
      Width           =   975
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   5400
      TabIndex        =   3
      Top             =   600
      Width           =   975
   End
   Begin VB.TextBox TB_Notificacao 
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   3255
   End
   Begin VB.Label Label2 
      Caption         =   "Notificação recebida:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "Digite o número da operadora para solicitação de Notificação:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4815
   End
End
Attribute VB_Name = "FR_MODEM_rReceberNotificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim iRetorno As Integer
Dim sNumeroOperadora As String
Dim sRetorno As String

sNumeroOperadora = TB_Operadora.Text
sRetorno = Space(250)
iRetorno = rReceberNotificacao_MODEM_DarumaFramework(sNumeroOperadora, sRetorno)
If iRetorno = 1 Then
    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    TB_Notificacao.Text = sRetorno
  Else
      Select Case (iRetorno)
      Case "-3":     MsgBox "[-3] - Modem retornou caractere(s) inválido(s)", vbInformation, "Daruma DLL Framework"
      Case "-2":     MsgBox "[-2] - Modem retornou erro", vbInformation, "Daruma DLL Framework"
      Case "-1":     MsgBox "[-1] - Erro de comunicação serial", vbInformation, "Daruma DLL Framework"
      Case "0":      MsgBox "[0] - Não tem mensagem para ser lida", vbInformation, "Daruma DLL Framework"
    End Select
End If

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Limpar_Click()
TB_Notificacao.Text = ""
TB_Operadora.Text = ""
End Sub
