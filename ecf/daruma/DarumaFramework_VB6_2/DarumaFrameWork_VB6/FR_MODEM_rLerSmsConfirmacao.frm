VERSION 5.00
Begin VB.Form FR_MODEM_rLerSmsConfirmacao 
   Caption         =   "Método rLerSmsConfirmacao_MODEM_Daruma"
   ClientHeight    =   2925
   ClientLeft      =   2115
   ClientTop       =   3960
   ClientWidth     =   5790
   LinkTopic       =   "Form1"
   ScaleHeight     =   2925
   ScaleWidth      =   5790
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Top             =   240
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4680
      TabIndex        =   5
      Top             =   2400
      Width           =   975
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   4680
      TabIndex        =   4
      Top             =   720
      Width           =   975
   End
   Begin VB.TextBox TB_Confirmacao 
      Height          =   1455
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   3255
   End
   Begin VB.TextBox TB_Indice 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   3255
   End
   Begin VB.Label Label2 
      Caption         =   "Mensagem de Confirmação recebida:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1080
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "Informe o índice da mensagem:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   2655
   End
End
Attribute VB_Name = "FR_MODEM_rLerSmsConfirmacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim iRetorno As Integer
Dim iCodigoSms As Integer
Dim sSmsConfimacao As String
sSmsConfimacao = Space(180)

iCodigoSms = Conversion.CInt(TB_indice.Text)
iRetorno = rLerSmsConfirmacao_MODEM_DarumaFramework(iCodigoSms, sSmsConfimacao)
If iRetorno = 1 Then
    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    TB_Confirmacao.Text = sSmsConfimacao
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
TB_indice.Text = ""
TB_Confirmacao.Text = ""
End Sub
