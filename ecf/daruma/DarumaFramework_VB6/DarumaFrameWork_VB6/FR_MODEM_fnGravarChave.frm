VERSION 5.00
Begin VB.Form FR_MODEM_fnGravarChave 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método para Gravar Chave"
   ClientHeight    =   2685
   ClientLeft      =   7875
   ClientTop       =   4515
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2685
   ScaleWidth      =   5250
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3720
      TabIndex        =   7
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3720
      TabIndex        =   6
      Top             =   1440
      Width           =   1215
   End
   Begin VB.TextBox EB_NomeChave 
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Top             =   2280
      Width           =   2775
   End
   Begin VB.TextBox EB_ValorDefault 
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   2775
   End
   Begin VB.TextBox EB_ParametrosChaveModem 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   4815
   End
   Begin VB.Label LB_NomeChave 
      AutoSize        =   -1  'True
      Caption         =   "Nome da Chave a ser Gravada:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   2250
   End
   Begin VB.Label LB_ValorDefault 
      AutoSize        =   -1  'True
      Caption         =   "Valor Padrao a ser sinalizado na Chave:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   2820
   End
   Begin VB.Label LB_Parametors 
      AutoSize        =   -1  'True
      Caption         =   "Parametros a ser Inseridos:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1905
   End
End
Attribute VB_Name = "FR_MODEM_fnGravarChave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

Dim iRetorno As Integer
Dim sParametro As String
Dim sValorDefault As String
Dim sNomeChave As String


sParametro = EB_ParametrosChaveModem.Text
sValorDefault = EB_ValorDefault.Text
sNomeChave = EB_NomeChave.Text

iRetorno = fnGravarChave_MODEM_DarumaFramework(sParametro, sValorDefault, sNomeChave)
If (iRetorno = 1) Then

    MsgBox "Chave registrada com sucesso!", vbInformation, "Daruma DLL Framework"
   
  Else

    MsgBox "Erro ao registrar a chave.", vbInformation, "Daruma DLL Framework"
   
End If

End Sub
