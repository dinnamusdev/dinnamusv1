VERSION 5.00
Begin VB.Form FR_MODEM_rRetornarOperadora 
   Caption         =   "Método rRetornarOperadora_MODEM_Darumaframework"
   ClientHeight    =   1725
   ClientLeft      =   -23160
   ClientTop       =   -2280
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   6525
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   1080
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5280
      TabIndex        =   2
      Top             =   1080
      Width           =   975
   End
   Begin VB.CommandButton BT_RetornarOperadora 
      Caption         =   "Operadora"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   1080
      Width           =   975
   End
   Begin VB.TextBox EB_Operadora 
      Height          =   375
      Left            =   360
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   600
      Width           =   6015
   End
   Begin VB.Label LB_RespostaModem 
      AutoSize        =   -1  'True
      Caption         =   "Operadora:"
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   360
      Width           =   795
   End
End
Attribute VB_Name = "FR_MODEM_rRetornarOperadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_Limpar_Click()
EB_Operadora.Text = ""
End Sub

Private Sub BT_RetornarOperadora_Click()

Dim iRetorno As Integer
Dim sOperadora As String

sOperadora = Space(15)

iRetorno = rRetornarOperadora_MODEM_DarumaFramework(sOperadora)
If (iRetorno = 1) Then
    EB_Operadora.Text = sOperadora
  Else
    
    MsgBox "Erro ao tentar obter o Operadora!", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":     EB_Operadora.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":     EB_Operadora.Text = "[-2] - Modem retornou erro"
      Case "-1":     EB_Operadora.Text = "[-1] - Erro de comunicação serial"
    End Select
End If

End Sub
