VERSION 5.00
Begin VB.Form FR_MODEM_rNivelSinalRecebido 
   Caption         =   "Método rNivelSinalRecebido_MODEM_DarumaFramework"
   ClientHeight    =   2190
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7125
   LinkTopic       =   "Form1"
   ScaleHeight     =   2190
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox EB_RespostaModem 
      Height          =   375
      Left            =   4200
      TabIndex        =   8
      Top             =   600
      Width           =   2775
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5880
      TabIndex        =   7
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton BT_Verificar 
      Caption         =   "Verificar"
      Height          =   375
      Left            =   5880
      TabIndex        =   6
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "NIVEIS"
      Height          =   1815
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3855
      Begin VB.Label Label5 
         Caption         =   "99         ----->   not known or not detectable"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1320
         Width           =   3375
      End
      Begin VB.Label Label4 
         Caption         =   "31         ----->   -51 dBm or greater"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   2175
      End
      Begin VB.Label Label3 
         Caption         =   "2 .. 30   ----->   -109... -53 dBm"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label Label2 
         Caption         =   "1           ----->   -111 dBm"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   2415
      End
      Begin VB.Label Label1 
         Caption         =   "0           ----->   -113 dBm or less"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   2655
      End
   End
   Begin VB.Label Label6 
      Caption         =   "Retorno do Modem:"
      Height          =   375
      Left            =   4200
      TabIndex        =   9
      Top             =   360
      Width           =   1935
   End
End
Attribute VB_Name = "FR_MODEM_rNivelSinalRecebido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()

Unload Me

End Sub

Private Sub BT_Verificar_Click()
Dim iRetorno As Integer


iRetorno = rNivelSinalRecebido_MODEM_DarumaFramework()
If (iRetorno >= 0) Then
    EB_RespostaMODEM.Text = iRetorno
  Else
    MsgBox "Erro ao Verificar o sinal!", vbInformation, "Daruma DLL Framework"
    Select Case (iRetorno)
      Case "-3":     TB_Status.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
      Case "-2":     TB_Status.Text = "[-2] - Modem retornou erro"
      Case "-1":     TB_Status.Text = "[-1] - Erro de comunicação serial"
    End Select
End If
End Sub
