VERSION 5.00
Begin VB.Form FR_DUAL_menuTestes_LoopingStatus 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Verificação de Looping de Status                                 Daruma DDC"
   ClientHeight    =   1995
   ClientLeft      =   6870
   ClientTop       =   2730
   ClientWidth     =   7290
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1995
   ScaleWidth      =   7290
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5760
      TabIndex        =   4
      Top             =   1440
      Width           =   1455
   End
   Begin VB.CommandButton BT_Stop 
      Caption         =   "Stop"
      Height          =   375
      Left            =   5760
      TabIndex        =   3
      Top             =   840
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Start"
      Height          =   375
      Left            =   5760
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.Timer TM_Status 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   240
      Top             =   1440
   End
   Begin VB.TextBox TB_Status 
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Top             =   440
      Width           =   3735
   End
   Begin VB.Label LB_Status 
      AutoSize        =   -1  'True
      Caption         =   "Status Impressora:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   1305
   End
End
Attribute VB_Name = "FR_DUAL_menuTestes_LoopingStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

TM_Status.Enabled = True

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Stop_Click()

TM_Status.Enabled = False
TB_Status.Text = ""

End Sub

Private Sub TM_Status_Timer()

Dim iRetorno As Integer
    
  iRetorno = rStatusImpressora_DUAL_DarumaFramework()
  If (iRetorno = 1) Then
  
Select Case (iRetorno)
  
Case "0":     TB_Status.Text = "[0] - Impressora desligada"
Case "1":     TB_Status.Text = "[1] - Impressora OK"
Case "-27":     TB_Status.Text = "[-27] - Erro generico"
Case "-50":     TB_Status.Text = "[-50] - Impressora OFFLINE"
Case "-51":     TB_Status.Text = "[-51] - Impressora sem papel!"
Case "-52":     TB_Status.Text = "[-52] - Impressora inicializando"

End Select

    Else
    TB_Status.Text = "Retorno não esperado"
    End If
    
  
  
End Sub
