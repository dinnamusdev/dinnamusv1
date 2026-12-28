VERSION 5.00
Begin VB.Form FR_DUAL_menuTestes_LoopingStatusDocumento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Verificação de Looping de Status de Documento           Daruma DDC"
   ClientHeight    =   2295
   ClientLeft      =   7080
   ClientTop       =   2325
   ClientWidth     =   7305
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   7305
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer TM_StatusDoc 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   240
      Top             =   1800
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   5640
      TabIndex        =   4
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton BT_Stop 
      Caption         =   "Stop"
      Height          =   375
      Left            =   5640
      TabIndex        =   3
      Top             =   960
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Start"
      Height          =   375
      Left            =   5640
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.TextBox TB_StatusDoc 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   4935
   End
   Begin VB.Label LB_StatusDoc 
      AutoSize        =   -1  'True
      Caption         =   "Status do Documento na Impressora:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   2625
   End
End
Attribute VB_Name = "FR_DUAL_menuTestes_LoopingStatusDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

TM_StatusDoc.Enabled = True

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Stop_Click()

TM_StatusDoc.Enabled = False
TB_StatusDoc.Text = ""

End Sub

Private Sub TM_StatusDoc_Timer()

Dim iRetorno As Integer

iRetorno = rStatusDocumento_DUAL_DarumaFramework()
  If (iRetorno = 1) Then
  Select Case (iRetorno)
  
Case "0":     TB_StatusDoc.Text = "[0] - Documento não posicionado, favor verificar"
Case "1":     TB_StatusDoc.Text = "[1] - Documento posicionado"
Case "-27":     TB_StatusDoc.Text = "[-27] - Erro generico"

End Select
    
    Else
    TB_StatusDoc.Text = "Retorno não esperado"
    End If


End Sub
