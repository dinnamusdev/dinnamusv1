VERSION 5.00
Begin VB.Form frmProgramaHorarioVerao 
   Caption         =   "Programa horário de verão"
   ClientHeight    =   2955
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4935
   LinkTopic       =   "Form1"
   ScaleHeight     =   2955
   ScaleWidth      =   4935
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton btnProgramaHorarioVerao 
      Caption         =   "Desativar "
      Height          =   375
      Left            =   1800
      TabIndex        =   7
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton btnCapturar 
      Caption         =   "Capturar"
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Top             =   2280
      Width           =   1335
   End
   Begin VB.TextBox edtHora 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   720
      TabIndex        =   3
      Top             =   720
      Width           =   1335
   End
   Begin VB.TextBox edtData 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   720
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lblHorarioVerao 
      Height          =   255
      Left            =   1800
      TabIndex        =   5
      Top             =   1440
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Horário de verão:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Hora:"
      Height          =   195
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   390
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Data:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   390
   End
End
Attribute VB_Name = "frmProgramaHorarioVerao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturar_Click()
    Dim iRetorno As Integer
    Dim strHora As String
    Dim strData As String
    Dim bHorarioVerao As Boolean
    
    iRetorno = Elgin.VerificaFlagsFiscais(False, False, bHorarioVerao, False, False, False)
    
    If (bHorarioVerao) Then
        lblHorarioVerao.Caption = "Ativado"
        btnProgramaHorarioVerao.Caption = "Desativar"
    Else
        lblHorarioVerao.Caption = "Desativado"
        btnProgramaHorarioVerao.Caption = "Ativar"
    End If
        
    
    'iRetorno = Elgin.CapturaDataHoraAtual(strData, strHora)
    
    edtData.Text = strData
    edtHora.Text = strHora
    
    TrataRetorno (iRetorno)
    
    
End Sub

Private Sub btnProgramaHorarioVerao_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.ProgramaHorarioVerao()
    
    If (TrataRetorno(iRetorno)) Then
        btnCapturar_Click
    End If
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
