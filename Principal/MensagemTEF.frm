VERSION 5.00
Begin VB.Form MensagemTEF 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Automação DinnamuS"
   ClientHeight    =   2625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6285
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "MensagemTEF.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   6285
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.TextBox VIP 
      Height          =   285
      Left            =   75
      TabIndex        =   4
      Top             =   1665
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5445
      TabIndex        =   3
      Top             =   2100
      Width           =   825
   End
   Begin VB.Timer Timer1 
      Left            =   4365
      Top             =   1170
   End
   Begin VB.TextBox duracao 
      Height          =   285
      Left            =   135
      TabIndex        =   2
      Top             =   1275
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox foco 
      BackColor       =   &H00000000&
      Height          =   225
      Left            =   -90
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   2400
      Width           =   6435
   End
   Begin VB.Label TITULO 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   120
      TabIndex        =   1
      Top             =   45
      Width           =   6045
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   180
      Left            =   -30
      Top             =   2445
      Width           =   6360
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   345
      Left            =   -30
      Top             =   0
      Width           =   6360
   End
   Begin VB.Image Image1 
      Height          =   570
      Left            =   195
      Picture         =   "MensagemTEF.frx":1E5A
      Stretch         =   -1  'True
      Top             =   600
      Width           =   600
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00808080&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00808080&
      Height          =   570
      Left            =   135
      Top             =   555
      Width           =   615
   End
   Begin VB.Label mensagem 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1665
      Left            =   975
      TabIndex        =   0
      Top             =   420
      Width           =   5130
   End
End
Attribute VB_Name = "MensagemTEF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cTempoInicial

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub duracao_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode <> 0 Then
       Unload Me
    End If
End Sub

Private Sub duracao_LostFocus()
        duracao.SetFocus
End Sub

Private Sub Form_Activate()
        If VIP = "S" Then
           Command1.Visible = False
           foco.SetFocus
        Else
           Command1.Visible = True
           Command1.SetFocus
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then Unload Me
End Sub

Private Sub Form_Load()
        cTempoInicial = Time
        Timer1.Interval = 1000
        Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
        nTempoParado = DateDiff("S", cTempoInicial, Time)
        If nTempoParado >= Val(duracao) Then
            Unload Me
        End If
End Sub
