VERSION 5.00
Begin VB.Form caixalivre 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Form3"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   StartUpPosition =   3  'Windows Default
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.Timer tmHora 
      Interval        =   1000
      Left            =   120
      Top             =   6840
   End
   Begin VB.Label lbInf 
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   8640
      Width           =   9615
   End
   Begin VB.Image Image2 
      Height          =   2430
      Left            =   270
      Picture         =   "caixalivre.frx":0000
      Stretch         =   -1  'True
      Top             =   3810
      Width           =   11490
   End
   Begin VB.Image Image1 
      Height          =   2100
      Left            =   2760
      Picture         =   "caixalivre.frx":7A2C
      Stretch         =   -1  'True
      Top             =   1125
      Width           =   6705
   End
   Begin VB.Label LOJA 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   585
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12045
   End
   Begin VB.Image Logo_Fundo 
      Height          =   2100
      Left            =   9990
      Picture         =   "caixalivre.frx":F55C
      Stretch         =   -1  'True
      Top             =   6915
      Width           =   1995
   End
   Begin VB.Image imgTarja 
      Height          =   705
      Left            =   0
      Picture         =   "caixalivre.frx":27E45
      Stretch         =   -1  'True
      Top             =   0
      Width           =   11970
   End
End
Attribute VB_Name = "caixalivre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vOperador As String

Private Sub modela_tela()

imgTarja.Left = 0
imgTarja.Width = Me.Width
LOJA.Left = 0
LOJA.Width = imgTarja.Width

Image1.Left = (Me.Width / 2) - (Image1.Width / 2)
Image2.Left = (Me.Width / 2) - (Image2.Width / 2)
Image2.Top = Me.Height / 2 - 400
Image1.Top = Image2.Top - Image1.Height - 1000

Logo_Fundo.Top = Me.Height - Logo_Fundo.Height - 100
Logo_Fundo.Left = Me.Width - Logo_Fundo.Width

lbInf.Left = 0
lbInf.Top = Me.Height - lbInf.Height - 100

End Sub

Private Sub Form_Activate()
modela_tela
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
Me.Visible = False
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
Me.Visible = False
End Sub

Private Sub Form_Load()
On Error GoTo HKJDKSJ
        LOJA = Form1.lojaAtual.Recordset!nome
Exit Sub
HKJDKSJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub tmHora_Timer()
    lbInf = "Operador: " & vOperador & "     Dia: " & Date & "  Hora: " & Time
End Sub
