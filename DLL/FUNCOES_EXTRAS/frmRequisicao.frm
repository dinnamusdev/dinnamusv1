VERSION 5.00
Begin VB.Form frmRequisicao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Requisição"
   ClientHeight    =   3510
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4200
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3510
   ScaleWidth      =   4200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1560
      TabIndex        =   5
      Top             =   2865
      Width           =   960
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados da requisição"
      Height          =   2550
      Left            =   105
      TabIndex        =   0
      Top             =   105
      Width           =   4005
      Begin VB.TextBox txtOBS 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1290
         Left            =   135
         MaxLength       =   200
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   1065
         Width           =   3690
      End
      Begin VB.TextBox txtQt 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1110
         TabIndex        =   2
         Top             =   345
         Width           =   840
      End
      Begin VB.Label Label2 
         Caption         =   "OBS"
         Height          =   225
         Left            =   150
         TabIndex        =   3
         Top             =   810
         Width           =   1005
      End
      Begin VB.Label Label1 
         Caption         =   "Quantidade"
         Height          =   225
         Left            =   120
         TabIndex        =   1
         Top             =   435
         Width           =   1005
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   675
      Left            =   90
      TabIndex        =   6
      Top             =   2745
      Width           =   4020
   End
End
Attribute VB_Name = "frmRequisicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo kdjskdjsk
   
    If IsNumeric(txtQt.Text) Then
      
       frmConsultaEstoque.Reqqt = txtQt
       frmConsultaEstoque.ReqOBS = txtOBS
       Unload Me
    Else
       MsgBox "Informe uma quantidade válida"
    
    End If
Exit Sub
kdjskdjsk:
MsgBox Err.Description, , "Command1_click"

End Sub

Private Sub Form_Activate()
    
    txtOBS = ""
    txtQt = "1"
    
    txtQt.SelStart = 0
    txtQt.SelLength = Len(txtQt)
    txtQt.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{tab}"
    ElseIf KeyAscii = 27 Then
            KeyAscii = 0
       frmConsultaEstoque.Reqqt = ""
      Unload Me
    End If
End Sub

