VERSION 5.00
Begin VB.Form Form3 
   BackColor       =   &H8000000A&
   BorderStyle     =   0  'None
   Caption         =   "Form3"
   ClientHeight    =   3750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6450
   DrawMode        =   11  'Not Xor Pen
   LinkTopic       =   "Form3"
   ScaleHeight     =   3750
   ScaleWidth      =   6450
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\SAE\sae.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   1845
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "usuario"
      Top             =   1365
      Width           =   2310
   End
   Begin VB.TextBox senha 
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   2670
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   930
      Width           =   1365
   End
   Begin VB.TextBox Text2 
      Height          =   345
      Left            =   3570
      TabIndex        =   2
      Top             =   435
      Width           =   1935
   End
   Begin VB.TextBox sigla 
      Height          =   345
      Left            =   2670
      TabIndex        =   1
      Top             =   435
      Width           =   870
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Senha "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1710
      TabIndex        =   3
      Top             =   990
      Width           =   870
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1710
      TabIndex        =   0
      Top             =   495
      Width           =   870
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
            'Public nContadorAcesso As Integer
End Sub

Private Sub senha_GotFocus()
            nContadorAcesso = 0
End Sub

Private Sub senha_LostFocus()
            With DATA1.Recordset
                 .FindFirst ("sigla='" & sigla & "' and senha='" & senha & "'")
                 If .NoMatch Then
                    MsgBox "Senha de acesso não cadastrada", vbExclamation, "Acesso ao sistema"
                    nContadorAcesso = nContador + 1
                    If nContadorAcesso > 3 Then
                       MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
                       End
                    End If
                    senha.SetFocus
                 Else
                    Form1.Show 1
                 End If
            End With
End Sub

Private Sub sigla_LostFocus()
            With DATA1.Recordset
                 .FindFirst ("sigla='" & sigla & "'")
                 If .NoMatch And Len(Trim(sigla)) > 0 Then
                    MsgBox "Usuário não cadastrado", vbExclamation, "Acesso ao Sistema"
                    nContadorAcesso = nContadorAcesso + 1
                    If nContadorAcesso > 3 Then
                       MsgBox "O seu acesso ao sistema foi negado", vbCritical, "Acesso ao Sistema"
                       End
                    End If
                    sigla.SetFocus
                 Else
                    Text2 = !nome
                    senha.SetFocus
                 End If
                 
            End With
            
End Sub
