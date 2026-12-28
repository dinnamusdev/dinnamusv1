VERSION 5.00
Begin VB.Form frmTrocarSenha 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Trocar Senha"
   ClientHeight    =   3000
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4815
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   4815
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Trocar Senha Expirada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2745
      Left            =   90
      TabIndex        =   4
      Top             =   75
      Width           =   4635
      Begin VB.CommandButton cmdAlterarSenha 
         Caption         =   "&Alterar Senha"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   2850
         TabIndex        =   3
         Top             =   1935
         Width           =   1635
      End
      Begin VB.TextBox Text1 
         Height          =   345
         IMEMode         =   3  'DISABLE
         Left            =   1185
         PasswordChar    =   "#"
         TabIndex        =   2
         Top             =   2085
         Width           =   1125
      End
      Begin VB.TextBox txtNovaSenha 
         Height          =   345
         IMEMode         =   3  'DISABLE
         Left            =   1185
         PasswordChar    =   "#"
         TabIndex        =   1
         Top             =   1590
         Width           =   1125
      End
      Begin VB.TextBox txtSenhaAtual 
         Height          =   345
         IMEMode         =   3  'DISABLE
         Left            =   1185
         PasswordChar    =   "#"
         TabIndex        =   0
         Top             =   1095
         Width           =   1125
      End
      Begin VB.Label Label4 
         Caption         =   "Repita Senha"
         Height          =   240
         Left            =   105
         TabIndex        =   9
         Top             =   2145
         Width           =   1035
      End
      Begin VB.Label Label3 
         Caption         =   "Nova Senha"
         Height          =   180
         Left            =   135
         TabIndex        =   8
         Top             =   1650
         Width           =   1035
      End
      Begin VB.Label Label2 
         Caption         =   "Senha Atual"
         Height          =   180
         Left            =   120
         TabIndex        =   7
         Top             =   1155
         Width           =   1035
      End
      Begin VB.Label Label1 
         Caption         =   "Usuário"
         Height          =   180
         Left            =   105
         TabIndex        =   6
         Top             =   270
         Width           =   675
      End
      Begin VB.Label lblUsuario 
         BorderStyle     =   1  'Fixed Single
         Height          =   330
         Left            =   75
         TabIndex        =   5
         Top             =   570
         Width           =   4485
      End
   End
End
Attribute VB_Name = "frmTrocarSenha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoUsuario As Integer

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

