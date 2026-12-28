VERSION 5.00
Begin VB.Form frmUpdateCFG 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuracoes"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   6675
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frameConexao 
      Caption         =   "Conexão ao Servidor"
      Height          =   2745
      Left            =   105
      TabIndex        =   0
      Top             =   75
      Width           =   6495
      Begin VB.Frame Frame1 
         Height          =   165
         Left            =   30
         TabIndex        =   10
         Top             =   1440
         Width           =   6435
      End
      Begin VB.CommandButton cmdSalvarCFG 
         Caption         =   "&GRAVAR CONFIGURAÇÃO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   1920
         Picture         =   "frmUpdateCFG.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1680
         Width           =   2490
      End
      Begin VB.TextBox txtBanco 
         Height          =   330
         Left            =   3960
         TabIndex        =   8
         Top             =   1035
         Width           =   1590
      End
      Begin VB.TextBox txtSenha 
         Height          =   330
         IMEMode         =   3  'DISABLE
         Left            =   1140
         PasswordChar    =   "@"
         TabIndex        =   6
         Top             =   975
         Width           =   1590
      End
      Begin VB.TextBox txtUsuario 
         Height          =   330
         Left            =   3945
         TabIndex        =   4
         Top             =   375
         Width           =   1590
      End
      Begin VB.TextBox txtServidor 
         Height          =   330
         Left            =   1140
         TabIndex        =   2
         Top             =   345
         Width           =   1590
      End
      Begin VB.Label Label4 
         Caption         =   "Banco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2970
         TabIndex        =   7
         Top             =   1065
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Senha"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   165
         TabIndex        =   5
         Top             =   1005
         Width           =   855
      End
      Begin VB.Label Label2 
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
         Height          =   225
         Left            =   2970
         TabIndex        =   3
         Top             =   405
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Servidor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   150
         TabIndex        =   1
         Top             =   375
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmUpdateCFG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bFormaActive As Boolean
Public OK As Boolean
Public CarregarConfig As Boolean
Private Sub Text1_Change()

End Sub

Private Sub cmdSalvarCFG_Click()
frmUpdateCFG.OK = True
Me.Hide

End Sub
 
Private Sub Form_Activate()
OK = False
If Not bFormaActive Then
    bFormaActive = True
    If CarregarConfig Then
       If Not CarregarConfiguracao() Then
           MsgBox "Não foi possivel carregar as config do servidor", vbExclamation
           Unload Me
       End If
    End If
End If
End Sub

Private Function CarregarConfiguracao() As Boolean
On Error GoTo sldkslk
    'Dim Servidor As String, Usuario As String, Senha As String, Banco As String
    
    CFG_Servidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
    CFG_Usuario = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Login"))
    CFG_Senha = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Senha"))
    CFG_Banco = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Banco"))
    
    txtServidor = CFG_Servidor
    txtBanco = CFG_Banco
    txtUsuario = CFG_Usuario
    txtSenha = CFG_Senha
    
    CarregarConfiguracao = True
    
Exit Function
sldkslk:
MsgBox Err.Description

End Function

