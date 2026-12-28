VERSION 5.00
Begin VB.Form frmIniciarAssinante 
   Caption         =   "Iniciar Assinante"
   ClientHeight    =   3945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6390
   LinkTopic       =   "Form1"
   ScaleHeight     =   3945
   ScaleWidth      =   6390
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4425
      TabIndex        =   12
      Top             =   2940
      Width           =   1545
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   270
      TabIndex        =   10
      Top             =   2970
      Width           =   1545
   End
   Begin VB.Frame framAssinante 
      Caption         =   "Assinante"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2760
      Left            =   30
      TabIndex        =   0
      Top             =   15
      Width           =   6300
      Begin VB.Frame frameServidor 
         Caption         =   "Configuração do Servidor"
         Height          =   1815
         Left            =   3195
         TabIndex        =   13
         Top             =   825
         Width           =   2925
         Begin VB.TextBox txtSenha 
            Appearance      =   0  'Flat
            Height          =   300
            IMEMode         =   3  'DISABLE
            Left            =   765
            PasswordChar    =   "@"
            TabIndex        =   7
            Top             =   1455
            Width           =   2100
         End
         Begin VB.TextBox txtUsuario 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   765
            TabIndex        =   6
            Top             =   1080
            Width           =   2100
         End
         Begin VB.TextBox txtBanco 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   765
            TabIndex        =   5
            Top             =   690
            Width           =   2100
         End
         Begin VB.TextBox txtHost 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   765
            TabIndex        =   4
            Top             =   300
            Width           =   2100
         End
         Begin VB.Label Label6 
            Caption         =   "Senha"
            Height          =   270
            Left            =   120
            TabIndex        =   17
            Top             =   1470
            Width           =   690
         End
         Begin VB.Label Label5 
            Caption         =   "Usuário"
            Height          =   270
            Left            =   120
            TabIndex        =   16
            Top             =   1110
            Width           =   690
         End
         Begin VB.Label Label4 
            Caption         =   "Banco"
            Height          =   270
            Left            =   120
            TabIndex        =   15
            Top             =   720
            Width           =   690
         End
         Begin VB.Label Label3 
            Caption         =   "Host"
            Height          =   270
            Left            =   120
            TabIndex        =   14
            Top             =   330
            Width           =   690
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Tipo de Assinatura"
         Height          =   750
         Left            =   855
         TabIndex        =   9
         Top             =   825
         Width           =   2295
         Begin VB.OptionButton Option1 
            Caption         =   "OffLine"
            Height          =   195
            Left            =   1275
            TabIndex        =   3
            Top             =   330
            Width           =   960
         End
         Begin VB.OptionButton opOnline 
            Caption         =   "OnLine"
            Height          =   195
            Left            =   180
            TabIndex        =   2
            Top             =   330
            Value           =   -1  'True
            Width           =   1335
         End
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   870
         TabIndex        =   1
         Top             =   450
         Width           =   5280
      End
      Begin VB.Label Label1 
         Caption         =   "Nome"
         Height          =   270
         Left            =   240
         TabIndex        =   8
         Top             =   495
         Width           =   690
      End
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   1005
      Left            =   45
      TabIndex        =   11
      Top             =   2790
      Width           =   6300
   End
End
Attribute VB_Name = "frmIniciarAssinante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo ksdjskj

If Len(Trim(txtNome)) > 0 Then
   Dim sServidorSQL As New ServidorSQL
   
   Dim cLocalGravacao As String
   Dim cPastaBanco As String
   cLocalGravacao = BuscaDiretorioCPU(Me.Hwnd, "Local da gravação do arquivo de Inicialização do Assinante")
   If Len(Trim(cLocalGravacao)) = 0 Then
      MsgBox "Não foi informado um local para a gravação do arquivo", vbExclamation
      Exit Sub
   End If
   If opOnline.Value Then
      If Len(Trim(txtHost)) = 0 Or Len(Trim(txtBanco)) = 0 Or Len(Trim(txtUsuario)) = 0 Or Len(Trim(txtSenha)) = 0 Then
         MsgBox "Pelo menos um parâmetro do servidor não foi informado.", vbInformation
         Exit Sub
      End If
      
      With sServidorSQL
           .Host = txtHost
           .Banco = txtBanco
           .Usuario = txtUsuario
           .Senha = txtSenha
      End With
      
   End If
   Dim nCodigoAssinanteRetorno  As Integer
   MensagemAoUsuario "Incluindo o assinante [" & txtNome & "]...Aguarde"
   If Assinante_IncluirAssinante(txtNome, IIf(opOnline.Value = True, 0, 1), sServidorSQL, cLocalGravacao, sServidorSQL_BaseProducao, cPastaBanco, nCodigoAssinanteRetorno) Then
      MsgBox "Assinante incluido com sucesso !!!", vbInformation
      MensagemAoUsuario "Assinante [" & txtNome & "] incluido com sucesso"
      txtNome = ""
      txtSenha = ""
      txtUsuario = ""
      opOnline.Value = True
      Assinante_AdicionarConexaoAssinante nCodigoAssinanteRetorno, sServidorSQL
      
   Else
      MsgBox "Não foi possível incluir o assinante. Verificar Log !!!", vbExclamation
      
   End If
End If

Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
    txtHost = cGetComputerName()
End Sub

Private Sub opOnline_Click()
        frameServidor.Visible = True
End Sub

Private Sub Option1_Click()
        frameServidor.Visible = False
End Sub

Private Sub txtNome_Change()
        txtBanco = Replace(txtNome, " ", "")
End Sub
