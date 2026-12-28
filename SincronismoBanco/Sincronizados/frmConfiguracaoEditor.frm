VERSION 5.00
Begin VB.Form frmConfiguracaoEditor 
   Caption         =   "Parâmetros de Configuração - Editor"
   ClientHeight    =   3435
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   ScaleHeight     =   3435
   ScaleWidth      =   5880
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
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
      Height          =   3180
      Left            =   60
      TabIndex        =   0
      Top             =   75
      Width           =   5730
      Begin VB.TextBox txtBanco 
         Appearance      =   0  'Flat
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   240
         TabIndex        =   4
         Text            =   "Sincronismo_Editor"
         Top             =   1140
         Width           =   5295
      End
      Begin VB.CommandButton cmdBuscarDiretorio 
         Caption         =   "..."
         CausesValidation=   0   'False
         Height          =   315
         Left            =   5115
         TabIndex        =   6
         Top             =   1800
         Width           =   435
      End
      Begin VB.TextBox txtDirBase 
         Appearance      =   0  'Flat
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   240
         TabIndex        =   5
         Top             =   1800
         Width           =   4860
      End
      Begin VB.Frame Frame2 
         Height          =   60
         Left            =   15
         TabIndex        =   12
         Top             =   2295
         Width           =   5700
      End
      Begin VB.CommandButton cmdGravar 
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1575
         TabIndex        =   8
         Top             =   2490
         Width           =   1110
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3195
         TabIndex        =   9
         Top             =   2490
         Width           =   1110
      End
      Begin VB.TextBox txtSenha 
         Appearance      =   0  'Flat
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   4005
         PasswordChar    =   "@"
         TabIndex        =   3
         Top             =   555
         Width           =   1575
      End
      Begin VB.TextBox txtUsuario 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2325
         TabIndex        =   2
         Top             =   570
         Width           =   1575
      End
      Begin VB.TextBox txtHost 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   270
         TabIndex        =   1
         Top             =   555
         Width           =   1995
      End
      Begin VB.Label Banco 
         Caption         =   "Nome do Repositório"
         Height          =   255
         Left            =   285
         TabIndex        =   14
         Top             =   915
         Width           =   525
      End
      Begin VB.Label Label2 
         Caption         =   "Diretorio Bancos Locais"
         Height          =   255
         Left            =   255
         TabIndex        =   13
         Top             =   1560
         Width           =   2355
      End
      Begin VB.Label lbll11 
         Caption         =   "Senha"
         Height          =   255
         Left            =   4020
         TabIndex        =   11
         Top             =   330
         Width           =   525
      End
      Begin VB.Label Label3 
         Caption         =   "Usuário"
         Height          =   240
         Left            =   2340
         TabIndex        =   10
         Top             =   330
         Width           =   630
      End
      Begin VB.Label Label1 
         Caption         =   "Host"
         Height          =   255
         Left            =   285
         TabIndex        =   7
         Top             =   360
         Width           =   525
      End
   End
End
Attribute VB_Name = "frmConfiguracaoEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Label4_Click()

End Sub

Private Sub cmdBuscarDiretorio_Click()
On Error Resume Next

txtDirBase = BuscaDiretorioCPU(Me.hwnd, "Informe o pasta base para os arquivos de dados")


End Sub

Private Sub cmdFechar_Click()
        Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo KDJDDSAJH

If Not ValidarDados() Then
   MsgBox "Os parametros informados estão incompletos", vbExclamation
Else
   Dim sServidorDeAssinantes As New ServidorSQL
   With sServidorDeAssinantes
        .Host = txtHost
        .Banco = txtBanco
        .Usuario = txtUsuario
        .Senha = txtSenha
   End With
   If Editor_Configurar(sServidorDeAssinantes, txtDirBase) Then
      MsgBox "Editor configurado com sucesso !!!", vbInformation
      Unload Me
   Else
      MsgBox "Não foi possível configurar o Editor", vbExclamation
   End If
End If

Exit Sub
KDJDDSAJH:
MsgBox Err.Description
End Sub
Function ValidarDados() As Boolean
On Error GoTo asjdhasj


If Len(Trim(txtHost)) = 0 Or Len(Trim(txtUsuario)) = 0 Or Len(Trim(txtSenha)) = 0 Or Len(Trim(txtDirBase)) = 0 Then Exit Function

ValidarDados = True

Exit Function
asjdhasj:
MsgBox Err.Description
End Function

Private Sub Form_Activate()
On Error GoTo kjsdkjsk

    txtDirBase = CurDir
    txtUsuario.SetFocus
    
Exit Sub
kjsdkjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Load()
       txtHost = cGetComputerName()
       
End Sub

