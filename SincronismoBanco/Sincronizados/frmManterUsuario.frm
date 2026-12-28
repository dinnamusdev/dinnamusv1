VERSION 5.00
Begin VB.Form frmManterOperadores 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Manutenção de Operadores"
   ClientHeight    =   4305
   ClientLeft      =   7335
   ClientTop       =   8355
   ClientWidth     =   6390
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4305
   ScaleWidth      =   6390
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Ações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1320
      Left            =   105
      TabIndex        =   6
      Top             =   2955
      Width           =   6225
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   1590
         Picture         =   "frmManterUsuario.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   330
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   3555
         Picture         =   "frmManterUsuario.frx":0A74
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   330
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   975
         Left            =   135
         TabIndex        =   7
         Top             =   225
         Width           =   5925
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Operador"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2880
      Left            =   135
      TabIndex        =   5
      Top             =   30
      Width           =   6195
      Begin VB.TextBox txtSigla 
         Height          =   315
         Left            =   180
         TabIndex        =   0
         Top             =   660
         Width           =   1650
      End
      Begin VB.TextBox txtSenha 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   165
         PasswordChar    =   "@"
         TabIndex        =   2
         Top             =   2220
         Width           =   1650
      End
      Begin VB.TextBox txtNome 
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   1425
         Width           =   5820
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Login"
         Height          =   225
         Left            =   195
         TabIndex        =   10
         Top             =   360
         Width           =   690
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Senha"
         Height          =   225
         Left            =   180
         TabIndex        =   9
         Top             =   1935
         Width           =   690
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         Height          =   225
         Left            =   195
         TabIndex        =   8
         Top             =   1125
         Width           =   690
      End
   End
End
Attribute VB_Name = "frmManterOperadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public uUsuario As Usuario
Public nModo As Integer
' 1  - Inclusão
' 2  - Alteracao
Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo sdkjskj

If Not ValidarCampos Then Exit Sub
If nModo = 1 Then
   Set uUsuario = New Usuario
End If

With uUsuario
     .Nome = txtNome
     .Senha = txtSenha
     .Sigla = txtSigla
End With
Dim bRetornoAcao As Boolean
If nModo = 1 Then
   bRetornoAcao = Operador_Incluir(frmManterOperadores.uUsuario)
ElseIf nModo = 2 Then
      bRetornoAcao = Operador_Alterar(frmManterOperadores.uUsuario)
End If
If bRetornoAcao Then
   LimparCampos
   MsgBox "Operador " & IIf(nModo = 1, "Incluido", "Alterado") & " com sucesso", vbInformation
Else
   MsgBox Operador_MensagemAoUsuario & vbCrLf & vbCrLf & "Não foi possível " & IIf(nModo = 1, "Incluir", "Alterar") & " o operador", vbInformation
End If




Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub
Function ValidarCampos() As Boolean
On Error GoTo skdjskj

If Len(Trim(txtSigla)) = 0 Then
   MsgBox "O Login não foi informado", vbInformation
ElseIf Len(Trim(txtNome)) = 0 Then
   MsgBox "O nome não foi informado", vbInformation
ElseIf Len(Trim(txtSenha)) = 0 Then
   MsgBox "A Senha não foi informado", vbInformation
End If




ValidarCampos = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
On Error GoTo djdkfjdk


If Not uUsuario Is Nothing Then
   With uUsuario
        txtSigla = .Sigla
        txtNome = .Nome
        txtSenha = .Senha
   End With
Else
    LimparCampos
End If

Exit Sub
djdkfjdk:
MsgBox Err.Description
End Sub
Function LimparCampos() As Boolean
On Error GoTo skjdksjk

Dim cControl As Control
For Each cControl In Controls
    If TypeOf cControl Is TextBox Then
       cControl = ""
    End If
Next

LimparCampos = True

Exit Function
skjdksjk:
MsgBox Err.Description
End Function

Private Sub SSTab1_DblClick()

End Sub
