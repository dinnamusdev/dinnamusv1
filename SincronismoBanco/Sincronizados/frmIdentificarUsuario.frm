VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn2.ocx"
Begin VB.Form frmIdentificarUsuario 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Replicador DinnamuS - Login"
   ClientHeight    =   3345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6060
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3345
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      Height          =   120
      Left            =   -90
      TabIndex        =   7
      Top             =   2775
      Width           =   6150
   End
   Begin VB.TextBox txtSenha 
      Height          =   330
      IMEMode         =   3  'DISABLE
      Left            =   1935
      PasswordChar    =   "@"
      TabIndex        =   1
      Top             =   2310
      Width           =   1380
   End
   Begin VB.TextBox txtLogin 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1950
      TabIndex        =   0
      Top             =   1710
      Width           =   1365
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   120
      Left            =   0
      TabIndex        =   4
      Top             =   1020
      Width           =   6060
   End
   Begin DevPowerFlatBttn.FlatBttn fltEntrar 
      Height          =   270
      Left            =   3435
      TabIndex        =   5
      Top             =   2325
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "ENTRAR"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn fltSair 
      Height          =   270
      Left            =   5190
      TabIndex        =   6
      Top             =   2985
      Width           =   780
      _ExtentX        =   1376
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      PlaySounds      =   0   'False
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin VB.Label lblTituloForm 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   240
      TabIndex        =   10
      Top             =   1260
      Width           =   5565
   End
   Begin VB.Label lblNomeUsuario 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   240
      Left            =   3435
      TabIndex        =   9
      Top             =   1770
      Width           =   2490
   End
   Begin VB.Label lblMsg 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H0080FFFF&
      Height          =   360
      Left            =   30
      TabIndex        =   8
      Top             =   2925
      Width           =   5985
   End
   Begin VB.Image Logo_Fundo 
      Height          =   1170
      Left            =   165
      Picture         =   "frmIdentificarUsuario.frx":0000
      Stretch         =   -1  'True
      Top             =   -45
      Width           =   1110
   End
   Begin VB.Image Image1 
      Height          =   930
      Left            =   1440
      Picture         =   "frmIdentificarUsuario.frx":188E9
      Top             =   15
      Width           =   4350
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Senha"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   240
      Left            =   1050
      TabIndex        =   3
      Top             =   2340
      Width           =   1155
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   240
      Left            =   1005
      TabIndex        =   2
      Top             =   1755
      Width           =   915
   End
End
Attribute VB_Name = "frmIdentificarUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub fltEntrar_Click()
On Error GoTo dkjsdkjs

If Trim(Len(txtLogin)) = 0 Then
   lblMsg = "Informe o nome do usuário"
   Exit Sub
End If

If Trim(Len(txtSenha)) = 0 Then
   lblMsg = "Informe a senha do usuário"
   Exit Sub
End If

Set uUsuarioIdentificado = Operador_Localizar(txtLogin, txtSenha)

If Len(Trim(uUsuarioIdentificado.Nome)) > 0 Then
   Unload Me
Else
    lblMsg = "Usuário e/ou senha incorretos"
    Set uUsuarioIdentificado = Nothing
End If

Exit Sub
dkjsdkjs:
MsgBox Err.Description

End Sub

Private Sub fltSair_Click()
On Error GoTo fljkll

Form_KeyPress 27

Exit Sub
fljkll:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
    Set uUsuarioIdentificado = New Usuario
    Unload Me
End If


End Sub

Private Sub txtLogin_LostFocus()
On Error GoTo dfkjdkfj

If Len(Trim(txtLogin)) > 0 Then
   lblNomeUsuario = Operador_Localizar(txtLogin).Nome
   If Len(Trim(lblNomeUsuario)) = 0 Then
      lblMsg = "Usuário não localizado"
   Else
      lblMsg = ""
   End If
End If



Exit Sub
dfkjdkfj:
MsgBox Err.Description
End Sub

Private Sub txtSenha_LostFocus()
fltEntrar_Click
End Sub


