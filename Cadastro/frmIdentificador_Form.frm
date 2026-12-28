VERSION 5.00
Begin VB.Form frmIdentificador_Form 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Identificador de Campos"
   ClientHeight    =   2985
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6270
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2985
   ScaleWidth      =   6270
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      Height          =   780
      Left            =   120
      TabIndex        =   5
      Top             =   2040
      Width           =   6045
      Begin VB.CommandButton cmdGravar 
         Caption         =   "&Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   135
         TabIndex        =   2
         Top             =   180
         Width           =   1245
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
         Height          =   480
         Left            =   4485
         TabIndex        =   3
         Top             =   180
         Width           =   1245
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificadores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   6015
      Begin VB.TextBox txtCodigo 
         Height          =   345
         Left            =   1410
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   480
         Width           =   1290
      End
      Begin VB.TextBox txtNome 
         Height          =   345
         Left            =   1410
         TabIndex        =   1
         Top             =   1155
         Width           =   4395
      End
      Begin VB.Label Label1 
         Caption         =   "Código"
         Height          =   285
         Left            =   360
         TabIndex        =   7
         Top             =   525
         Width           =   945
      End
      Begin VB.Label Label2 
         Caption         =   "Nome"
         Height          =   285
         Left            =   360
         TabIndex        =   6
         Top             =   1200
         Width           =   945
      End
   End
End
Attribute VB_Name = "frmIdentificador_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public iIdentificador As New Identificador

Private Sub cmdFechar_Click()
iIdentificador.Codigo = -1
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdjsk

If Len(Trim(txtNome)) > 0 Then
   
   iIdentificador.Descricao = txtNome
   
   Me.Hide
Else
   MsgBox "Informe o nome do identificador", vbExclamation
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub



Private Sub Form_Activate()
On Error GoTo skdjskj

If Not Inicializar_UI() Then
   MsgBox "Não possível inicializar UI", vbInformation
End If
txtNome.SetFocus

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Function Inicializar_UI() As Boolean
On Error GoTo skdjskj


If iIdentificador.Codigo > 0 Then
   txtCodigo = iIdentificador.Codigo
Else
   txtCodigo = ""
End If

txtNome = iIdentificador.Descricao

Inicializar_UI = True


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
iIdentificador.Codigo = -1
End Sub
