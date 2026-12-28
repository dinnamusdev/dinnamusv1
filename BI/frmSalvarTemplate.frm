VERSION 5.00
Begin VB.Form frmSalvarTemplate 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "SALVAR TEMPLATE"
   ClientHeight    =   2730
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4770
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2730
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalvar 
      Caption         =   "&Salvar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   1605
      Picture         =   "frmSalvarTemplate.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1650
      Width           =   1545
   End
   Begin VB.TextBox txtNomeVisao 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   150
      MaxLength       =   100
      TabIndex        =   1
      Top             =   615
      Width           =   4470
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "NOME DO TEMPLATE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   150
      TabIndex        =   2
      Top             =   210
      Width           =   4470
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1215
      Left            =   -15
      TabIndex        =   0
      Top             =   1485
      Width           =   4995
   End
End
Attribute VB_Name = "frmSalvarTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ID As Integer
Public bEditar As Boolean
Public cNomeVisao As String
Public OK As Boolean
Private Sub cmdSalvar_Click()
On Error GoTo kdjskdjsk

If Len(Trim(txtNomeVisao)) > 0 Then

    If BI_TemplateSalvos_PorNome(txtNomeVisao, ID).RecordCount = 1 Then
        MsgBox "O NOME DIGITADO JÁ ESTA SENDO UTILIZADO.", vbExclamation
        Exit Sub
    End If
    cNomeVisao = txtNomeVisao
    OK = True
    Unload Me
End If



Exit Sub
kdjskdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
cNomeVisao = ""
OK = False
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
bEditar = False
End Sub
