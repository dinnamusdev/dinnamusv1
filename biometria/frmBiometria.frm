VERSION 5.00
Begin VB.Form frmBiometria 
   BackColor       =   &H00FF8080&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   3375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6180
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3375
   ScaleWidth      =   6180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      Text            =   "frmBiometria.frx":0000
      Top             =   2880
      Width           =   6090
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "frmBiometria.frx":0039
      Top             =   60
      Width           =   6075
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2730
      Left            =   60
      TabIndex        =   2
      Top             =   285
      Width           =   6045
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Identificação"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2010
         Left            =   3510
         Picture         =   "frmBiometria.frx":0054
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   465
         Width           =   1980
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Cadastro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2010
         Left            =   300
         Picture         =   "frmBiometria.frx":0960
         Style           =   1  'Graphical
         TabIndex        =   0
         Top             =   450
         Width           =   1980
      End
      Begin VB.Frame Frame2 
         Height          =   2565
         Left            =   2805
         TabIndex        =   5
         Top             =   45
         Width           =   30
      End
   End
End
Attribute VB_Name = "frmBiometria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo djsdjh
If cCodigoCliente_Biometria <> "0" And IsNumeric(cCodigoCliente_Biometria) Then
    'Dim bmDinnamus As New Biometria_DinnamuS.Biometria
    'bmDinnamus.Biometria_CapturarDigital_Cliente Val(cCodigoCliente_Biometria)
    Unload Me
Else
    MsgBox "A OPERAÇÃO DE CADASTRO DE DIGITAIS, NECESSITA DE UM CLIENTE SELECIONADO", vbInformation, "Cliente não informado"
End If
Exit Sub

djsdjh:
MsgBox Err.Description

End Sub

Private Sub Command1_KeyPress(KeyAscii As Integer)

If UCase(Chr(KeyAscii)) = "I" Then Command2_Click

End Sub

Private Sub Command2_Click()
On Error GoTo djsdjh
Dim cRetorno As String
Dim nPos As Integer
'Dim bmDinnamus As New Biometria_DinnamuS.Biometria
'cRetorno = bmDinnamus.Biometria_Identificar()
If Len(Trim(cRetorno)) > 0 Then
    'nPos = InStr(cRetorno, "-")
    'If nPos > 0 Then
    '   cRetorno = Mid(cRetorno, 1, InStr(cRetorno, "-") - 1)
    'End If
    'cRetorno = Left(cRetorno, Len(cRetorno) - 1)
    
    cIdDigital_Biometria = cRetorno
Else
   cIdDigital_Biometria = ""
End If


Unload Me
Exit Sub

djsdjh:
MsgBox Err.Description


End Sub

Private Sub Command2_KeyPress(KeyAscii As Integer)
If UCase(Chr(KeyAscii)) = "C" Then Command1_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then Unload Me
End Sub

