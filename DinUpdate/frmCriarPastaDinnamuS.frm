VERSION 5.00
Begin VB.Form frmCriarPastaDinnamuS 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   0  'None
   Caption         =   "Criar Pasta DINNAMUS"
   ClientHeight    =   2115
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   4620
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00000000&
      Height          =   375
      Left            =   4215
      MaskColor       =   &H00000000&
      Picture         =   "frmCriarPastaDinnamuS.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      UseMaskColor    =   -1  'True
      Width           =   420
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "&CONFIRMAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   1395
      TabIndex        =   1
      Top             =   1380
      Width           =   1875
   End
   Begin VB.TextBox txtPasta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   870
      Locked          =   -1  'True
      TabIndex        =   0
      Text            =   "DINNAMUS"
      Top             =   645
      Width           =   3570
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0C0&
      Height          =   2085
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   4605
      Begin VB.ComboBox cbDrivers 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   105
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   645
         Width           =   750
      End
      Begin VB.Label Label1 
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " LOCAL DA PASTA DINNAMUS"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   420
         Left            =   15
         TabIndex        =   3
         Top             =   0
         Width           =   4500
      End
   End
End
Attribute VB_Name = "frmCriarPastaDinnamuS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public OK As Boolean
Private Sub cmdBuscarDir_Click()
On Error GoTo sdkjskj


Dim cCaminho As String
cCaminho = BuscaDiretorioCPU(Me.hWnd, "LOCALIZAÇÃO DA PASTA DINNAMUS")


If Len(Trim(cCaminho)) > 0 Then
    If Trim(Dir(cCaminho, vbDirectory)) <> "" Then
        txtPasta = cCaminho
    End If
End If

Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub cmdConfirmar_Click()
On Error GoTo kdskdjk
Dim cCaminho As String

OK = True
cCaminho = cbDrivers & txtPasta
If Len(Trim(cbDrivers)) = 0 Then
    MsgBox "ESCOLHA O DRIVER PARA CRIAR A PASTA", vbExclamation
    Exit Sub
End If

If Trim(Dir(cCaminho, vbDirectory)) = "" Then
   MkDir cCaminho
   Me.Hide
End If

Exit Sub
kdskdjk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo sdkjskj
OK = False
Dim clListaDriver As New Collection
cbDrivers.Clear

Set clListaDriver = ListarDriver(True)
For i = 1 To clListaDriver.count
    cbDrivers.AddItem clListaDriver(i)
Next

If clListaDriver.count > 0 Then
   cbDrivers.ListIndex = 0
End If
Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub

