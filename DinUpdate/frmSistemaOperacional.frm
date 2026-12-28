VERSION 5.00
Begin VB.Form frmSistemaOperacional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sistema Operacional"
   ClientHeight    =   4275
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7350
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4275
   ScaleWidth      =   7350
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAtualizar 
      Caption         =   "&Atualizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2865
      Picture         =   "frmSistemaOperacional.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3405
      Width           =   1530
   End
   Begin VB.Frame Frame1 
      Caption         =   "Parametros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3195
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   7200
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   345
         Left            =   6525
         TabIndex        =   11
         Top             =   2385
         Width           =   495
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   345
         Left            =   6570
         TabIndex        =   10
         Top             =   1500
         Width           =   495
      End
      Begin VB.CommandButton cmdPastaDinnamus 
         Caption         =   "..."
         Height          =   345
         Left            =   6540
         TabIndex        =   9
         Top             =   675
         Width           =   495
      End
      Begin VB.TextBox txtPastaFramework 
         Height          =   360
         Left            =   210
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   2400
         Width           =   6300
      End
      Begin VB.TextBox txtPastaSistema 
         Height          =   360
         Left            =   210
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   1485
         Width           =   6330
      End
      Begin VB.TextBox txtPastaDinnamuS 
         Height          =   360
         Left            =   195
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   660
         Width           =   6315
      End
      Begin VB.Label Label3 
         Caption         =   "Pasta de Framework .Net"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   5
         Top             =   2130
         Width           =   2205
      End
      Begin VB.Label Label2 
         Caption         =   "Pasta de Sistema do Windows"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   3
         Top             =   1215
         Width           =   4080
      End
      Begin VB.Label Label1 
         Caption         =   "Pasta do DinnamuS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   225
         TabIndex        =   1
         Top             =   390
         Width           =   2205
      End
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   90
      TabIndex        =   8
      Top             =   3360
      Width           =   7230
   End
End
Attribute VB_Name = "frmSistemaOperacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAtualizar_Click()
On Error GoTo SKDJSK

If Len(Trim(txtPastaDinnamuS)) > 0 And Len(Trim(txtPastaFramework)) > 0 And Len(Trim(txtPastaSistema)) > 0 Then
   CFG_PastaDeTrabalhoDinnamuS = txtPastaDinnamuS
   CFG_PastaDeTrabalhoFramework = txtPastaFramework
   CFG_PastaDeTrabalhoSistema = txtPastaSistema
   MsgBox "PARAMETROS DE SISTEMA ATUALIZADOS COM SUCESSO", vbExclamation
   Unload Me
Else
    MsgBox "PARAMETROS INVÁLIDOS"
End If



Exit Sub
SKDJSK:
MsgBox Err.Description
End Sub

Private Sub cmdPastaDinnamus_Click()

Dim cCaminho As String
cCaminho = BuscaDiretorioCPU(Me.hwnd, "PASTA DO DINNAMUS")
If Len(Trim(cCaminho)) > 0 Then
    txtPastaDinnamuS = cCaminho
End If

End Sub

Private Sub Command1_Click()
Dim cCaminho As String
cCaminho = BuscaDiretorioCPU(Me.hwnd, "PASTA DE SISTEMA DO WINDOWS")
If Len(Trim(cCaminho)) > 0 Then
    txtPastaSistema = cCaminho
End If
End Sub

Private Sub Command2_Click()
Dim cCaminho As String
cCaminho = BuscaDiretorioCPU(Me.hwnd, "PASTA DE SISTEMA DO .NET FRAMEWORK")
If Len(Trim(cCaminho)) > 0 Then
    txtPastaFramework = cCaminho
End If
End Sub

Private Sub Form_Activate()
If Not IniciarUI Then
    Unload Me
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo dkfjdkjfk

txtPastaDinnamuS = CFG_PastaDeTrabalhoDinnamuS
txtPastaSistema = CFG_PastaDeTrabalhoSistema
txtPastaFramework = CFG_PastaDeTrabalhoFramework

IniciarUI = True

Exit Function
dkfjdkjfk:
MsgBox Err.Description
End Function
