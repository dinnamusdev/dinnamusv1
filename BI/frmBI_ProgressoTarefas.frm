VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmBI_ProgressoTarefas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "BI DinnamuS"
   ClientHeight    =   1335
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6450
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1335
   ScaleWidth      =   6450
   StartUpPosition =   2  'CenterScreen
   Begin ComctlLib.ProgressBar pbProgresso 
      Height          =   795
      Left            =   30
      TabIndex        =   0
      Top             =   465
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   1402
      _Version        =   327682
      Appearance      =   1
   End
   Begin VB.Label lblMensagem 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   15
      TabIndex        =   1
      Top             =   90
      Width           =   6345
   End
End
Attribute VB_Name = "frmBI_ProgressoTarefas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub lblMensagem_Change()
'DoEvents

End Sub

