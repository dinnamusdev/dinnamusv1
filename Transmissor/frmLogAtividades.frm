VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmLogAtividades 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Log Atividades"
   ClientHeight    =   5835
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5835
   ScaleWidth      =   8565
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker dpDataAtual 
      Height          =   315
      Left            =   870
      TabIndex        =   3
      Top             =   210
      Width           =   1860
      _ExtentX        =   3281
      _ExtentY        =   556
      _Version        =   393216
      Format          =   16580609
      CurrentDate     =   41276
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
      Height          =   510
      Left            =   3585
      TabIndex        =   1
      Top             =   5250
      Width           =   1500
   End
   Begin RichTextLib.RichTextBox txtLog 
      Height          =   4530
      Left            =   120
      TabIndex        =   0
      Top             =   645
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   7990
      _Version        =   393217
      Enabled         =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmLogAtividades.frx":0000
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   150
      TabIndex        =   2
      Top             =   225
      Width           =   720
   End
End
Attribute VB_Name = "frmLogAtividades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub dpDataAtual_Change()
txtLog.Text = Log_Ler(dpDataAtual.Value)
End Sub

Private Sub Form_Activate()

dpDataAtual.Value = Date
txtLog.Text = Log_Ler(Date)
End Sub

