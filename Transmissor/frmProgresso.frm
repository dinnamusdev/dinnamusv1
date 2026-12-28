VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmProgresso 
   ClientHeight    =   1950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5850
   LinkTopic       =   "Form1"
   ScaleHeight     =   1950
   ScaleWidth      =   5850
   StartUpPosition =   3  'Windows Default
   Begin RichTextLib.RichTextBox txtMSG 
      Height          =   1455
      Left            =   60
      TabIndex        =   1
      Top             =   30
      Width           =   5715
      _ExtentX        =   10081
      _ExtentY        =   2566
      _Version        =   393217
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmProgresso.frx":0000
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
      Left            =   2310
      TabIndex        =   0
      Top             =   1560
      Width           =   1260
   End
End
Attribute VB_Name = "frmProgresso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub
