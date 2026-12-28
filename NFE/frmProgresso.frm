VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MsComCtl.ocx"
Begin VB.Form frmProgresso 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Nota Fiscal Eletrônica"
   ClientHeight    =   2040
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7395
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2040
   ScaleWidth      =   7395
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar pbProgresso 
      Height          =   570
      Left            =   2070
      TabIndex        =   1
      Top             =   600
      Width           =   5280
      _ExtentX        =   9313
      _ExtentY        =   1005
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label lblStatus 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   2070
      TabIndex        =   2
      Top             =   1200
      Width           =   5280
   End
   Begin VB.Label Label1 
      Caption         =   "PROCESSANDO NOTA FISCAL ELETRONICA....AGUARDE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   2115
      TabIndex        =   0
      Top             =   60
      Width           =   5235
   End
   Begin VB.Image Image1 
      Height          =   2070
      Left            =   -30
      Picture         =   "frmProgresso.frx":0000
      Top             =   -60
      Width           =   1995
   End
End
Attribute VB_Name = "frmProgresso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
