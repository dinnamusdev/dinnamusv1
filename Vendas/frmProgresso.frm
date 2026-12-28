VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmProgresso 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Progresso"
   ClientHeight    =   1200
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7875
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1200
   ScaleWidth      =   7875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1125
      Left            =   45
      TabIndex        =   0
      Top             =   15
      Width           =   7770
      Begin MSComctlLib.ProgressBar pbProgresso 
         Height          =   435
         Left            =   105
         TabIndex        =   1
         Top             =   390
         Width           =   7620
         _ExtentX        =   13441
         _ExtentY        =   767
         _Version        =   393216
         Appearance      =   1
      End
   End
End
Attribute VB_Name = "frmProgresso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
