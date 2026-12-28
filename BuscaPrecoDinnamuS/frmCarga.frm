VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCarga 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Gerando Arquivo Busca-Preço"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   4455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   2910
      Left            =   60
      TabIndex        =   0
      Top             =   -15
      Width           =   4350
      Begin MSComctlLib.ProgressBar pbProgresso 
         Height          =   675
         Left            =   150
         TabIndex        =   2
         Top             =   1980
         Width           =   4080
         _ExtentX        =   7197
         _ExtentY        =   1191
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Label lblProduto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   105
         TabIndex        =   3
         Top             =   1530
         Width           =   4110
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Gerando Arquivo Busca-Preço...Aguarde"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   135
         TabIndex        =   1
         Top             =   1140
         Width           =   4065
      End
      Begin VB.Image Image1 
         Height          =   930
         Left            =   0
         Picture         =   "frmCarga.frx":0000
         Top             =   15
         Width           =   4350
      End
   End
End
Attribute VB_Name = "frmCarga"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
