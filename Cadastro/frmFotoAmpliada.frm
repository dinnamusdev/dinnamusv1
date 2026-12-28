VERSION 5.00
Begin VB.Form frmFotoAmpliada 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Foto Ampliada"
   ClientHeight    =   6120
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8340
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   8340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.VScrollBar VScroll1 
      Height          =   5175
      Left            =   7950
      TabIndex        =   4
      Top             =   375
      Width           =   360
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   375
      Left            =   45
      TabIndex        =   3
      Top             =   5625
      Width           =   7305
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
      Height          =   390
      Left            =   7365
      TabIndex        =   1
      Top             =   5625
      Width           =   945
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Height          =   5190
      Left            =   7905
      TabIndex        =   5
      Top             =   375
      Width           =   435
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   570
      Left            =   -30
      TabIndex        =   2
      Top             =   5535
      Width           =   8430
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      Caption         =   " FOTO NORMAL"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   405
      Left            =   15
      TabIndex        =   0
      Top             =   -15
      Width           =   8355
   End
   Begin VB.Image iFoto 
      BorderStyle     =   1  'Fixed Single
      DataField       =   "Foto"
      Height          =   4920
      Left            =   75
      Top             =   435
      Width           =   7755
   End
End
Attribute VB_Name = "frmFotoAmpliada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub

Sub HScroll1_Change()
         iFoto.Left = -HScroll1.Value
End Sub
Sub VScroll1_Change()
         iFoto.Top = -VScroll1.Value
End Sub
