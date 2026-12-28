VERSION 5.00
Begin VB.Form FR_MostraAvisoErro 
   Caption         =   "FR_MostraAvisoErro.vb"
   ClientHeight    =   1905
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6300
   LinkTopic       =   "FR_MostraAvisoErro.vb"
   ScaleHeight     =   1905
   ScaleWidth      =   6300
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   1440
      Width           =   2175
   End
   Begin VB.Label lblAviso 
      Caption         =   "Label3"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   5895
   End
   Begin VB.Label lblErro 
      Caption         =   "Label2"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   5775
   End
   Begin VB.Label lblRetorno 
      Caption         =   "Label1"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   5655
   End
End
Attribute VB_Name = "FR_MostraAvisoErro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

