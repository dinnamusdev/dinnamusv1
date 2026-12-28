VERSION 5.00
Begin VB.Form FR_FISCAL_MenuFiscal_Info 
   Caption         =   "FR_FISCAL_MenuFiscal_Info"
   ClientHeight    =   4770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10575
   LinkTopic       =   "FR_FISCAL_MenuFiscal_Info"
   ScaleHeight     =   4770
   ScaleWidth      =   10575
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdVoltar 
      Caption         =   "Voltar"
      Height          =   375
      Left            =   8880
      TabIndex        =   1
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "FR_FISCAL_MenuFiscal_Info.frx":0000
      Top             =   120
      Width           =   10335
   End
End
Attribute VB_Name = "FR_FISCAL_MenuFiscal_Info"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdVoltar_Click()
Unload Me
End Sub

