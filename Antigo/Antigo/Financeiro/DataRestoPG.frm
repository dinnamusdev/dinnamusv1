VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form DataRestoPG 
   BackColor       =   &H00D1E0E2&
   Caption         =   "Cancelamento de Baixa"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3180
   Icon            =   "DataRestoPG.frx":0000
   LinkTopic       =   "Form3"
   ScaleHeight     =   1545
   ScaleWidth      =   3180
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   375
      Left            =   810
      TabIndex        =   2
      Top             =   1020
      Width           =   1335
   End
   Begin MSMask.MaskEdBox datarp 
      Height          =   360
      Left            =   540
      TabIndex        =   0
      Top             =   495
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   635
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Data do Pagamento Restante"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2955
   End
End
Attribute VB_Name = "DataRestoPG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    DataRestoPG.Hide
End Sub

Private Sub datarp_GotFocus()
            datarp.Mask = "99/99/99"
            datarp.SelLength = 8
End Sub

Private Sub datarp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub datarp_LostFocus()
    datarp.Mask = ""
End Sub
