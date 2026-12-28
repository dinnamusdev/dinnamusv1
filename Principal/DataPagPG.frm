VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form DataPagPG 
   Caption         =   "Cancelamento de Baixa"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3240
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1545
   ScaleWidth      =   3240
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   375
      Left            =   1050
      TabIndex        =   2
      Top             =   1020
      Width           =   975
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
      Caption         =   "Data do Pagamento Restante"
      Height          =   225
      Left            =   480
      TabIndex        =   1
      Top             =   225
      Width           =   2430
   End
End
Attribute VB_Name = "DataPagPG"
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
