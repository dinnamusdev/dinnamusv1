VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form digitarpreco 
   BackColor       =   &H80000007&
   BorderStyle     =   0  'None
   Caption         =   "Mudança de Preco"
   ClientHeight    =   795
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3660
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   795
   ScaleWidth      =   3660
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H80000008&
      Height          =   585
      Left            =   75
      TabIndex        =   0
      Top             =   45
      Width           =   3495
      Begin MSMask.MaskEdBox preco 
         Height          =   375
         Left            =   1845
         TabIndex        =   2
         Top             =   150
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   661
         _Version        =   393216
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         BackColor       =   &H00000000&
         Caption         =   "Informe o Preço"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   90
         TabIndex        =   1
         Top             =   195
         Width           =   1785
      End
   End
End
Attribute VB_Name = "digitarpreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()
preco.SetFocus
End Sub

Private Sub preco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Or KeyAscii = 27 Then
      digitarpreco.Hide
End If
End Sub
