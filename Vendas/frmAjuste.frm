VERSION 5.00
Begin VB.Form frmAjuste 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Ajustar Nota"
   ClientHeight    =   1380
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4080
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1380
   ScaleWidth      =   4080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      Caption         =   "Fechar"
      Height          =   390
      Left            =   2370
      TabIndex        =   5
      Top             =   645
      Width           =   1215
   End
   Begin VB.CommandButton cmdAjustar 
      Caption         =   "Ajustar"
      Height          =   405
      Left            =   735
      TabIndex        =   2
      Top             =   645
      Width           =   1215
   End
   Begin VB.TextBox txtPreco 
      Height          =   390
      Left            =   2445
      ScrollBars      =   1  'Horizontal
      TabIndex        =   1
      Top             =   165
      Width           =   1080
   End
   Begin VB.TextBox txtQt 
      Height          =   390
      Left            =   675
      TabIndex        =   0
      Top             =   165
      Width           =   1080
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Preço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1860
      TabIndex        =   4
      Top             =   240
      Width           =   570
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Qt"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   90
      TabIndex        =   3
      Top             =   240
      Width           =   570
   End
End
Attribute VB_Name = "frmAjuste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAjustar_Click()
    If IsNumeric(txtPreco) Then
        frmNotaFiscalEletronica.nPercPrecoMeiaNota = CCur(txtPreco)
    End If
    If IsNumeric(txtQt) Then
        frmNotaFiscalEletronica.nPercQtMeiaNota = CCur(txtQt)
    End If
    Unload Me
End Sub

Private Sub cmdFechar_Click()
    frmNotaFiscalEletronica.nPercPrecoMeiaNota = 0
    frmNotaFiscalEletronica.nPercQtMeiaNota = 0
    Unload Me
End Sub

Private Sub txtPreco_LostFocus()

If Not IsNumeric(txtPreco) Then
    txtPreco = "0"
End If
End Sub

Private Sub txtQt_LostFocus()
If Not IsNumeric(txtQt) Then
    txtQt = "0"
End If
End Sub
