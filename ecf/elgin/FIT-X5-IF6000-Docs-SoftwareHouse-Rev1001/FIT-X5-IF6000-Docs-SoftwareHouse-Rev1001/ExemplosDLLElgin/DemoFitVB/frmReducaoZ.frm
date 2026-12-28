VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmReducaoZ 
   Caption         =   "Redução Z"
   ClientHeight    =   1980
   ClientLeft      =   7935
   ClientTop       =   6900
   ClientWidth     =   3225
   LinkTopic       =   "Form1"
   ScaleHeight     =   1980
   ScaleWidth      =   3225
   StartUpPosition =   1  'CenterOwner
   Begin MSMask.MaskEdBox edtHora 
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   600
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   8
      Mask            =   "99:99:99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox edtData 
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Top             =   120
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   8
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btnImpReducaoZ 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   1320
      Width           =   975
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Hora:"
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Data:"
      Height          =   255
      Left            =   960
      TabIndex        =   2
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "frmReducaoZ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImpReducaoZ_Click()
    Dim iRetorno As Integer
    Dim msgResultado As VbMsgBoxResult
    
    msgResultado = MsgBox("Você tem certeza que deseja emitir a redução Z?", vbYesNo, "DemoFit32")
    
    If (msgResultado = vbYes) Then
        iRetorno = Elgin.EmiteReducaoZ(edtData.Text, edtHora.Text)
        TrataRetorno iRetorno
    End If
        
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
