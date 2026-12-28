VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form DataFechamentoVendaCondicional 
   Caption         =   "Data de Fechamento de Venda Condicional"
   ClientHeight    =   1710
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6150
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   1710
   ScaleWidth      =   6150
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Fechamento Venda Condicional"
      Height          =   1170
      Left            =   210
      TabIndex        =   3
      Top             =   195
      Width           =   5700
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   3960
         TabIndex        =   2
         Top             =   390
         Width           =   1545
      End
      Begin VB.CommandButton cmdConfirmar 
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   2400
         TabIndex        =   1
         Top             =   390
         Width           =   1545
      End
      Begin MSMask.MaskEdBox mskDataFechamento 
         Height          =   375
         Left            =   1005
         TabIndex        =   0
         Top             =   450
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   150
         TabIndex        =   4
         Top             =   510
         Width           =   720
      End
   End
End
Attribute VB_Name = "DataFechamentoVendaCondicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub cmdConfirmar_Click()
On Error GoTo sdkjskdjs
        If IsDate(mskDataFechamento) Then
           Orcamento.dDataComissao = mskDataFechamento
           Unload Me
        Else
            MsgBox "Informe uma data válida !!!", vbExclamation, Me.Caption
        End If
        
Exit Sub
sdkjskdjs:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
 
mskDataFechamento = Date
mskDataFechamento.Mask = "99/99/99"
mskDataFechamento.SelStart = 0
mskDataFechamento.SelLength = 8

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

