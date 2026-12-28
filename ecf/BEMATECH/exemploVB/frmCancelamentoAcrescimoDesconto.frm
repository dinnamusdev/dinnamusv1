VERSION 5.00
Begin VB.Form frmCancelamentoAcrescimoDesconto 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancelamento de Acréscimo ou Desconto"
   ClientHeight    =   1890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4320
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   4320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3000
      TabIndex        =   6
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Acréscimo/Desconto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2775
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   600
         TabIndex        =   4
         Text            =   "001"
         Top             =   960
         Width           =   495
      End
      Begin VB.OptionButton optAcrescimo 
         Caption         =   "Acréscimo"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   480
         Value           =   -1  'True
         Width           =   1110
      End
      Begin VB.OptionButton optDesconto 
         Caption         =   "Desconto"
         Height          =   255
         Left            =   1560
         TabIndex        =   2
         Top             =   480
         Width           =   1035
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Item:"
         Height          =   195
         Left            =   225
         TabIndex        =   3
         Top             =   1005
         Width           =   345
      End
   End
End
Attribute VB_Name = "frmCancelamentoAcrescimoDesconto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim AcrescimoDesconto As String
    
    'Verifica se é acréscimo ou desconto
    If optAcrescimo = True Then
        AcrescimoDesconto = "A" 'Acrescimo
    Else
        AcrescimoDesconto = "D" 'Desconto
    End If
        
    Screen.MousePointer = vbHourglass
    
    If Me.Tag = "CancAcreDescSubTotal" Then
        Retorno = Bematech_FI_CancelaAcrescimoDescontoSubtotalMFD(AcrescimoDesconto)
        Call VerificaRetornoImpressora("", "", "Cancelamento de Acréscimo ou Desconto no Subtotal")
    
    ElseIf Me.Tag = "CANC ACREDESC SUBTOTAL REC MFD" Then
        Retorno = Bematech_FI_CancelaAcrescimoDescontoSubtotalRecebimentoMFD(AcrescimoDesconto)
        Call VerificaRetornoImpressora("", "", "Cancelamento de Acréscimo ou Desconto no Subtotal")
    
    Else
        Retorno = Bematech_FI_CancelaAcrescimoDescontoItemMFD(AcrescimoDesconto, Text1.Text)
        Call VerificaRetornoImpressora("", "", "Cancelamento de Acréscimo ou Desconto no Item")
    End If
    Screen.MousePointer = vbNormal
    
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmCancelamentoAcrescimoDesconto)
End Sub

Private Sub Text1_GotFocus()
    Call DestacaTexto(Text1)
End Sub
