VERSION 5.00
Begin VB.Form frmIniciaFechamentoRecebimentoMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inicia Fechamento do Recebimento não Fiscal"
   ClientHeight    =   3270
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5295
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3270
   ScaleWidth      =   5295
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
      TabIndex        =   3
      Top             =   1560
      Width           =   3615
      Begin VB.TextBox txtValor 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         Left            =   2280
         TabIndex        =   9
         Text            =   "00,00"
         Top             =   960
         Width           =   1095
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Desconto"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Acrescimo"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtValor 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   2280
         TabIndex        =   6
         Text            =   "00,00"
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Index           =   1
         Left            =   1800
         TabIndex        =   8
         Top             =   960
         Width           =   405
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Index           =   0
         Left            =   1800
         TabIndex        =   5
         Top             =   480
         Width           =   405
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo do Acréscimo ou Desconto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3615
      Begin VB.OptionButton optValor 
         Caption         =   "Por valor"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1110
      End
      Begin VB.OptionButton optPercentual 
         Caption         =   "Percentual"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   1110
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3960
      TabIndex        =   11
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3960
      TabIndex        =   10
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmIniciaFechamentoRecebimentoMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_Click(Index As Integer)
    If Check1(Index).Value = 1 Then
        txtValor(Index).Enabled = True
    Else
        txtValor(Index).Enabled = False
    End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim Flag As String
    Dim Tipo As String
    
    'Verifica se é acréscimo ou desconto
    If optValor.Value = True Then
        Tipo = "$" 'valor
    Else
        Tipo = "%" 'percentual
    End If
    
    'Verifica se é acrescimo, desconto ou ambos
    If Check1(0).Value = 1 And Check1(1).Value = 1 Then
        Flag = "X"
    ElseIf Check1(0).Value = 1 Then
        Flag = "A" 'acrescimo
    Else
        Flag = "D" 'desconto
    End If

    If Me.Tag = "CUPOM MFD" Then
        Retorno = Bematech_FI_IniciaFechamentoCupomMFD(Flag, Tipo, txtValor(0), txtValor(1))
        Call VerificaRetornoImpressora("", "", "Inicia o Fechamento do Cupom Fiscal")
    Else
        Retorno = Bematech_FI_IniciaFechamentoRecebimentoNaoFiscalMFD(Flag, Tipo, txtValor(0), txtValor(1))
        Call VerificaRetornoImpressora("", "", "Inicia o Fechamento do Recebimento não Fiscal")
    End If
    
    If Retorno = 1 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    CentralizaJanela frmIniciaFechamentoRecebimentoMFD
End Sub

Private Sub txtValor_Gotfocus(Index As Integer)
    Call DestacaTexto(txtValor(Index))
End Sub
