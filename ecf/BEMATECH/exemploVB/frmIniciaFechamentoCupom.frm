VERSION 5.00
Begin VB.Form frmIniciaFechamentoCupom 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inicia o Fechamento do Cupom"
   ClientHeight    =   2445
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3240
      TabIndex        =   10
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4680
      TabIndex        =   11
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo do Acréscimo/Desconto"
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
      Left            =   3120
      TabIndex        =   5
      Top             =   120
      Width           =   2775
      Begin VB.TextBox txtValor 
         Height          =   315
         Left            =   600
         TabIndex        =   9
         Text            =   "00,00"
         Top             =   1080
         Width           =   1335
      End
      Begin VB.OptionButton optPercentual 
         Caption         =   "Percentual"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   720
         Width           =   1110
      End
      Begin VB.OptionButton optPorValor 
         Caption         =   "Por valor"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   1080
         Width           =   405
      End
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
      TabIndex        =   2
      Top             =   120
      Width           =   2775
      Begin VB.OptionButton optDesconto 
         Caption         =   "Desconto"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   840
         Width           =   1035
      End
      Begin VB.OptionButton optAcrescimo 
         Caption         =   "Acréscimo"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   1110
      End
   End
   Begin VB.TextBox Text1 
      Height          =   315
      Left            =   600
      MaxLength       =   3
      TabIndex        =   1
      Text            =   "001"
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Item:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   345
   End
End
Attribute VB_Name = "frmIniciaFechamentoCupom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim AcrescimoDesconto As String
Dim TipoAcrescimoDesconto As String

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    'Verifica se é acréscimo ou desconto
    If optAcrescimo = True Then
        AcrescimoDesconto = "A" 'Acrescimo
    Else
        AcrescimoDesconto = "D" 'Desconto
    End If
    
    'Verifica se o desconto é por valor ou por percentual
    If optPorValor = True Then
        TipoAcrescimoDesconto = "$" 'valor
    Else
        TipoAcrescimoDesconto = "%" 'percentual
    End If

    If frmIniciaFechamentoCupom.Tag = "AcreDesc MFD" Then
        If Text1.Text = "" Then
            MsgBox "Digite o número do item."
            Text1.SetFocus
            Exit Sub
        End If
        Retorno = Bematech_FI_AcrescimoDescontoItemMFD(Text1.Text, AcrescimoDesconto, TipoAcrescimoDesconto, txtValor)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Acréscimo ou Desconto no Item")
    
    ElseIf frmIniciaFechamentoCupom.Tag = "AcreDesc SubTotal MFD" Then
        Retorno = Bematech_FI_AcrescimoDescontoSubtotalMFD(AcrescimoDesconto, TipoAcrescimoDesconto, txtValor)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Acréscimo ou Desconto no Subtotal do Cupom")
    
    ElseIf Me.Tag = "ACREDESC SUBTOTAL RECEBIMENTO MFD" Then
        Retorno = Bematech_FI_AcrescimoDescontoSubtotalRecebimentoMFD(AcrescimoDesconto, TipoAcrescimoDesconto, txtValor)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Acréscimo ou Desconto no Subtotal do Recebimento")
    Else
        Retorno = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtValor)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
        If Retorno = 1 Then
            Unload Me
        End If
    End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmIniciaFechamentoCupom)
End Sub


Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub
