VERSION 5.00
Begin VB.Form frmFechaCupomContaDividida 
   Caption         =   "Fecha Cupom Conta Dividida"
   ClientHeight    =   5040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6570
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   6570
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3960
      TabIndex        =   12
      Top             =   4560
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5280
      TabIndex        =   13
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   4245
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   6375
      Begin VB.Frame Frame3 
         Caption         =   "Situação 1"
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
         Left            =   360
         TabIndex        =   5
         Top             =   2880
         Width           =   1935
         Begin VB.OptionButton optAcrescimo 
            Caption         =   "Acréscimo"
            Height          =   255
            Left            =   120
            TabIndex        =   6
            Top             =   360
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.OptionButton optDesconto 
            Caption         =   "Desconto"
            Height          =   255
            Left            =   135
            TabIndex        =   7
            Top             =   750
            Width           =   1035
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Situação 2"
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
         Left            =   3360
         TabIndex        =   8
         Top             =   2880
         Width           =   2655
         Begin VB.OptionButton optPorValor 
            Caption         =   "Por valor"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   360
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.OptionButton optPercentual 
            Caption         =   "Percentual"
            Height          =   255
            Left            =   1320
            TabIndex        =   10
            Top             =   360
            Width           =   1110
         End
         Begin VB.TextBox txtValorAcrescimo 
            Height          =   285
            Left            =   600
            TabIndex        =   11
            Text            =   "0,00"
            Top             =   720
            Width           =   1335
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   720
            Width           =   405
         End
      End
      Begin VB.TextBox txtValorFormaPagto 
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Text            =   "1,50;1,50;1,50;1,50;2,00;2,00"
         ToolTipText     =   "Digite o valor de cada forma de pagamento separado por "";"""
         Top             =   1320
         Width           =   4095
      End
      Begin VB.TextBox txtFormaPagto 
         Height          =   285
         Left            =   2160
         TabIndex        =   1
         Text            =   "Dinheiro;Cartao;Cheque;A vista; A prazo;Ticket"
         Top             =   840
         Width           =   4095
      End
      Begin VB.TextBox txtValorPago 
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Text            =   "1,00;1,00;1,00;1,00;1,00;1,00;1,00;1,00;1,00;1,00"
         ToolTipText     =   "Digite o valor pago por cada cliente referente à conta"
         Top             =   1800
         Width           =   4095
      End
      Begin VB.TextBox txtCGC_CPF 
         Height          =   285
         Left            =   2160
         TabIndex        =   4
         Text            =   "027430776-62;027430776-62;027430776-62;027430776-62;027430776-62;027430776-62;027430776-62;027430776-62;027430776-62"
         Top             =   2280
         Width           =   4095
      End
      Begin VB.TextBox txtCupons 
         Height          =   285
         Left            =   2160
         TabIndex        =   0
         Text            =   "10"
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Valor Forma(s) Pagto:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1320
         Width           =   1515
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Forma(s) de Pagamento:"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   885
         Width           =   1725
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "CGC_CPF do(s) Cliente(s):"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   2280
         Width           =   1845
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Nº de Cupons:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   420
         Width           =   1035
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Valor Pago pelo(s) Cliente(s):"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   1800
         Width           =   2025
      End
   End
End
Attribute VB_Name = "frmFechaCupomContaDividida"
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
    Dim TipoAcrescimoDesconto As String
    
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
    
    Retorno = Bematech_FIR_FechaCupomContaDividida(txtCupons, _
    AcrescimoDesconto, TipoAcrescimoDesconto, txtValorAcrescimo, _
     txtFormaPagto, txtValorFormaPagto, txtValorPago, txtCGC_CPF)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Fechamento do Cupom Conta Dividida")
    'Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmFechaCupomContaDividida)
End Sub


Private Sub txtCupons_GotFocus()
    Call DestacaTexto(txtCupons)

End Sub


Private Sub txtCGC_CPF_GotFocus()
    Call DestacaTexto(txtCGC_CPF)

End Sub

Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub

Private Sub txtValorFormaPagto_GotFocus()
    Call DestacaTexto(txtValorFormaPagto)
End Sub

Private Sub txtValorPago_GotFocus()
    Call DestacaTexto(txtValorPago)
End Sub

