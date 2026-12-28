VERSION 5.00
Begin VB.Form frmFechaCupomRestaurante 
   Caption         =   "Fecha Cupom"
   ClientHeight    =   4230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8040
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4230
   ScaleWidth      =   8040
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6720
      TabIndex        =   7
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   5400
      TabIndex        =   6
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Width           =   7815
      Begin VB.TextBox txtMensagem 
         Height          =   615
         Left            =   240
         MaxLength       =   490
         MultiLine       =   -1  'True
         TabIndex        =   5
         Top             =   2520
         Width           =   7335
      End
      Begin VB.Frame Frame4 
         Caption         =   "Forma de Pagamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   4440
         TabIndex        =   2
         Top             =   360
         Width           =   3135
         Begin VB.TextBox txtFormaPagto 
            Height          =   285
            Left            =   240
            MaxLength       =   16
            TabIndex        =   3
            Top             =   480
            Width           =   2655
         End
         Begin VB.TextBox txtValorPago 
            Height          =   285
            Left            =   240
            TabIndex        =   4
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Descrição:"
            Height          =   195
            Left            =   240
            TabIndex        =   16
            Top             =   240
            Width           =   765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Valor pago:"
            Height          =   195
            Left            =   240
            TabIndex        =   15
            Top             =   960
            Width           =   810
         End
      End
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
         Height          =   1695
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   1935
         Begin VB.OptionButton optAcrescimo 
            Caption         =   "Acréscimo"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   480
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.OptionButton optDesconto 
            Caption         =   "Desconto"
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   960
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
         Height          =   1695
         Left            =   2280
         TabIndex        =   0
         Top             =   360
         Width           =   2055
         Begin VB.OptionButton optPorValor 
            Caption         =   "Por valor"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   360
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.OptionButton optPercentual 
            Caption         =   "Percentual"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   720
            Width           =   1110
         End
         Begin VB.TextBox txtValor 
            Height          =   285
            Left            =   600
            TabIndex        =   1
            Top             =   1200
            Width           =   1335
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   1200
            Width           =   405
         End
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Mensagem promocional:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   2280
         Width           =   2055
      End
   End
End
Attribute VB_Name = "frmFechaCupomRestaurante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim TipoAcrescimoDesconto As String
    Dim FlagAcrescimoDesconto As String
    
    'Verifica se é acréscimo ou desconto
    If optAcrescimo = True Then
        FlagAcrescimoDesconto = "A" 'Acrescimo
    Else
        FlagAcrescimoDesconto = "D" 'Desconto
    End If
    
    'Verifica se o desconto é por valor ou por percentual
    If optPorValor = True Then
        TipoAcrescimoDesconto = "$" 'valor
    Else
        TipoAcrescimoDesconto = "%" 'percentual
    End If

    Retorno = Bematech_FIR_FechaCupomRestaurante(txtFormaPagto, FlagAcrescimoDesconto, TipoAcrescimoDesconto, txtValor, txtValorPago, txtMensagem)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Fechamento do Cupom")
    Unload Me
End Sub



Private Sub Form_Load()
    Call CentralizaJanela(frmFechaCupomRestaurante)
End Sub



Private Sub txtFormaPagto_GotFocus()
    Call DestacaTexto(txtFormaPagto)
End Sub

Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub

Private Sub txtMensagem_GotFocus()
    Call DestacaTexto(txtMensagem)
End Sub


Private Sub txtValorPago_GotFocus()
    Call DestacaTexto(txtValorPago)
End Sub
