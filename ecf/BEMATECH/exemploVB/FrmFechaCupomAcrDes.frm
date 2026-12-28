VERSION 5.00
Begin VB.Form FrmFechaCupomAcrDes 
   Caption         =   "Fechamento do Cupom com Acréscimo ou Desconto"
   ClientHeight    =   3240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   ScaleHeight     =   3240
   ScaleWidth      =   5655
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3840
      TabIndex        =   14
      Top             =   2640
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1800
      TabIndex        =   13
      Top             =   2640
      Width           =   1455
   End
   Begin VB.TextBox txtMensPromocional 
      Height          =   285
      Left            =   2640
      TabIndex        =   9
      Text            =   "Obrigado. Volte sempre."
      Top             =   1920
      Width           =   2895
   End
   Begin VB.TextBox txtValorPago 
      Height          =   285
      Left            =   2640
      TabIndex        =   8
      Text            =   "100,00"
      Top             =   1200
      Width           =   2895
   End
   Begin VB.TextBox txtFormaPagamento 
      Height          =   285
      Left            =   2640
      TabIndex        =   7
      Text            =   "Dinheiro"
      Top             =   480
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   2295
      Begin VB.TextBox txtDesconto 
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Text            =   "0,00"
         Top             =   840
         Width           =   1935
      End
      Begin VB.OptionButton optPercentual 
         Caption         =   "Percentual"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton optValor 
         Caption         =   "Valor"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2295
      Begin VB.OptionButton optAcrescimo 
         Caption         =   "Acréscimo"
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton optDesconto 
         Caption         =   "Desconto"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin VB.Label Label3 
      Caption         =   "Mensagem Promocional"
      Height          =   255
      Left            =   2640
      TabIndex        =   12
      Top             =   1680
      Width           =   2655
   End
   Begin VB.Label Label2 
      Caption         =   "Valor Pago:"
      Height          =   255
      Left            =   2640
      TabIndex        =   11
      Top             =   960
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Forma de Pagamento:"
      Height          =   255
      Left            =   2640
      TabIndex        =   10
      Top             =   240
      Width           =   2655
   End
End
Attribute VB_Name = "FrmFechaCupomAcrDes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
If optDesconto.Value Then
    Flag = "D"
Else
    Flag = "A"
End If

If optPercentual.Value Then
    Tipo = "%"
Else
    Tipo = "$"
End If
Retorno = Bematech_FI_FechaCupom(txtFormaPagamento, Flag, Tipo, txtDesconto, txtValorPago, txtMensPromocional)
'Função que analisa o retorno da impressora
Call VerificaRetornoImpressora("", "", "Abertura de Cupom")
If Retorno = 1 Then
    Unload Me
End If
End Sub

Private Sub Command2_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(FrmFechaCupomAcrDes)
End Sub
