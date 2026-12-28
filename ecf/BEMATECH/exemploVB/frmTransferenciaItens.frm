VERSION 5.00
Begin VB.Form frmTransferenciaItens 
   Caption         =   "Transferência de Itens entre Mesas"
   ClientHeight    =   3705
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6840
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   6840
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4200
      TabIndex        =   10
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   5520
      TabIndex        =   11
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados do Item"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   6585
      Begin VB.TextBox txtMesaDestino 
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Text            =   "001"
         Top             =   720
         Width           =   615
      End
      Begin VB.Frame Frame4 
         Caption         =   "Opção"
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
         Left            =   3960
         TabIndex        =   13
         Top             =   960
         Width           =   2460
         Begin VB.TextBox txtValorDesconto 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   1
            EndProperty
            Height          =   285
            Left            =   600
            MaxLength       =   29
            TabIndex        =   9
            Text            =   "0,00"
            Top             =   720
            Width           =   1335
         End
         Begin VB.OptionButton optAcrescimo 
            Caption         =   "Acréscimo"
            Height          =   255
            Left            =   120
            TabIndex        =   7
            Top             =   360
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optDesconto 
            Caption         =   "Desconto"
            Height          =   255
            Left            =   1320
            TabIndex        =   8
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   780
            Width           =   405
         End
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1440
         MaxLength       =   13
         TabIndex        =   2
         Text            =   "1"
         Top             =   1080
         Width           =   1455
      End
      Begin VB.TextBox txtDescricao 
         Height          =   285
         Left            =   1440
         MaxLength       =   29
         TabIndex        =   3
         Text            =   "Coca"
         Top             =   1440
         Width           =   2415
      End
      Begin VB.TextBox txtAliquota 
         Height          =   285
         Left            =   1440
         MaxLength       =   6
         TabIndex        =   4
         Text            =   "17,00"
         Top             =   1800
         Width           =   615
      End
      Begin VB.TextBox txtMesaOrigem 
         Height          =   285
         Left            =   1440
         TabIndex        =   0
         Text            =   "001"
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox txtQuantidade 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
         Height          =   285
         Left            =   1440
         MaxLength       =   7
         TabIndex        =   5
         Text            =   "1,000"
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox txtValorUnitario 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
         Height          =   285
         Left            =   1440
         MaxLength       =   9
         TabIndex        =   6
         Text            =   "1,00"
         Top             =   2520
         Width           =   1335
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Mesa de Destino:"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   720
         Width           =   1245
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   1140
         Width           =   540
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1500
         Width           =   765
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Alíquota:"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   1860
         Width           =   645
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa de Origem:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   420
         Width           =   1200
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Quantidade:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   2220
         Width           =   870
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   2580
         Width           =   405
      End
   End
End
Attribute VB_Name = "frmTransferenciaItens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdFechar_Click()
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
    
    Retorno = Bematech_FIR_TransferenciaItem(txtMesaOrigem, _
    txtCodigo, txtDescricao, txtAliquota, txtQuantidade, _
    txtValorUnitario, AcrescimoDesconto, txtValorDesconto, _
    txtMesaDestino)
    
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Transferência de Itens")
    
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmTransferenciaItens)
End Sub

Private Sub txtAliquota_GotFocus()
    Call DestacaTexto(txtAliquota)
End Sub

Private Sub txtCodigo_GotFocus()
    Call DestacaTexto(txtCodigo)
End Sub


Private Sub txtDescricao_GotFocus()
    Call DestacaTexto(txtDescricao)
End Sub

Private Sub txtMesaDestino_GotFocus()
    Call DestacaTexto(txtMesaDestino)
End Sub


Private Sub txtMesaOrigem_GotFocus()
    Call DestacaTexto(txtMesaOrigem)
End Sub


Private Sub txtQuantidade_GotFocus()
    Call DestacaTexto(txtQuantidade)
End Sub


Private Sub txtValorDesconto_GotFocus()
    Call DestacaTexto(txtValorDesconto)
End Sub


Private Sub txtValorUnitario_GotFocus()
    Call DestacaTexto(txtValorUnitario)
End Sub
