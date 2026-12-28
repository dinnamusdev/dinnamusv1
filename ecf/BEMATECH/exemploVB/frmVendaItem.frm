VERSION 5.00
Begin VB.Form frmVendaItem 
   Caption         =   "Venda de Item"
   ClientHeight    =   4155
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6840
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   6840
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4200
      TabIndex        =   9
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   5520
      TabIndex        =   10
      Top             =   3720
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
      Height          =   3375
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   6615
      Begin VB.Frame Frame4 
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   4440
         TabIndex        =   22
         Top             =   1680
         Width           =   2055
         Begin VB.TextBox txtDesconto 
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
            TabIndex        =   8
            Text            =   "0,00"
            Top             =   1080
            Width           =   1335
         End
         Begin VB.OptionButton optDescPercentual 
            Caption         =   "Percentual"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   720
            Width           =   1575
         End
         Begin VB.OptionButton optDescValor 
            Caption         =   "Por valor"
            Height          =   255
            Left            =   120
            TabIndex        =   7
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   23
            Top             =   1140
            Width           =   405
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Valor Unitário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   2280
         TabIndex        =   20
         Top             =   1680
         Width           =   2055
         Begin VB.OptionButton opt2casas 
            Caption         =   "2 casas decimais"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton opt3casas 
            Caption         =   "3 casas decimais"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   720
            Width           =   1575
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
            Left            =   600
            MaxLength       =   29
            TabIndex        =   6
            Text            =   "0,10"
            Top             =   1080
            Width           =   1335
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   21
            Top             =   1140
            Width           =   405
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Quantidade"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   120
         TabIndex        =   18
         Top             =   1680
         Width           =   2055
         Begin VB.TextBox txtQtde 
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
            TabIndex        =   4
            Text            =   "1"
            Top             =   1080
            Width           =   1335
         End
         Begin VB.OptionButton optQtdeFracionaria 
            Caption         =   "Fracionária"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   720
            Width           =   1215
         End
         Begin VB.OptionButton optQtdeInteira 
            Caption         =   "Inteira"
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Qtde:"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   1140
            Width           =   390
         End
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1080
         MaxLength       =   13
         TabIndex        =   0
         Text            =   "00001"
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox txtDescricao 
         Height          =   285
         Left            =   1080
         MaxLength       =   29
         TabIndex        =   1
         Text            =   "Produto de Teste"
         Top             =   720
         Width           =   3735
      End
      Begin VB.TextBox txtAliquota 
         Height          =   285
         Left            =   1080
         MaxLength       =   4
         TabIndex        =   2
         Text            =   "FF"
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   420
         Width           =   540
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   780
         Width           =   765
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Alíquota:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   1140
         Width           =   645
      End
   End
End
Attribute VB_Name = "frmVendaItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim TipoQuantidade As String
Dim TipoDesconto As String
Dim CasasDecimais As Integer


Private Sub Form_Load()
    Call CentralizaJanela(Me)
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()

    'Verifica se a quantidade é inteira ou fracionária
    If optQtdeInteira = True Then
        TipoQuantidade = "I" 'inteira
    Else
        TipoQuantidade = "F" 'fracionária
    End If
    
    'Verifica se o valor unitário é com 2 ou 3 casas decimais
    If opt2casas = True Then
        CasasDecimais = 2
    Else
        CasasDecimais = 3
    End If
    
    'Verifica se o desconto é por valor ou por percentual
    If optDescValor = True Then
        TipoDesconto = "$" 'valor
    Else
        TipoDesconto = "%" 'percentual
    End If
    
    Retorno = Bematech_FI_VendeItem(txtCodigo, txtDescricao, _
              txtAliquota, TipoQuantidade, txtQtde, CasasDecimais, _
              txtValorUnitario, TipoDesconto, txtDesconto)

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal")
 
End Sub

Private Sub txtAliquota_GotFocus()
    Call DestacaTexto(txtAliquota)
End Sub

Private Sub txtCodigo_GotFocus()
    Call DestacaTexto(txtCodigo)
End Sub


Private Sub txtDesconto_GotFocus()
    Call DestacaTexto(txtDesconto)
End Sub

Private Sub txtDescricao_GotFocus()
    Call DestacaTexto(txtDescricao)
End Sub

Private Sub txtQtde_GotFocus()
    Call DestacaTexto(txtQtde)
End Sub

Private Sub txtValorUnitario_GotFocus()
    Call DestacaTexto(txtValorUnitario)
End Sub
