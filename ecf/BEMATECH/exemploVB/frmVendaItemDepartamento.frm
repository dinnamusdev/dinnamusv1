VERSION 5.00
Begin VB.Form frmVendaItemDepartamento 
   Caption         =   "Venda de Item com Departamento"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   7455
   StartUpPosition =   3  'Windows Default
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
      TabIndex        =   11
      Top             =   120
      Width           =   7215
      Begin VB.TextBox txtAliquota 
         Height          =   285
         Left            =   2040
         MaxLength       =   4
         TabIndex        =   21
         Text            =   "FF"
         Top             =   1080
         Width           =   615
      End
      Begin VB.TextBox txtValorUnitario 
         Height          =   285
         Left            =   2040
         MaxLength       =   10
         TabIndex        =   3
         Text            =   "0,100"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtIndiceDepartamento 
         Height          =   285
         Left            =   2040
         MaxLength       =   2
         TabIndex        =   4
         Text            =   "01"
         Top             =   2160
         Width           =   375
      End
      Begin VB.TextBox txtUnidadeMedida 
         Height          =   285
         Left            =   2040
         MaxLength       =   2
         TabIndex        =   5
         Text            =   "Kg"
         Top             =   2520
         Width           =   375
      End
      Begin VB.TextBox txtQtde 
         Height          =   285
         Left            =   2040
         MaxLength       =   8
         TabIndex        =   2
         Text            =   "1,000"
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox txtDescricao 
         Height          =   285
         Left            =   2040
         MaxLength       =   200
         TabIndex        =   1
         Text            =   "Venda de item com departamento e descricao do produto até 200 caracteres"
         Top             =   720
         Width           =   5055
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   2040
         MaxLength       =   13
         TabIndex        =   0
         Text            =   "00001"
         Top             =   360
         Width           =   1455
      End
      Begin VB.Frame Frame2 
         Caption         =   "Acréscimo ou Desconto por Valor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   3960
         TabIndex        =   12
         Top             =   1680
         Width           =   3135
         Begin VB.OptionButton optAcrescimo 
            Caption         =   "Acréscimo"
            Height          =   255
            Left            =   360
            TabIndex        =   6
            Top             =   360
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optDesconto 
            Caption         =   "Desconto"
            Height          =   255
            Left            =   1800
            TabIndex        =   7
            Top             =   360
            Width           =   1005
         End
         Begin VB.TextBox txtValor 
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
            Left            =   1080
            MaxLength       =   11
            TabIndex        =   8
            Text            =   "0,00"
            Top             =   720
            Width           =   1695
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   480
            TabIndex        =   13
            Top             =   720
            Width           =   405
         End
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Valor :"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   1800
         Width           =   450
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Índice do Departamento:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   2160
         Width           =   1755
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Unidade de Medida:"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   2520
         Width           =   1440
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Quantidade:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   1500
         Width           =   870
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Alíquota:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   1140
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   780
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   420
         Width           =   540
      End
   End
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   6120
      TabIndex        =   10
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4800
      TabIndex        =   9
      Top             =   3360
      Width           =   1215
   End
End
Attribute VB_Name = "frmVendaItemDepartamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Acrescimo As String
Dim Desconto As String

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If optAcrescimo.Value = True Then
        Acrescimo = txtValor
        Desconto = "0"
    Else
        Desconto = txtValor
        Acrescimo = "0"
    End If

    Retorno = Bematech_FI_VendeItemDepartamento(txtCodigo, txtDescricao, _
              txtAliquota, txtValorUnitario, txtQtde, Acrescimo, _
              Desconto, txtIndiceDepartamento, txtUnidadeMedida)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de cupom Fiscal")
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmVendaItemDepartamento)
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

Private Sub txtIndiceDepartamento_GotFocus()
    Call DestacaTexto(txtIndiceDepartamento)
End Sub

Private Sub txtQtde_GotFocus()
    Call DestacaTexto(txtQtde)
End Sub

Private Sub txtUnidadeMedida_GotFocus()
    Call DestacaTexto(txtUnidadeMedida)
End Sub

Private Sub txtValor_GotFocus()
    Call DestacaTexto(txtValor)
End Sub

Private Sub txtValorUnitario_GotFocus()
    Call DestacaTexto(txtValorUnitario)
End Sub
