VERSION 5.00
Begin VB.Form frmConferenciaMesa 
   Caption         =   "Abre Conferência de Mesa"
   ClientHeight    =   3345
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4830
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3345
   ScaleWidth      =   4830
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3480
      TabIndex        =   5
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   4575
      Begin VB.TextBox txtMesa 
         Height          =   285
         Left            =   720
         TabIndex        =   0
         Text            =   "001"
         Top             =   360
         Width           =   615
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
         Height          =   1575
         Left            =   240
         TabIndex        =   10
         Top             =   840
         Width           =   1935
         Begin VB.OptionButton optDesconto 
            Caption         =   "Desconto"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   840
            Width           =   1035
         End
         Begin VB.OptionButton optAcrescimo 
            Caption         =   "Acréscimo"
            Height          =   255
            Left            =   120
            TabIndex        =   1
            Top             =   360
            Value           =   -1  'True
            Width           =   1110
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
         Height          =   1575
         Left            =   2280
         TabIndex        =   7
         Top             =   840
         Width           =   2055
         Begin VB.TextBox txtValorDesconto 
            Height          =   285
            Left            =   600
            TabIndex        =   3
            Text            =   "0,00"
            Top             =   1080
            Width           =   1335
         End
         Begin VB.OptionButton optPercentual 
            Caption         =   "Percentual"
            Height          =   255
            Left            =   120
            TabIndex        =   8
            Top             =   720
            Width           =   1110
         End
         Begin VB.OptionButton optPorValor 
            Caption         =   "Por valor"
            Height          =   255
            Left            =   120
            TabIndex        =   2
            Top             =   360
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Valor:"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   1080
            Width           =   405
         End
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Mesa:"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   420
         Width           =   435
      End
   End
End
Attribute VB_Name = "frmConferenciaMesa"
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

    Retorno = Bematech_FIR_ConferenciaMesa(txtMesa, FlagAcrescimoDesconto, TipoAcrescimoDesconto, txtValorDesconto)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Conferência de Mesa")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmConferenciaMesa)
End Sub


Private Sub txtMesa_GotFocus()
    Call DestacaTexto(txtMesa)
End Sub


Private Sub txtValorDesconto_GotFocus()
    Call DestacaTexto(txtValorDesconto)
End Sub
