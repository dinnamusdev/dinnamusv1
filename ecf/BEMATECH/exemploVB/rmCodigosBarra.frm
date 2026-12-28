VERSION 5.00
Begin VB.Form frmCodigoBarra 
   Caption         =   "Codigos de Barra"
   ClientHeight    =   4830
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8445
   LinkTopic       =   "Form1"
   ScaleHeight     =   4830
   ScaleWidth      =   8445
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6960
      TabIndex        =   17
      Top             =   4200
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   375
      Left            =   5760
      TabIndex        =   16
      Top             =   4200
      Width           =   1095
   End
   Begin VB.TextBox TextCodigo 
      Height          =   495
      Left            =   1320
      TabIndex        =   14
      Text            =   "123456"
      Top             =   3240
      Width           =   5775
   End
   Begin VB.Frame Frame1 
      Caption         =   "Setup"
      Height          =   2175
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   7935
      Begin VB.TextBox TextCorrecao 
         Height          =   375
         Left            =   4680
         TabIndex        =   20
         Text            =   "6"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox TextColunas 
         Height          =   375
         Left            =   4680
         TabIndex        =   19
         Text            =   "15"
         Top             =   780
         Width           =   615
      End
      Begin VB.TextBox TextFonte 
         Height          =   375
         Left            =   4680
         TabIndex        =   18
         Text            =   "0"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox TextMargem 
         Height          =   375
         Left            =   1320
         TabIndex        =   13
         Text            =   "0"
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox TextPosicao 
         Height          =   375
         Left            =   1320
         TabIndex        =   12
         Text            =   "0"
         Top             =   1210
         Width           =   735
      End
      Begin VB.TextBox TextLargura 
         Height          =   375
         Left            =   1320
         TabIndex        =   11
         Text            =   "1"
         Top             =   740
         Width           =   735
      End
      Begin VB.TextBox TextAltura 
         Height          =   405
         Left            =   1320
         TabIndex        =   10
         Text            =   "162"
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label9 
         Caption         =   "Correção caracteres"
         Height          =   375
         Left            =   3000
         TabIndex        =   9
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "Colunas"
         Height          =   375
         Left            =   3000
         TabIndex        =   8
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "Fonte"
         Height          =   375
         Left            =   3000
         TabIndex        =   7
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Margem"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Posicao Texto"
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   1280
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Largura"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   760
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Altura"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.ComboBox ComboCodigos 
      Height          =   315
      Index           =   1
      ItemData        =   "rmCodigosBarra.frx":0000
      Left            =   960
      List            =   "rmCodigosBarra.frx":002B
      TabIndex        =   1
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Label7 
      Caption         =   "Texto"
      Height          =   375
      Left            =   240
      TabIndex        =   15
      Top             =   3360
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Codigo"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   735
   End
End
Attribute VB_Name = "frmCodigoBarra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    
    
    Retorno = Bematech_FI_TerminaFechamentoCupomCodigoBarrasMFD( _
                        TextCodigo.Text, ComboCodigos.Item(1).Text, TextCodigo.Text, _
                        CInt(TextAltura.Text), CInt(TextLargura.Text), _
                        CInt(TextPosicao.Text), CInt(TextFonte.Text), _
                        CInt(TextMargem.Text), CInt(TextCorrecao.Text), _
                        CInt(TextColunas.Text))
    
    
  Call VerificaRetornoImpressora("", "", "Termino do cupom - codigo barras")
  Unload Me
     


End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()

ComboCodigos.Item(1).ListIndex = 1


End Sub
