VERSION 5.00
Begin VB.Form frmProgramaFormaPagamentoMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Programa Forma de Pagamento"
   ClientHeight    =   2115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   4455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3120
      TabIndex        =   6
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3120
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2775
      Begin VB.OptionButton Option1 
         Caption         =   "Não permite operação TEF"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   1320
         Width           =   2295
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Permite operação TEF"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Value           =   -1  'True
         Width           =   2295
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   1080
         MaxLength       =   16
         TabIndex        =   2
         Text            =   "Cartão"
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         Height          =   195
         Left            =   120
         TabIndex        =   1
         Top             =   405
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmProgramaFormaPagamentoMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim Flag As String
    
    If Option1(0).Value = True Then
        Flag = "1" 'permite operacao TEF
    Else
        Flag = "0" 'nao permite operacao TEF
    End If
    
    Retorno = Bematech_FI_ProgramaFormaPagamentoMFD(Text1, Flag)
    Call VerificaRetornoImpressora("", "", "Programação de Forma de Pagamento")
End Sub

Private Sub Form_Load()
    CentralizaJanela frmProgramaFormaPagamentoMFD
End Sub

Private Sub Text1_GotFocus()
    DestacaTexto Text1
End Sub
