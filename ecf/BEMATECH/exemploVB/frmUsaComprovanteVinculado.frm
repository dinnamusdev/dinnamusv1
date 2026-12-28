VERSION 5.00
Begin VB.Form frmUsaComprovanteVinculado 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Usa Comprovante não Fiscal Vinculado"
   ClientHeight    =   2385
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5895
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4560
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4560
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Texto a ser Impresso no Comprovante"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   4215
      Begin VB.TextBox txtTexto 
         Height          =   1455
         Left            =   120
         MaxLength       =   618
         MultiLine       =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   3975
      End
   End
End
Attribute VB_Name = "frmUsaComprovanteVinculado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Retorno = Bematech_FI_UsaComprovanteNaoFiscalVinculado(txtTexto)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Comprovante Não Fiscal Vinculado")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmUsaComprovanteVinculado)
End Sub

Private Sub txtTexto_GotFocus()
    Call DestacaTexto(txtTexto)
End Sub
