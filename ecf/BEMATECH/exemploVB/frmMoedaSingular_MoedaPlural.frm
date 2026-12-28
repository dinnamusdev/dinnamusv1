VERSION 5.00
Begin VB.Form frmMoedaSingular_MoedaPlural 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1410
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4470
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   4470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3120
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2775
      Begin VB.TextBox txtMoeda 
         Height          =   285
         Left            =   240
         MaxLength       =   22
         TabIndex        =   0
         Top             =   555
         Width           =   2295
      End
      Begin VB.Label lblLabel1 
         AutoSize        =   -1  'True
         Caption         =   "Label1"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   315
         Width           =   480
      End
   End
End
Attribute VB_Name = "frmMoedaSingular_MoedaPlural"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    If Funcao = 1 Then 'Programa moeda singular
        Retorno = Bematech_FI_ProgramaMoedaSingular(txtMoeda)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Programação da Moeda no Singular")
    End If
    
    If Funcao = 2 Then 'Programa moeda plural
        Retorno = Bematech_FI_ProgramaMoedaPlural(txtMoeda)
        Call VerificaRetornoImpressora("", "", "Programação da Moeda no Plural")
    End If
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmMoedaSingular_MoedaPlural)
End Sub


Private Sub txtMoeda_GotFocus()
    Call DestacaTexto(txtMoeda)
End Sub
