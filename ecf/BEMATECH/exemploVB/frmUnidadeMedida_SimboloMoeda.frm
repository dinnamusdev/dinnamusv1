VERSION 5.00
Begin VB.Form frmUnidadeMedida_SimboloMoeda 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Utilização da Unidade de Medida"
   ClientHeight    =   1410
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3975
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   3975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      CausesValidation=   0   'False
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Default         =   -1  'True
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2175
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1680
         MaxLength       =   2
         TabIndex        =   0
         Top             =   480
         Width           =   375
      End
      Begin VB.Label lblLabel1 
         AutoSize        =   -1  'True
         Caption         =   "label 1"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   465
      End
   End
End
Attribute VB_Name = "frmUnidadeMedida_SimboloMoeda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    If Funcao = 1 Then 'Utilizaçao da unidade de medida na venda de item
        Retorno = Bematech_FI_UsaUnidadeMedida(Text1)
        'Função que analisa o retorno da impressora
        Call VerificaRetornoImpressora("", "", "Utilização da Unidade de Medida")
    End If
    
    If Funcao = 2 Then 'Alteração do símbolo da moeda
        Retorno = Bematech_FI_AlteraSimboloMoeda(Text1)
        Call VerificaRetornoImpressora("", "", "Alteração do Símbolo da Moeda")
    End If
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmUnidadeMedida_SimboloMoeda)
End Sub

Private Sub Text1_GotFocus()
    Call DestacaTexto(Text1)
End Sub
