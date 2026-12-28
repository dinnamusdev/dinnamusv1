VERSION 5.00
Begin VB.Form frmRelatorioGerencial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Emissão de Relatório Gerencial"
   ClientHeight    =   2295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   5685
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   4320
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Texto a ser Impresso"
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
      TabIndex        =   0
      Top             =   120
      Width           =   3975
      Begin VB.TextBox txtTexto 
         Height          =   1455
         Left            =   240
         MaxLength       =   618
         MultiLine       =   -1  'True
         TabIndex        =   1
         Text            =   "frmRelatorioGerencial.frx":0000
         Top             =   360
         Width           =   3495
      End
   End
End
Attribute VB_Name = "frmRelatorioGerencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    If Me.Tag = "GERENCIAL MFD" Then
        'Usa o relatório Gerencial na MFD
        Retorno = Bematech_FI_UsaRelatorioGerencialMFD(txtTexto)
            
    Else
        'Abre o relatório Gerencial
        Retorno = Bematech_FI_RelatorioGerencial(txtTexto)
    End If
    Call VerificaRetornoImpressora("", "", "Relatório Gerencial")
    'Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmRelatorioGerencial)
End Sub

Private Sub txtTexto_GotFocus()
    Call DestacaTexto(txtTexto)
End Sub
