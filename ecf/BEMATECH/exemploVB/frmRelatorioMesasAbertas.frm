VERSION 5.00
Begin VB.Form frmRelatorioMesasAbertas 
   Caption         =   "Relatório de Mesas em Aberto"
   ClientHeight    =   1395
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1395
   ScaleWidth      =   4095
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo do Relatório"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1125
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2415
      Begin VB.OptionButton optCompleto 
         Caption         =   "Completo"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton optParcial 
         Caption         =   "Parcial"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmRelatorioMesasAbertas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim TipoRelatorio As Integer
    
    If optParcial.Value = True Then
        TipoRelatorio = 0
    Else
        TipoRelatorio = 1
    End If
    
    Retorno = Bematech_FIR_RelatorioMesasAbertas(TipoRelatorio)
    Call VerificaRetornoImpressora("", "", "Relatório de Mesas em Aberto")
    
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmRelatorioMesasAbertas)
End Sub
    
