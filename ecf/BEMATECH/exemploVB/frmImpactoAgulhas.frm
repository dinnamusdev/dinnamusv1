VERSION 5.00
Begin VB.Form frmImpactoAgulhas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Programação da Força de Impacto das Agulhas"
   ClientHeight    =   1530
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1530
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Impacto das Agulhas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1035
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   3015
      Begin VB.OptionButton optForte 
         Caption         =   "Forte"
         Height          =   255
         Left            =   2130
         TabIndex        =   5
         Top             =   480
         Width           =   735
      End
      Begin VB.OptionButton optMedio 
         Caption         =   "Médio"
         Height          =   255
         Left            =   1170
         TabIndex        =   4
         Top             =   480
         Width           =   735
      End
      Begin VB.OptionButton optFraco 
         Caption         =   "Fraco"
         Height          =   255
         Left            =   210
         TabIndex        =   0
         Top             =   480
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3345
      TabIndex        =   2
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3345
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmImpactoAgulhas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim ForcaImpacto As Integer
    
    If optFraco = True Then
        ForcaImpacto = 1
    
    ElseIf optMedio = True Then
        ForcaImpacto = 2
    Else
        ForcaImpacto = 3
    End If
            
        Retorno = Bematech_FI_ForcaImpactoAgulhas(ForcaImpacto)
        Call VerificaRetornoImpressora("", "", "Programação da Força de impacto das Agulhas")
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmImpactoAgulhas)
End Sub
