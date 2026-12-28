VERSION 5.00
Begin VB.Form frmRelatorioGerencial 
   Caption         =   "Relatório Gerencial"
   ClientHeight    =   6885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   LinkTopic       =   "Form1"
   ScaleHeight     =   6885
   ScaleWidth      =   5400
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3840
      TabIndex        =   10
      Top             =   6240
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      Caption         =   "Fecha Relatório Gerencial"
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   5040
      Width           =   5055
      Begin VB.CommandButton btnFechar 
         Caption         =   "Fechar"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Usa Relatório Gerencial"
      Height          =   2895
      Left            =   120
      TabIndex        =   1
      Top             =   1800
      Width           =   5055
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Imprimir"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   2400
         Width           =   1335
      End
      Begin VB.TextBox edtTexto 
         Height          =   1575
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   7
         Text            =   "frmRelatorioGerencial.frx":0000
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label2 
         Caption         =   "Texto:"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Abre Relatório Gerencial"
      Height          =   1575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5055
      Begin VB.CommandButton btnAbrir 
         Caption         =   "Abrir"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox edtCodigo 
         Height          =   375
         Left            =   720
         TabIndex        =   5
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Código:"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmRelatorioGerencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAbrir_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.AbreRelatorioGerencial(edtCodigo.Text)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnFechar_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.FechaRelatorioGerencial
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    iRetorno = Elgin.UsaRelatorioGerencial(edtTexto.Text)
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
