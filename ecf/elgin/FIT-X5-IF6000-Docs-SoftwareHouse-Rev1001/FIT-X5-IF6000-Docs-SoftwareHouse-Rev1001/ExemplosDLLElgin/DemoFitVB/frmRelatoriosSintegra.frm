VERSION 5.00
Begin VB.Form frmRelatoriosSintegra 
   Caption         =   "Relatórios Sintegra"
   ClientHeight    =   1785
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5535
   LinkTopic       =   "Form1"
   ScaleHeight     =   1785
   ScaleWidth      =   5535
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   4200
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton btnVisualizar 
      Caption         =   "Visualizar Arquivo"
      Height          =   375
      Left            =   1920
      TabIndex        =   5
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton btnGerar 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipos de relatórios"
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin VB.OptionButton rbTipoMestre 
         Caption         =   "Tipo 60 Mestre"
         Height          =   255
         Left            =   3480
         TabIndex        =   3
         Top             =   360
         Width           =   1575
      End
      Begin VB.OptionButton rbTipoAnalitico 
         Caption         =   "Tipo Analítico"
         Height          =   255
         Left            =   2040
         TabIndex        =   2
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton rbRegistroTipo60 
         Caption         =   "Registros Tipo 60"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmRelatoriosSintegra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnGerar_Click()
  Dim iRetorno As Integer
  
  If (rbRegistroTipo60.Value = True) Then
    iRetorno = Elgin.RegistrosTipo60()
  ElseIf (rbTipoAnalitico.Value = True) Then
    iRetorno = Elgin.RelatorioTipo60Analitico()
  ElseIf (rbTipoMestre.Value = True) Then
    iRetorno = Elgin.RelatorioTipo60Mestre()
  End If
     
  TrataRetorno (iRetorno)
  
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub btnVisualizar_Click()
    Shell "notepad c:\retorno.txt", vbNormalFocus
End Sub
