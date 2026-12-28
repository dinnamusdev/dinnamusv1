VERSION 5.00
Begin VB.Form frmStatusEstadoFiscal 
   Caption         =   "Estado Fiscal"
   ClientHeight    =   3585
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3975
   LinkTopic       =   "Form1"
   ScaleHeight     =   3585
   ScaleWidth      =   3975
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2280
      TabIndex        =   8
      Top             =   3000
      Width           =   1455
   End
   Begin VB.CommandButton btnCapturar 
      Caption         =   "Capturar"
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   3000
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "Estado Fiscal"
      Height          =   2655
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3735
      Begin VB.CheckBox chkCNFAberto 
         Caption         =   "Comprovante não fiscal aberto"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   2160
         Width           =   3135
      End
      Begin VB.CheckBox chkCCD 
         Caption         =   "Comprovante de crédito ou débito"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1800
         Width           =   3375
      End
      Begin VB.CheckBox chkRelatorioGerencialAberto 
         Caption         =   "Relatório gerêncial aberto"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   1440
         Width           =   3255
      End
      Begin VB.CheckBox chkTotalizandoCupom 
         Caption         =   "Totalizando Cupom"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   3255
      End
      Begin VB.CheckBox chkPermiteCancelamento 
         Caption         =   "Permite cancelamento do CNF"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   3375
      End
      Begin VB.CheckBox chkEstornoCCD 
         Caption         =   "Estorno de comprovente de crédito débito"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3375
      End
   End
End
Attribute VB_Name = "frmStatusEstadoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturar_Click()
    Dim iResposta As Integer
    Dim iStatus As Integer
    
    chkCCD.Value = 0
    chkCNFAberto.Value = 0
    chkEstornoCCD.Value = 0
    chkPermiteCancelamento.Value = 0
    chkRelatorioGerencialAberto.Value = 0
    chkTotalizandoCupom.Value = 0
    
    
        
    iResposta = Elgin.StatusEstendido(iStatus)
    
    If ((iStatus And 1) = 1) Then
        chkCNFAberto.Value = 1
    End If
    
    If ((iStatus And 2) = 1) Then
        chkCCD.Value = 1
    End If
    
    If ((iStatus And 4) = 4) Then
        chkRelatorioGerencialAberto.Value = 1
    End If
    
    If ((iStatus And 8) = 8) Then
        chkTotalizandoCupom.Value = 1
    End If
        
    If ((iStatus And 32) = 32) Then
        chkPermiteCancelamento.Value = 1
    End If
    
    If ((iStatus And 64) = 64) Then
        chkEstornoCCD.Value = 1
    End If
    
    TrataRetorno (iResposta)
    
        
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
