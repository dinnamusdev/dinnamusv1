VERSION 5.00
Begin VB.Form frmStatusIndicadores 
   Caption         =   "Leitura de Indicadores"
   ClientHeight    =   6645
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3855
   LinkTopic       =   "Form1"
   ScaleHeight     =   6645
   ScaleWidth      =   3855
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2640
      TabIndex        =   17
      Top             =   6120
      Width           =   1095
   End
   Begin VB.CommandButton btnLer 
      Caption         =   "Ler"
      Height          =   375
      Left            =   120
      TabIndex        =   16
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Indicadores ECF"
      Height          =   5775
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3615
      Begin VB.CheckBox cbMFDEsgotada 
         Caption         =   "MFD Esgotada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   5400
         Width           =   2415
      End
      Begin VB.CheckBox cbImpressorEmLinha 
         Caption         =   "Impressora em linha"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   5040
         Width           =   2535
      End
      Begin VB.CheckBox cbClicheOk 
         Caption         =   "Clichê carregado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   4680
         Width           =   2535
      End
      Begin VB.CheckBox cbInscricoesOk 
         Caption         =   "Inscrições carregadas"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   4320
         Width           =   3135
      End
      Begin VB.CheckBox cbDocumentoAberto 
         Caption         =   "Documento aberto"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   3960
         Width           =   3135
      End
      Begin VB.CheckBox cbMecanismoDesconfigurado 
         Caption         =   "Mecanismo impressor não configurado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   3600
         Width           =   3135
      End
      Begin VB.CheckBox cbSemPapel 
         Caption         =   "Sem papel "
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   3240
         Width           =   3135
      End
      Begin VB.CheckBox cbReducaoPendente 
         Caption         =   "Redução Z Pendente"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   2880
         Width           =   3255
      End
      Begin VB.CheckBox cbDiaAberto 
         Caption         =   "Dia Aberto"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   2520
         Width           =   3015
      End
      Begin VB.CheckBox cbDiaFechado 
         Caption         =   "Dia Fechado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   2160
         Width           =   3255
      End
      Begin VB.CheckBox cbMFNaoEncontrada 
         Caption         =   "Memória Fiscal Não Encontrada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1800
         Width           =   3015
      End
      Begin VB.CheckBox cbRelogioInconsistente 
         Caption         =   "Relógio Inconsistente"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   1440
         Width           =   2175
      End
      Begin VB.CheckBox cbRAMInconsistente 
         Caption         =   "RAM Inconsistente"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   2535
      End
      Begin VB.CheckBox cbMFDNaoEncontrada 
         Caption         =   "MFD Não Encontrada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   2535
      End
      Begin VB.CheckBox cbMIT 
         Caption         =   "Equipamento em Intervenção Técnica"
         Enabled         =   0   'False
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3255
      End
   End
End
Attribute VB_Name = "frmStatusIndicadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLer_Click()
    Dim iRetorno As Integer
    Dim bMIT, bSemMFD, bRAM, bRelogio, bSemMF, bDiaFechado As Boolean
    Dim bDiaAberto, bReducaoPendente, bSemPapel, bMecanismo As Boolean
    Dim bDocAberto, bInscricoes, bCliche, bEmLinha, bMFDEsgotada As Boolean
    
    iRetorno = Elgin.LeIndicadores(bMIT, bSemMFD, bRAM, bRelogio, bSemMF, _
                bDiaFechado, bDiaAberto, bReducaoPendente, bSemPapel, _
                bMecanismo, bDocAberto, bInscricoes, bCliche, bEmLinha, _
                bMFDEsgotada)
                
    If (bMIT) Then
        cbMIT.Value = 1
    End If
    
    If (bSemMFD) Then
        cbMFDNaoEncontrada = 1
    End If
    
    If (bRAM) Then
        cbRAMInconsistente = 1
    End If
        
    If (bRelogio) Then
        cbRelogioInconsistente = 1
    End If
    
    If (bSemMF) Then
        cbMFNaoEncontrada = 1
    End If
    
    If (bDiaFechado) Then
        cbDiaFechado = 1
    End If
    
    If (bDiaAberto) Then
        cbDiaAberto = 1
    End If
    
    If (bReducaoPendente) Then
        cbReducaoPendente = 1
    End If
    
    If (bSemPapel) Then
        cbSemPapel = 1
    End If
    
    If (bMecanismo) Then
        cbMecanismoDesconfigurado = 1
    End If
    
    If (bDocAberto) Then
        cbDocumentoAberto = 1
    End If
    
    If (bInscricoes) Then
        cbInscricoesOk = 1
    End If
    
    If (bCliche) Then
        cbClicheOk = 1
    End If
    
    If (bEmLinha) Then
        cbImpressorEmLinha = 1
    End If
    
    If (bMFDEsgotada) Then
        cbMFDEsgotada = 1
    End If
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
