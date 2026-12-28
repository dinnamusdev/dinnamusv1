VERSION 5.00
Begin VB.Form frmDepartamentoTotalizador 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1695
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1695
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Height          =   1395
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   3135
      Begin VB.TextBox txtIndice 
         Height          =   285
         Left            =   1440
         MaxLength       =   2
         TabIndex        =   0
         Top             =   360
         Width           =   375
      End
      Begin VB.TextBox txtDescricao 
         Height          =   285
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   1
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label lblIndice 
         AutoSize        =   -1  'True
         Caption         =   "Índice:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   480
      End
      Begin VB.Label lblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "label:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   840
         Width           =   375
      End
   End
End
Attribute VB_Name = "frmDepartamentoTotalizador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If Funcao = 1 Then 'Cadastro de Departamento
        If txtIndice = "" Then
            MsgBox "Você têm que informar um Índice para o Departamento.", vbOKOnly + vbExclamation, "Programação de Departamentos"
            txtIndice.SetFocus
            Exit Sub
        End If
        
        Retorno = Bematech_FI_NomeiaDepartamento(CInt(txtIndice), txtDescricao)
        Call VerificaRetornoImpressora("", "", "Programação de Departamentos")
    
    ElseIf Funcao = 2 Then 'Cadastro de Totalizadores ñao Sujeito ao ICMS
        If txtIndice = "" Then
            MsgBox "Você têm que informar um Índice para o Totalizador.", vbOKOnly + vbExclamation, "Programação de Totalizador Não Sujeito ao ICMS"
            txtIndice.SetFocus
            Exit Sub
        End If
        Retorno = Bematech_FI_NomeiaTotalizadorNaoSujeitoIcms(CInt(txtIndice), txtDescricao)
        Call VerificaRetornoImpressora("", "", "Programação de Totalizador Não Sujeito ao ICMS")
    
    ElseIf Funcao = 3 Then 'nomeia relatório gerencial na MFD
        If txtIndice = "" Then
            MsgBox "Você têm que informar um índice para o relatório.", vbOKOnly + vbExclamation, "Programação de Relatório Gerencial"
            txtIndice.SetFocus
            Exit Sub
        End If
        Retorno = Bematech_FI_NomeiaRelatorioGerencialMFD(CInt(txtIndice), txtDescricao)
        Call VerificaRetornoImpressora("", "", "Programação de Relatório Gerencial")
    
    ElseIf Funcao = 4 Then 'autenticacao na MFD
        If txtIndice = "" Then
            MsgBox "Você têm que informar o avanço de linhas.", vbOKOnly + vbExclamation, "Autenticação"
            txtIndice.SetFocus
            Exit Sub
        End If
        Retorno = Bematech_FI_AutenticacaoMFD(txtIndice, txtDescricao)
        Call VerificaRetornoImpressora("", "", "Autenticação")
    End If
    
    txtIndice.Text = ""
    txtDescricao.Text = ""
    txtIndice.SetFocus
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmDepartamentoTotalizador)
End Sub


Private Sub txtDescricao_GotFocus()
    Call DestacaTexto(txtDescricao)
End Sub

Private Sub txtIndice_GotFocus()
    Call DestacaTexto(txtIndice)
End Sub
