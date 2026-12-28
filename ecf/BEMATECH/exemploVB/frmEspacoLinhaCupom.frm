VERSION 5.00
Begin VB.Form frmEspacoLinhaCupom 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1680
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   5250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3360
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   2
      Top             =   840
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   915
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Visible         =   0   'False
      Width           =   2295
      Begin VB.TextBox txtNumero 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lblTexto 
         AutoSize        =   -1  'True
         Caption         =   "label"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   375
         Width           =   330
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Visible         =   0   'False
      Width           =   2535
      Begin VB.OptionButton optDesativa 
         Caption         =   "Desativa"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton optAtiva 
         Caption         =   "Ativa"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmEspacoLinhaCupom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    If Funcao = 1 Then 'Linhas entre cupons
        If txtNumero = "" Then
            MsgBox "Você tem que informar o número de linhas.", vbOKOnly + vbExclamation, "Programação de Linhas Entre Cupons"
            txtNumero.SetFocus
            Exit Sub
        End If
        
        Retorno = Bematech_FI_LinhasEntreCupons(CInt(txtNumero))
        Call VerificaRetornoImpressora("", "", "Programação de Linhas Entre Cupons")
    End If
    
    If Funcao = 2 Then 'Espaço entre linhas
        If txtNumero = "" Then
            MsgBox "Você tem que informar o número de Espaços.", vbOKOnly + vbExclamation, "Programação de Espaços Entre Linhas"
            txtNumero.SetFocus
            Exit Sub
        End If
        
        Retorno = Bematech_FI_EspacoEntreLinhas(txtNumero)
        Call VerificaRetornoImpressora("", "", "Programação de Espaço Entre Linhas")
    End If
    
    If Funcao = 4 Then 'Alinhamento Descrição do Item a Esquerda
    
       If optAtiva.Value = True Then
          Retorno = Bematech_FI_AtivaDesativaAlinhamentoEsquerdaMFD(1)
       Else
          Retorno = Bematech_FI_AtivaDesativaAlinhamentoEsquerdaMFD(0)
       End If
       
       Call VerificaRetornoImpressora("", "", "Programa Alinhamento Descrição do Item")
    End If
    
    If Funcao = 5 Then 'Travamento da Tecla ON-LINE
    
       If optAtiva.Value = True Then
          Retorno = Bematech_FI_AtivaDesativaTratamentoONOFFLineMFD(1)
       Else
          Retorno = Bematech_FI_AtivaDesativaTratamentoONOFFLineMFD(0)
       End If
       
       Call VerificaRetornoImpressora("", "", "Travamento Tecla ON-LINE")
    End If
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmEspacoLinhaCupom)
End Sub

Private Sub txtNumero_GotFocus()
    Call DestacaTexto(txtNumero)
End Sub
