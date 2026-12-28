VERSION 5.00
Begin VB.Form frmLeituraMemoriaReducao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Leitura da Memoria Fiscal pela Serial Por Redução Z"
   ClientHeight    =   1290
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5160
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   5160
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtReducaoFinal 
      Height          =   285
      Left            =   2520
      MaxLength       =   4
      TabIndex        =   1
      Top             =   810
      Width           =   540
   End
   Begin VB.TextBox txtReducaoInicial 
      Height          =   285
      Left            =   2520
      MaxLength       =   4
      TabIndex        =   0
      Top             =   240
      Width           =   540
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3720
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3720
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Número da Redução Z Inicial:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   2130
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Número da Redução Z Final:"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   795
      Width           =   2055
   End
End
Attribute VB_Name = "frmLeituraMemoriaReducao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Screen.MousePointer = vbHourglass
    
    If Funcao = 1 Then 'Leitura Memoria Fiscal Reducao
        Retorno = Bematech_FI_LeituraMemoriaFiscalReducao(txtReducaoInicial, txtReducaoFinal)
        If VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal por Redução") Then
            Call ExibeArquivoRetorno
        End If
    End If
    
    If Funcao = 2 Then 'Leitura Memoria Fiscal Serial Reducao
        Retorno = Bematech_FI_LeituraMemoriaFiscalSerialReducao(txtReducaoInicial, txtReducaoFinal)
        If VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal pela Serial por Redução") Then
            Call ExibeArquivoRetorno
        End If
        
    End If
    
    Screen.MousePointer = vbNormal
    
    If Retorno = 1 Then
        Unload Me
    End If
    
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmLeituraMemoriaReducao)
    txtReducaoInicial.Text = "0001"
    txtReducaoFinal.Text = "0005"

End Sub


Private Sub txtReducaoFinal_GotFocus()
    Call DestacaTexto(txtReducaoFinal)
End Sub


Private Sub txtReducaoInicial_GotFocus()
    Call DestacaTexto(txtReducaoInicial)
End Sub
