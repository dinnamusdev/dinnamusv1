VERSION 5.00
Begin VB.Form frmLeituraMemoriaData 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1335
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1335
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtDataFinal 
      Height          =   285
      Left            =   1200
      TabIndex        =   1
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtDataInicial 
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3120
      TabIndex        =   3
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3120
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Data Final:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   795
      Width           =   765
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Data Inicial:"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   840
   End
End
Attribute VB_Name = "frmLeituraMemoriaData"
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
    
    If Funcao = 1 Then 'Leitura Memoria Fiscal Data
        Retorno = Bematech_FI_LeituraMemoriaFiscalData(txtDataInicial, txtDataFinal)
    
    ElseIf Funcao = 2 Then 'Leitura Memoria Fiscal Serial Data
        Retorno = Bematech_FI_LeituraMemoriaFiscalSerialData(txtDataInicial, txtDataFinal)
        If VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal pela Serial por Data") Then
            Call ExibeArquivoRetorno
        End If
    
    ElseIf Funcao = 3 Then 'Leitura de dados para geração do sintegra
        Retorno = Bematech_FI_DadosSintegra(txtDataInicial, txtDataFinal)
        If VerificaRetornoImpressora("", "", "Dados Sintegra") Then
            Call ExibeArquivoRetorno
        End If
    
    End If
    
    Screen.MousePointer = vbNormal
    
    If Retorno = 1 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(Me)
    txtDataInicial.Text = Format(Date, "dd/mm/yyyy")
    txtDataFinal.Text = txtDataInicial
    
End Sub

Private Sub txtDataFinal_GotFocus()
    Call DestacaTexto(txtDataFinal)
End Sub



Private Sub txtDataInicial_GotFocus()
    Call DestacaTexto(txtDataInicial)
End Sub
