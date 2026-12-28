VERSION 5.00
Begin VB.Form frmStatusCNFs 
   Caption         =   "Status dos comprovantes não fiscais"
   ClientHeight    =   4875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5205
   LinkTopic       =   "Form1"
   ScaleHeight     =   4875
   ScaleWidth      =   5205
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtVendasNFs 
      BackColor       =   &H80000011&
      Height          =   1695
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   600
      Width           =   4695
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2880
      TabIndex        =   8
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   840
      TabIndex        =   7
      Top             =   4200
      Width           =   1455
   End
   Begin VB.TextBox edtCancelados 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   3000
      TabIndex        =   6
      Top             =   3480
      Width           =   1935
   End
   Begin VB.TextBox edtDescontos 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   3000
      Width           =   1935
   End
   Begin VB.TextBox edtAcrescimos 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   2520
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "Montante dos Cancelados: R$"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   3600
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "Montante dos descontos: R$"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   3120
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "Montante dos acréscimos: R$"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   2640
      Width           =   2175
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Montante das Vendas Não Fiscais:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   2475
   End
End
Attribute VB_Name = "frmStatusCNFs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim iTamanho As Integer
    Dim i As Integer
    Dim iIni As Integer
    Dim iTam As Integer
    Dim strValorTotalNFs As String
    Dim strValorDescontos As String
    Dim strValorAcrescimos As String
    Dim strValorCancelados As String
    Dim strAux As String
    
    strValorTotalNFs = Space(210)
    strValorDescontos = Space(14)
    strValorAcrescimos = Space(14)
    strValorCancelados = Space(14)
    
    iRetorno = Elgin.VerificaStatusCNFs(strValorTotalNFs, strValorAcrescimos, strValorDescontos, strValorCancelados)
    
    iTamanho = Len(strValorTotalNFs)
    iIni = 14
    iTam = 14
    iTamanho = Int(iTamanho / iTam)
    
    For i = 0 To iTamanho - 1
      strAux = strAux + Mid(strValorTotalNFs, (iIni - 13), iTam) + " , "
      iIni = iIni + 14
    Next
    
    edtVendasNFs.Text = strAux
    edtAcrescimos.Text = strValorAcrescimos
    edtDescontos.Text = strValorDescontos
    edtCancelados.Text = strValorCancelados
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
