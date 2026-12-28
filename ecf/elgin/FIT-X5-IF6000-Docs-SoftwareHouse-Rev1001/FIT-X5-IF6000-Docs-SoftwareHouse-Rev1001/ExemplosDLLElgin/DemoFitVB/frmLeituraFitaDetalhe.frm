VERSION 5.00
Begin VB.Form frmLeituraFitaDetalhe 
   Caption         =   "Leitura da Fita Detalhe"
   ClientHeight    =   3870
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   ScaleHeight     =   3870
   ScaleWidth      =   4455
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtDadoFinal 
      BackColor       =   &H80000003&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   6
      Top             =   2040
      Width           =   1095
   End
   Begin VB.TextBox edtDadoInicial 
      BackColor       =   &H80000003&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   5
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton btFormatar 
      Caption         =   "Formatar"
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   3240
      Width           =   975
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   3240
      Width           =   975
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3360
      TabIndex        =   10
      Top             =   3240
      Width           =   975
   End
   Begin VB.TextBox edtUsuario 
      Height          =   375
      Left            =   1920
      TabIndex        =   7
      Text            =   "01"
      Top             =   2520
      Width           =   375
   End
   Begin VB.TextBox edtNomeArquivo 
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Text            =   "FitaDetalhe.txt"
      Top             =   1080
      Width           =   2775
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de leitura:"
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4215
      Begin VB.OptionButton rbCOO 
         Caption         =   "Por COO"
         Height          =   255
         Left            =   2760
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton rbData 
         Caption         =   "Por Data"
         Height          =   255
         Left            =   1440
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton rbCompleta 
         Caption         =   "Completa"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Label lblDadoFinal 
      Caption         =   "dd/mm/aa"
      Height          =   255
      Left            =   2520
      TabIndex        =   16
      Top             =   2280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lblDadoInicial 
      Caption         =   "dd/mm/aa"
      Height          =   255
      Left            =   2520
      TabIndex        =   15
      Top             =   1680
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "Número do Proprietário:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   2640
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Dado Final:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Dado Inicial:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Nome do arquivo:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   1200
      Width           =   1335
   End
End
Attribute VB_Name = "frmLeituraFitaDetalhe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Teste As Boolean
Private Sub btFormatar_Click()
Dim strFormato As String
Dim strDestino As String
Dim iRetorno As Integer

    If (Teste = False) Then
        MsgBox "É necessário fazer a leitura antes de fazer a formatação", vbCritical, "DemoFit32 - Erro"
    Else
        Teste = False
        strDestino = "c:\LeituraMFD.txt"
        strFormato = "0"
        iRetorno = Elgin.FormatoDadosMFD(edtNomeArquivo.Text, strDestino, strFormato, strTipoDownload, edtDadoInicial.Text, edtDadoFinal.Text, edtUsuario.Text)
        TrataRetorno iRetorno
    End If

End Sub

Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    Dim strTipoDownload As String
    
    strTipoDownload = "0"
    If (rbData.Value) Then
        strTipoDownload = "1"
    ElseIf (rbCOO.Value) Then
        strTipoDownload = "2"
    End If
    
    iRetorno = Elgin.LeituraFitaDetalhe(edtNomeArquivo.Text, strTipoDownload, edtDadoInicial.Text, edtDadoFinal.Text, edtUsuario.Text)
    TrataRetorno iRetorno
    Teste = True
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Teste = False
End Sub

Private Sub rbCompleta_Click()
    edtDadoInicial.Enabled = False
    edtDadoInicial.BackColor = vbGrayText
    lblDadoInicial.Visible = False
            
    edtDadoFinal.Enabled = False
    edtDadoFinal.BackColor = vbGrayText
    lblDadoFinal.Visible = False
    
End Sub

Private Sub rbCOO_Click()
    edtDadoInicial.Enabled = True
    edtDadoInicial.BackColor = vbWindowBackground
    lblDadoInicial.Visible = True
    lblDadoInicial.Caption = "000000"
    
    edtDadoFinal.Enabled = True
    edtDadoFinal.BackColor = vbWindowBackground
    lblDadoFinal.Visible = True
    lblDadoFinal.Caption = "000000"
End Sub

Private Sub rbData_Click()
    edtDadoInicial.Enabled = True
    edtDadoInicial.BackColor = vbWindowBackground
    lblDadoInicial.Visible = True
    lblDadoInicial.Caption = "dd/mm/aa"
    
    edtDadoFinal.Enabled = True
    edtDadoFinal.BackColor = vbWindowBackground
    lblDadoFinal.Visible = True
    lblDadoFinal.Caption = "dd/mm/aa"
End Sub
