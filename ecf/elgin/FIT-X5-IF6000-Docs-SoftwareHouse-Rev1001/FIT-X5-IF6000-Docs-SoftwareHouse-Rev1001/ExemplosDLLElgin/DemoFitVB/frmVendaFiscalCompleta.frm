VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "Richtx32.ocx"
Begin VB.Form frmVendaFiscalCompleta 
   Caption         =   "Emissão Completa de Cupom Fiscal"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9030
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   9030
   StartUpPosition =   1  'CenterOwner
   Begin RichTextLib.RichTextBox edtLog 
      Height          =   6015
      Left            =   360
      TabIndex        =   4
      Top             =   720
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   10610
      _Version        =   393217
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      DisableNoScroll =   -1  'True
      TextRTF         =   $"frmVendaFiscalCompleta.frx":0000
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   7560
      TabIndex        =   3
      Top             =   6840
      Width           =   1095
   End
   Begin VB.CommandButton btnIniciarVenda 
      Caption         =   "Iniciar vendas"
      Height          =   375
      Left            =   7320
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.TextBox edtNumItens 
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Text            =   "1"
      Top             =   240
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Quantidades de Itens(Venda):"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   2175
   End
End
Attribute VB_Name = "frmVendaFiscalCompleta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnIniciarVenda_Click()
    Dim iRetorno As Integer
    Dim iCodErro As Integer
    Dim tInicio, tFim
        
    AdicionaTexto ("---------------------------------------------")
    AdicionaTexto ("Iniciando venda: " & Time)
    AdicionaTexto ("Abrindo cupom fiscal ...")
    AdicionaTexto ("Elgin.AbreCupomFiscal('123.456.789-00', 'Elgin S.A.', 'São Paulo-SP')")
    tInicio = Timer
    iRetorno = Elgin.AbreCupomFiscal("123.456.789-00", "Elgin S.A.", "São Paulo-SP")
    ExibeErro (iRetorno)
    AdicionaTexto ("")
    
    For Item = 1 To CInt(edtNumItens.Text)
        AdicionaTexto ("Vendendo Item " & CStr(Item))
        AdicionaTexto ("Elgin.VendeItemFiscal('123456', 'Produto " & CStr(Item) & "', '-3', 'un', '1', '2', '0005', '%', '0')")
        iRetorno = Elgin.VendeItemFiscal("123456", "Produto " & CStr(Item), "-3", "un", "1", "2", "0005", "%", "0")
        ExibeErro (iRetorno)
        AdicionaTexto ("")
    Next Item
    
    AdicionaTexto ("Finalizando cupom ...")
    AdicionaTexto ("iRetorno = Elgin.FechaCupomFiscalResumido('-2', 'Obrigado por usar ECFs Elgin')")
    iRetorno = Elgin.FechaCupomFiscalResumido("-2", "Obrigado por usar ECFs Elgin")
    tFim = Timer
    ExibeErro (iRetorno)
    AdicionaTexto ("")
    
    AdicionaTexto ("Venda finalizada: " & Time)
    AdicionaTexto ("Duração: " & tFim - tInicio & " Segundos")
    AdicionaTexto ("")
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub AdicionaTexto(ByVal strTexto As String)
    edtLog.Text = edtLog.Text & strTexto & Chr$(13)
End Sub

Private Sub ExibeErro(ByVal iRetorno As Integer)
    Dim strErroMsg As String
        
    If (iRetorno <> 1) Then
        ObtemRetornoECF strErroMsg
        strErroMsg = Trim(strErroMsg)
        AdicionaTexto ("Erro: " & strErroMsg)
    End If
End Sub
