VERSION 5.00
Begin VB.Form FR_FISCAL_CCDCompleto 
   Caption         =   "Método CCDCompleto"
   ClientHeight    =   3030
   ClientLeft      =   12210
   ClientTop       =   6810
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3720
      TabIndex        =   4
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Iniciar Teste"
      Height          =   495
      Left            =   1440
      TabIndex        =   1
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "cartao e cheque cadastrados."
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   2400
      Width           =   3855
   End
   Begin VB.Label Label2 
      Caption         =   "Obs.: Seu ECF precisar ter as formas de pagamento"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   2160
      Width           =   3975
   End
   Begin VB.Label Label1 
      Caption         =   "Teste CCD Completo"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Width           =   2295
   End
End
Attribute VB_Name = "FR_FISCAL_CCDCompleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim Str_NumeroCupons As String
Dim Str_NumeroItens As String
Dim Str_VenderUmaLinha As String
Dim Int_Qtd_Cupom As String
Dim Int_Qtd_Itens As Integer
Dim Int_Contador As Integer
Dim Str_Qtd_Cupom As String
Dim Str_Qtd_Itens As String
Dim Str_NumeroLinhas As String
Dim Str_TimeFinal As String
Dim Str_TimeInicial As String
Dim Int_Codigo As Long
Dim Str_Saldo As String
Dim Str_Pagamento As String
Dim COO As String
        
        Str_Saldo = Space(20)
        Str_NumeroCupons = "1"
        Str_NumeroItens = "10"
        Int_Codigo = 1234567890
        Int_Qtd_Itens = 10
        COO = Space(6)
       
                iRetorno = iCFAbrirPadrao_ECF_Daruma()
                
                    Do Until Int_Contador = 10
                
                        Int_Contador = Int_Contador + 1
                
                
              
                        iRetorno = iCFVenderResumido_ECF_Daruma("F1", "1,00", CStr(Int_Codigo), "Item" + CStr(Int_Contador) + "Teste Venda" + CStr(Int_Contador))
                      
                      
                            If (iRetorno <> 1) Then

                                MsgBox ("Foi Detectado Erro na Venda de Item!! Vamos Cancelar o Cupom")
                                iRetorno = iCFCancelar_ECF_Daruma()
                                Return
                            End If
                        
                    Loop
                    

                iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
                iRetorno = iCFEfetuarPagamentoFormatado_ECF_Daruma("cartao", "5,00")
                iRetorno = iCFEfetuarPagamentoFormatado_ECF_Daruma("cheque", "5,00")
                iRetorno = iCFEncerrarPadrao_ECF_Daruma()

                iRetorno = rRetornarInformacao_ECF_Daruma(26, COO)
                
                iRetorno = iCCDAbrir_ECF_Daruma("cartao", 6, COO, "5,00", "02578533216", " Consumidor", "Av. Paulista")
                If (iRetorno <> 1) Then
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
                    Else
                     iRetorno = iCCDImprimirTexto_ECF_Daruma("<b>Teste completo CCD</b> " & Chr(13) & Chr(10) + "Comprovante de Crédito Débito")
                     iRetorno = iCCDFechar_ECF_Daruma()
        
                
                End If
                
                
                 iRetorno = iCCDAbrir_ECF_Daruma("cheque", 6, COO, "5,00", "02578533216", " Consumidor", "Av. Paulista")
                    If (iRetorno <> 1) Then
                        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
                         Else
                            iRetorno = iCCDImprimirTexto_ECF_Daruma("<b>Teste completo CCD</b> " & Chr(13) & Chr(10) + "Comprovante de Crédito Débito")
                            iRetorno = iCCDFechar_ECF_Daruma()
                    End If
                
                
End Sub

Private Sub Command2_Click()
Unload Me

End Sub
