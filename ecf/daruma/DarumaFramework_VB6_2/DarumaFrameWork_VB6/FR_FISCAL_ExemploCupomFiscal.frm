VERSION 5.00
Begin VB.Form FR_FISCAL_ExemploCupomFiscal 
   Caption         =   "Método ExemploCupomFiscal"
   ClientHeight    =   1890
   ClientLeft      =   12045
   ClientTop       =   7365
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   1890
   ScaleWidth      =   4560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3 
      Caption         =   "CF Pré Venda"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   5
      Top             =   1440
      Width           =   1575
   End
   Begin VB.CommandButton Command2 
      Caption         =   "CF Resumido"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   840
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "CF Completo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   1
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "Cupom Fiscal Pré Venda"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   2655
   End
   Begin VB.Label Label2 
      Caption         =   "Cupom Fiscal Resumido:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   2415
   End
   Begin VB.Label Label1 
      Caption         =   "Cupom Fiscal Completo:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2415
   End
End
Attribute VB_Name = "FR_FISCAL_ExemploCupomFiscal"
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

        Str_Saldo = Space(20)
        Str_NumeroCupons = "1"
        Str_NumeroItens = "10"
        Int_Codigo = 1234567890
        Int_Qtd_Itens = 10
                
                'AbreCupom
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
                iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
                iRetorno = iCFEncerrarPadrao_ECF_Daruma()

                    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)


End Sub

Private Sub Command2_Click()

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

        Str_Saldo = Space(20)
        Int_Codigo = 1234567890
       
                iRetorno = iCFAbrirPadrao_ECF_Daruma()
                iRetorno = iCFVenderResumido_ECF_Daruma("F1", "1,00", CStr(Int_Codigo), "Item" + CStr(Int_Contador) + "Teste Venda" + CStr(Int_Contador))
                iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
                iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
                iRetorno = iCFEncerrarPadrao_ECF_Daruma()

                    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub Command3_Click()
Dim Int_Contador As Integer
Dim Int_Codigo As Integer
Int_Contador = 0
Int_Codigo = 2309

                'Ativa o modo Pré venda
                iRetorno = regAlterarValor_Daruma("ECF\CF\ModoPreVenda", "1")

                iRetorno = iCFAbrirPadrao_ECF_Daruma()
                
                
                
                  Do Until Int_Contador = 50
                
                        Int_Contador = Int_Contador + 1
                
                
                       Int_Codigo = Int_Codigo + 20
              
                        iRetorno = iCFVenderResumido_ECF_Daruma("F1", "1,00", CStr(Int_Codigo), "Item" + CStr(Int_Contador) + "Teste Venda" + CStr(Int_Contador))
                      
                      
                            If (iRetorno <> 1) Then

                                MsgBox ("Foi Detectado Erro na Venda de Item!! Vamos Cancelar o Cupom")
                                iRetorno = iCFCancelar_ECF_Daruma()
                                Return
                            End If
                        
                    Loop
                
                iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
                iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
                iRetorno = iCFEncerrarPadrao_ECF_Daruma()


' desativa o modo pre venda
iRetorno = regAlterarValor_Daruma("ECF\CF\ModoPreVenda", "0")

End Sub

