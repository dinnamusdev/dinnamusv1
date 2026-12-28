VERSION 5.00
Begin VB.Form FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando 
   Caption         =   "TesteDeVendaDeItensSemPararBuferizando"
   ClientHeight    =   2565
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5295
   LinkTopic       =   "FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando"
   ScaleHeight     =   2565
   ScaleWidth      =   5295
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_VendeUmaLinha 
      Height          =   285
      Left            =   2520
      TabIndex        =   6
      Text            =   "1"
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1800
      TabIndex        =   3
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   2
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox TB_NumeroItens 
      Height          =   285
      Left            =   2520
      TabIndex        =   1
      Text            =   "10"
      Top             =   720
      Width           =   1815
   End
   Begin VB.TextBox TB_NumeroCupons 
      Height          =   285
      Left            =   2520
      TabIndex        =   0
      Text            =   "1"
      Top             =   360
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Vender cada item em uma Linha:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1200
      Width           =   2535
   End
   Begin VB.Label Label3 
      Caption         =   "Numero de Itens:"
      Height          =   255
      Left            =   1200
      TabIndex        =   5
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Numero de Cupons:"
      Height          =   255
      Left            =   960
      TabIndex        =   4
      Top             =   480
      Width           =   1815
   End
End
Attribute VB_Name = "FR_FISCAL_TesteDeVendaDeItensSemPararBuferizando"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Text1_Change()

End Sub

Private Sub TB_Numero_Item_Click()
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
        Str_NumeroCupons = TB_NumeroCupons.Text
        Str_NumeroItens = TB_NumeroItens.Text
        Str_VenderUmaLinha = TB_VendeUmaLinha.Text
        

        If ((Str_NumeroCupons = "") Or (Str_NumeroItens = "") Or (Str_VenderUmaLinha = "")) Then

            MessageBox.Show ("é Necessário que sejam preenchidos todos os Campos!")

            End
        Else

            'whileCupom

            Str_Qtd_Cupom = TB_NumeroCupons.Text
            Str_Qtd_Itens = TB_NumeroItens.Text
            Str_NumeroLinhas = TB_VendeUmaLinha.Text
            Int_Contador = 1
            Int_Codigo = 1234567890

            If ((Str_Qtd_Cupom = "") Or (Str_Qtd_Itens = "") Or (Str_NumeroLinhas = "")) Then

                Return
            End If

            Int_Qtd_Cupom = CInt(Str_Qtd_Cupom)
            Str_TimeInicial = CStr(DateTime.Now)
            


            Do While (Int_Qtd_Cupom <> 0)

                Int_Qtd_Itens = CInt(Str_Qtd_Itens)
                'AbreCupom
                iRetorno = iCFAbrirPadrao_ECF_Daruma()


                Do While (Int_Qtd_Itens <> 0)

                    If (CInt(Str_NumeroLinhas) = 1) Then

                        'VendeItem
                        iRetorno = iCFVenderResumido_ECF_Daruma("F1", "1,00", CStr(Int_Codigo), "Item" + CStr(Int_Contador))

                    Else

                        'Vende Item
                        iRetorno = iCFVenderResumido_ECF_Daruma("F1", "1,00", CStr(Int_Codigo), "Item" + CStr(Int_Contador) + "Teste Venda" + CStr(Int_Contador))
                        Int_Contador = Int_Contador + 1
                        Int_Codigo = Int_Codigo + 1
                        If (iRetorno <> 1) Then

                            MsgBox ("Foi Detectado Erro na Venda de Item!! Vamos Cancelar o Cupom")
                            iRetorno = iCFCancelar_ECF_Daruma()
                            Return
                        End If

                    End If
                    Int_Qtd_Itens = Int_Qtd_Itens - 1
                Loop
                iRetorno = iCFTotalizarCupomPadrao_ECF_Daruma()
                iRetorno = iCFEfetuarPagamentoPadrao_ECF_Daruma()
                iRetorno = iCFEncerrarPadrao_ECF_Daruma()

                Int_Qtd_Cupom = Int_Qtd_Cupom - 1
            Loop
            Str_TimeFinal = CStr(DateTime.Now)

            MsgBox ("Time Inicial = " + Str_TimeInicial + Chr(13) + Chr(10) + "TimeFinal = " + Str_TimeFinal)

            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If

End Sub
