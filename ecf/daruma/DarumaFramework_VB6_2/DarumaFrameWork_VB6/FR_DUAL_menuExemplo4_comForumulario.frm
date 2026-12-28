VERSION 5.00
Begin VB.Form FR_DUAL_menuExemplo4_comForumulario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exemplo de Impressão utilizando Formulario (Exemplo4)          Daruma DDC"
   ClientHeight    =   5160
   ClientLeft      =   6075
   ClientTop       =   2730
   ClientWidth     =   8025
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   8025
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar Campos"
      Height          =   375
      Left            =   4560
      TabIndex        =   32
      Top             =   4560
      Width           =   1335
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   6000
      TabIndex        =   31
      Top             =   4560
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   6000
      TabIndex        =   30
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Timer TM_Hora 
      Left            =   120
      Top             =   4680
   End
   Begin VB.TextBox TB_Hora 
      Height          =   285
      Left            =   600
      TabIndex        =   29
      Text            =   "08:40"
      Top             =   4150
      Width           =   975
   End
   Begin VB.TextBox TB_Mensagem_Promo 
      Height          =   285
      Left            =   2040
      TabIndex        =   27
      Text            =   "Agradecemos a Preferência!!! (www.desenvolvedoresdaruma.com.br)"
      Top             =   3550
      Width           =   5175
   End
   Begin VB.TextBox TB_Fone_Com 
      Height          =   285
      Left            =   5760
      TabIndex        =   25
      Text            =   "11-31464900"
      Top             =   2950
      Width           =   1455
   End
   Begin VB.TextBox TB_Celular 
      Height          =   285
      Left            =   3240
      TabIndex        =   23
      Text            =   "9923-9281"
      Top             =   2950
      Width           =   1575
   End
   Begin VB.TextBox TB_Fone_Res 
      Height          =   285
      Left            =   960
      TabIndex        =   21
      Text            =   "11-31464900"
      Top             =   2950
      Width           =   1575
   End
   Begin VB.TextBox TB_Cliente 
      Height          =   285
      Left            =   840
      TabIndex        =   19
      Text            =   "Crescimento Sucesso Silva"
      Top             =   2360
      Width           =   6375
   End
   Begin VB.TextBox TB_Forma_Cobranca 
      Height          =   285
      Left            =   5040
      TabIndex        =   17
      Text            =   "Boleto"
      Top             =   1900
      Width           =   1935
   End
   Begin VB.TextBox TB_Valor_Mensagem 
      Height          =   285
      Left            =   1920
      TabIndex        =   15
      Text            =   "5,00"
      Top             =   1900
      Width           =   1335
   End
   Begin VB.TextBox TB_Titulo_Mensagem 
      Height          =   285
      Left            =   5040
      TabIndex        =   13
      Text            =   "Exemplo VB6!"
      Top             =   1500
      Width           =   1935
   End
   Begin VB.TextBox TB_Tema_Mensagem 
      Height          =   285
      Left            =   1680
      TabIndex        =   11
      Text            =   "Desenvolvimento"
      Top             =   1500
      Width           =   1575
   End
   Begin VB.TextBox TB_Data_Pedido 
      Height          =   285
      Left            =   5880
      TabIndex        =   9
      Text            =   "18/02/2009"
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox TB_Numero_Pedido 
      Height          =   285
      Left            =   3720
      TabIndex        =   7
      Text            =   "0541"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox TB_Fone_Empresa 
      Height          =   285
      Left            =   840
      TabIndex        =   5
      Text            =   "11-31464900"
      Top             =   960
      Width           =   1935
   End
   Begin VB.TextBox TB_Endereco_Empresa 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Text            =   "Avenida Paulista, 1776 - 16 Andar"
      Top             =   600
      Width           =   5655
   End
   Begin VB.TextBox TB_Nome_Empresa 
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Text            =   "Daruma Devolper Community"
      Top             =   240
      Width           =   5655
   End
   Begin VB.Label LB_Hora 
      AutoSize        =   -1  'True
      Caption         =   "Hora:"
      Height          =   195
      Left            =   120
      TabIndex        =   28
      Top             =   4200
      Width           =   390
   End
   Begin VB.Label LB_MensagemPromocional 
      AutoSize        =   -1  'True
      Caption         =   "Mensagem Promocional:"
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   3600
      Width           =   1740
   End
   Begin VB.Label LB_Fone_Com 
      AutoSize        =   -1  'True
      Caption         =   "Fone Com:"
      Height          =   195
      Left            =   4920
      TabIndex        =   24
      Top             =   3000
      Width           =   765
   End
   Begin VB.Label LB_Celular 
      AutoSize        =   -1  'True
      Caption         =   "Celular:"
      Height          =   195
      Left            =   2640
      TabIndex        =   22
      Top             =   3000
      Width           =   525
   End
   Begin VB.Label LB_Fone_Res 
      AutoSize        =   -1  'True
      Caption         =   "Fone Res:"
      Height          =   195
      Left            =   120
      TabIndex        =   20
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label LB_Cliente 
      AutoSize        =   -1  'True
      Caption         =   "Cliente:"
      Height          =   195
      Left            =   120
      TabIndex        =   18
      Top             =   2400
      Width           =   525
   End
   Begin VB.Label LB_Forma_Cobranca 
      AutoSize        =   -1  'True
      Caption         =   "Forma de Cobrança:"
      Height          =   195
      Left            =   3480
      TabIndex        =   16
      Top             =   1920
      Width           =   1440
   End
   Begin VB.Label LB_Valor_Mensagem 
      AutoSize        =   -1  'True
      Caption         =   "Valor da Mensagem R$:"
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   1920
      Width           =   1710
   End
   Begin VB.Label LB_Titulo_Mensagem 
      AutoSize        =   -1  'True
      Caption         =   "Titulo da Mensagem:"
      Height          =   195
      Left            =   3480
      TabIndex        =   12
      Top             =   1560
      Width           =   1485
   End
   Begin VB.Label LB_Tema_Mensagem 
      AutoSize        =   -1  'True
      Caption         =   "Tema da Mensagem:"
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   1560
      Width           =   1500
   End
   Begin VB.Label LB_Data 
      AutoSize        =   -1  'True
      Caption         =   "Data:"
      Height          =   195
      Left            =   5400
      TabIndex        =   8
      Top             =   960
      Width           =   390
   End
   Begin VB.Label LB_Pedido_N 
      AutoSize        =   -1  'True
      Caption         =   "Pedido Nº:"
      Height          =   195
      Left            =   2880
      TabIndex        =   6
      Top             =   960
      Width           =   765
   End
   Begin VB.Label LB_Fone_Empresa 
      AutoSize        =   -1  'True
      Caption         =   "Fones:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   480
   End
   Begin VB.Label LB_Endereco_Empresa 
      AutoSize        =   -1  'True
      Caption         =   "Endereço:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
   Begin VB.Label LB_NomeEmpresa 
      AutoSize        =   -1  'True
      Caption         =   "Nome da Empresa:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1350
   End
End
Attribute VB_Name = "FR_DUAL_menuExemplo4_comForumulario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()

Dim Str_Nome_Empresa As String
Dim Str_Endereco_Empresa As String
Dim Str_Fone_Empresa As String
Dim Str_Numero_Pedido As String
Dim Str_Data_Pedido As String
Dim Str_Tema_Mensagem As String
Dim Str_Titulo_Mensagem As String
Dim Str_Valor_Mensagem As String
Dim Str_Forma_Cobranca As String
Dim Str_Cliente As String
Dim Str_Fone_Res As String
Dim Str_Fone_Celular As String
Dim Str_Fone_Com As String
Dim Str_Mensagem_Promo As String
Dim Str_Hora As String
Dim iRetorno As Integer

     Str_Nome_Empresa = TB_Nome_Empresa.Text
     Str_Endereco_Empresa = TB_Endereco_Empresa.Text
     Str_Fone_Empresa = TB_Fone_Empresa.Text
     Str_Numero_Pedido = TB_Numero_Pedido.Text
     Str_Tema_Mensagem = TB_Tema_Mensagem.Text
     Str_Data_Pedido = TB_Data_Pedido.Text
     Str_Titulo_Mensagem = TB_Titulo_Mensagem.Text
     Str_Valor_Mensagem = TB_Valor_Mensagem.Text
     Str_Forma_Cobranca = TB_Forma_Cobranca.Text
     Str_Cliente = TB_Cliente.Text
     Str_Fone_Res = TB_Fone_Res.Text
     Str_Fone_Celular = TB_Celular.Text
     Str_Fone_Com = TB_Fone_Com.Text
     Str_Mensagem_Promo = TB_Mensagem_Promo.Text
     Str_Hora = Tb_Hora.Text

     'Imprimindo
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<e><ce><b>" + Str_Nome_Empresa + "</b></ce></e>", 0)
     'IMPRIMINDO A PRIMEIRA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><tc>-</tc></ce>", 0)
     'IMPRIMINDO A SEGUNDA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Endereco_Empresa.Caption + "<i>" + Str_Endereco_Empresa + "</i>", 0)
     'IMPRIMINDO A  TERCEIRA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Fone_Empresa.Caption + "<i>" + Str_Fone_Empresa + "</i>", 0)
     'IMPRIMINDO A  QUARTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Pedido_N.Caption + "<i>" + TB_Numero_Pedido.Text + "</i>", 0)
     'IMPRIMINDO A  QUINTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Data.Caption + "<i><dt></dt></i>", 0)
     'IMPRIMINDO A  SEXTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><tc>-</tc></ce>", 0)
     'IMPRIMINDO A  SÉTIMA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Tema_Mensagem.Caption + "<i>" + TB_Tema_Mensagem.Text + "</i>", 0)
     'IMPRIMINDO A  OITAVA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Titulo_Mensagem.Caption + "<i>" + TB_Titulo_Mensagem.Text + "</i>", 0)
     'IMPRIMINDO A  NONA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Valor_Mensagem.Caption + "<i>" + TB_Valor_Mensagem.Text + "</i>", 0)
     'IMPRIMINDO A  DECIMA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Forma_Cobranca.Caption + "<i>" + TB_Forma_Cobranca.Text + "</i>", 0)
     'IMPRIMINDO A  DECIMA PRIMEIRA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Cliente.Caption + "<i>" + TB_Cliente.Text + "</i>", 0)
     'IMPRIMINDO A  DECIMA SEGUNDA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Fone_Res.Caption + "<i>" + TB_Fone_Res.Text + "</i>", 0)
     'IMPRIMINDO A  DECIMA TERCEIRA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Celular.Caption + "<i>" + TB_Celular.Text + "</i>", 0)
     'IMPRIMINDO A  DECIMA QUARTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>4</sp>" + LB_Fone_Com.Caption + "<i>" + TB_Fone_Com.Text + "</i><sl>1</sl>", 0)
     'IMPRIMINDO A  DECIMA QUINTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><b>" + TB_Mensagem_Promo.Text + "</b></ce><sl>2</sl>", 0)
     'IMPRIMINDO A  DECIMA SEXTA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<sp>35</sp>" + LB_Hora.Caption + "<hr></hr>", 0)
     'IMPRIMINDO A  DECIMA SÉTIMA LINHA
     iRetorno = iImprimirTexto_DUAL_DarumaFramework("<ce><tc>-</tc></ce><sl>7</sl>", 0)
     

        If (iRetorno = 1) Then
            MsgBox "Impressao Concluida!", vbInformation, "Daruma DLL Framework"
            Else
            MsgBox "Erro ao Imprimir seu Formulario!", vbInformation, "Daruma DLL Framework"
            End If

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Limpar_Click()

TB_Nome_Empresa.Text = ""
TB_Endereco_Empresa.Text = ""
TB_Fone_Empresa.Text = ""
TB_Data_Pedido.Text = ""
TB_Numero_Pedido.Text = ""
TB_Tema_Mensagem.Text = ""
TB_Titulo_Mensagem.Text = ""
TB_Valor_Mensagem.Text = ""
TB_Forma_Cobranca.Text = ""
TB_Cliente.Text = ""
TB_Fone_Res.Text = ""
TB_Celular.Text = ""
TB_Fone_Com.Text = ""
TB_Mensagem_Promo.Text = ""
Tb_Hora.Text = ""

End Sub

