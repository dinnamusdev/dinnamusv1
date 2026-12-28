VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   5820
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   5820
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command17 
      Caption         =   "Número de Série"
      Height          =   375
      Left            =   3600
      TabIndex        =   18
      Top             =   3000
      Width           =   1335
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Data"
      Height          =   375
      Left            =   2160
      TabIndex        =   17
      Top             =   3000
      Width           =   1335
   End
   Begin VB.CommandButton Command15 
      Caption         =   "Desc. SubTotal"
      Height          =   375
      Left            =   3600
      TabIndex        =   16
      Top             =   1080
      Width           =   1335
   End
   Begin VB.CommandButton Command14 
      Caption         =   "Desc. Item"
      Height          =   375
      Left            =   2160
      TabIndex        =   15
      Top             =   1080
      Width           =   1335
   End
   Begin VB.CommandButton Command13 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3600
      TabIndex        =   14
      Top             =   3720
      Width           =   1335
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Estado Fiscal"
      Height          =   375
      Left            =   3600
      TabIndex        =   13
      Top             =   2520
      Width           =   1335
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Indicadores"
      Height          =   375
      Left            =   2160
      TabIndex        =   12
      Top             =   2520
      Width           =   1335
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Encerra Com."
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   1440
      Width           =   1335
   End
   Begin VB.CommandButton Command9 
      Caption         =   "CCF"
      Height          =   375
      Left            =   3600
      TabIndex        =   10
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton Command8 
      Caption         =   "COO"
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Redução Z"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   2640
      Width           =   1335
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Encerra Doc."
      Height          =   375
      Left            =   3600
      TabIndex        =   7
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Paga Cupom"
      Height          =   375
      Left            =   2160
      TabIndex        =   6
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Venda de Item"
      Height          =   375
      Left            =   3600
      TabIndex        =   5
      Top             =   600
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Abre Cupom"
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   600
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Leitura X"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   2160
      Width           =   1335
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "Form1.frx":0000
      Left            =   120
      List            =   "Form1.frx":0013
      TabIndex        =   1
      Top             =   480
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Inicia Com."
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   1335
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Porta Serial:"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

DLLG2Handle = DLLG2_IniciaDriver(Combo1.List(Combo1.ListIndex))
If (DLLG2Handle < 0) Then
  MsgBox "Erro na inicialização do canal", vbOKOnly, "Exemplo Simples"
  Stop
End If
  
'iRet = DLLG2_ConfiguraDriver(DLLG2Handle, 115200, "e")
'If (iRet = -1) Then
  'MsgBox "Erro ao configurar driver", vbOKOnly, "Exemplo Simples"
  'Stop
'End If

DLLG2_DefineTimeout DLLG2Handle, 40

MsgBox "Canal Inicializado", vbOKOnly, "Exemplo Simples"

End Sub

Private Sub Command10_Click()

iRet = DLLG2_EncerraDriver(DLLG2Handle)
If (iRet >= 0) Then
  MsgBox "Canal Encerrado", vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Erro no encerramento do canal", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command11_Click()

Dim Mensagem As String
Dim Indicadores As Integer

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeInteiro", "Indicadores", 7

'Executa comando LeInteiro
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeInteiro")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorInteiro", 0, ValorRetorno, 50)
         
   Indicadores = ValorRetorno
   
   Mensagem = Indicadores & Chr(13) & Chr(10) & Chr(13) & Chr(10)
         
   If Indicadores >= 16384 Then
      'Indicador Valor MFD Esgotada está ativo
      Mensagem = Mensagem + "MFD Esgotada" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 16384
   Else
      Mensagem = Mensagem + "MFD... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 8192 Then
      'Indicador Em Linha está ativo. Não é aplicado na 3202DT
      Mensagem = Mensagem + "Mecanismo... OK" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 8192
   Else
      Mensagem = Mensagem + "Mecanismo... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 4096 Then
      'Indicador FLAG_CLICHE_OK está ativo
      Mensagem = Mensagem + "Cliche... OK" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 4096
   Else
      Mensagem = Mensagem + "Cliche com Problemas" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 2048 Then
      'Indicador FLAG_INSCRICOES_OK está ativo
      Mensagem = Mensagem + "Inscrições... OK" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 2048
   Else
      Mensagem = Mensagem + "Sem Documentos Abertos... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 1024 Then
     'Indicador FLAG_DOCUMENTO_ABERTO está ativo
     Mensagem = Mensagem + "Existe um documento aberto" + Chr(13) + Chr(10)
     Indicadores = Indicadores - 1024
   Else
     Mensagem = Mensagem + "Sem Documentos Abertos... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 512 Then
      'Indicador FLAG_MECANISMO_NOK está ativo
      Mensagem = Mensagem + "Mecanismo impressor não configurado." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 512
   Else
      Mensagem = Mensagem + "Mecanismo...OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 256 Then
      'Indicador FLAG_SEM_PAPEL está ativo
      Mensagem = Mensagem + "Sem papel na estação de cupom fiscal." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 256
   Else
      Mensagem = Mensagem + "Papel... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 128 Then
      'Indicador FLAG_Z_PENDENTE está ativo
      Mensagem = Mensagem + "Redução Z Pendente" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 128
   Else
      Mensagem = Mensagem + "Não há Redução Z pendente... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 64 Then
      'Indicador FLAG_DIA_ABERTO está ativo
      Mensagem = Mensagem + "Dia Aberto... OK" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 64
   Else
      Mensagem = Mensagem + "Dia não aberto... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 32 Then
      'Indicador FLAG_DIA_FECHADO está ativo
      Mensagem = Mensagem + "Dia fiscal já encerrado" + Chr(13) + Chr(10)
      Indicadores = Indicadores - 32
   Else
      Mensagem = Mensagem + "Dia fiscal aberto... OK" + Chr(13) + Chr(10)
   End If
    
   If Indicadores >= 16 Then
      'Indicador FLAG_SEM_MF está ativo
      Mensagem = Mensagem + "Memória fiscal não encontrada." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 16
   Else
      Mensagem = Mensagem + "MF... OK" + Chr(13) + Chr(10)
   End If
   
   If Indicadores >= 8 Then
      'Indicador FLAG_RELOGIO_NOK está ativo
      Mensagem = Mensagem + "Relógio inconsistente." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 8
   Else
      Mensagem = Mensagem + "Relógio... OK" + Chr(13) + Chr(10)
   End If
    
   If Indicadores >= 4 Then
      'Indicador FLAG_RAM_NOK está ativo
      Mensagem = Mensagem + "RAM não está consistente." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 4
   Else
      Mensagem = Mensagem + "RAM... OK" + Chr(13) + Chr(10)
   End If
    
   If Indicadores >= 2 Then
      'Indicador FLAG_SEM_MFD está ativo
      Mensagem = Mensagem + "MFD não encontrada." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 2
   Else
      Mensagem = Mensagem + "MFD... OK" + Chr(13) + Chr(10)
   End If
    
   If Indicadores >= 1 Then
      'Indicador FLAG_INTERVENCAO_TECNICA está ativo
      Mensagem = Mensagem + "Equipamento em Intervenção Técnica." + Chr(13) + Chr(10)
      Indicadores = Indicadores - 1
   Else
      Mensagem = Mensagem + "Modo Fiscal... OK" + Chr(13) + Chr(10)
   End If
   
   MsgBox "Indicadores:  " & Mensagem, vbOKOnly, "Exemplo Simples"
   
End If

End Sub

Private Sub Command12_Click()

Dim Mensagem As String

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeTexto", "NomeEstadoFiscal", 7

'Executa comando LeInteiro
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeTexto")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorTexto", 0, ValorRetorno, 50)
   
   MsgBox "Estado Fiscal:  " & ValorRetorno, vbOKOnly, "Exemplo Simples"
   
End If

End Sub

Private Sub Command13_Click()

End

End Sub

Private Sub Command14_Click()

Dim Cancelar, _
    NumItem, _
    ValorAcrescimo, _
    ValorPercentual _
    As String

Cancelar = "false"
NumItem = "1" 'Número do item do cupom que será dado acrescimo/desconto
ValorAcrescimo = "-0,50"
ValorPercentual = ""


'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(Cancelar) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Cancelar", Cancelar, 0
End If
If (Len(NumItem) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "NumItem", NumItem, 4
End If
If (Len(ValorAcrescimo) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "ValorAcrescimo", ValorAcrescimo, 6
End If
If (Len(ValorPercentual) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "ValorPercentual", ValorPercentual, 6
End If

'Executa comando AcresceItemFiscal
iRet = DLLG2_ExecutaComando(DLLG2Handle, "AcresceItemFiscal")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command15_Click()

Dim Cancelar, _
    ValorAcrescimo, _
    PercentualAcrescimo _
    As String

Cancelar = "false"
ValorAcrescimo = "-1,00"
ValorPercentual = ""


'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(Cancelar) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Cancelar", Cancelar, 0
End If
If (Len(ValorAcrescimo) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "ValorAcrescimo", ValorAcrescimo, 6
End If
If (Len(ValorPercentual) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "ValorPercentual", ValorPercentual, 6
End If

'Executa comando VendaDeItem
iRet = DLLG2_ExecutaComando(DLLG2Handle, "AcresceSubtotal")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command16_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeData", "Data", 7

'Executa comando LeInteiro
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeData")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorData", 0, ValorRetorno, 50)
   
   MsgBox " Data:  " & ValorRetorno, vbOKOnly, "Exemplo Simples"
   
End If

End Sub

Private Sub Command17_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeTexto", "NumeroSerieECF", 7

'Executa comando LeTexto
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeTexto")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorTexto", 0, ValorRetorno, 50)
   
   MsgBox " Número de Série:  " & ValorRetorno, vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command2_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Executa comando da leiturax
iRet = DLLG2_ExecutaComando(DLLG2Handle, "EmiteLeituraX")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command3_Click()

Dim EndConsumdidor, IdConsumidor, NomeConsumidor As String

EndConsumidor = "R. Dom Aguirre, 190"
IdConsumidor = "111.222.333-44"
NomeConsumidor = "Dataregis S/A"


'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(EndConsumidor) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "EnderecoConsumidor", EndConsumidor, 7
End If
If (Len(IdConsumidor) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "IdConsumidor", IdConsumidor, 7
End If
If (Len(NomeConsumidor) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "NomeConsumidor", NomeConsumidor, 7
End If

'Executa comando AbreCupomFiscal
iRet = DLLG2_ExecutaComando(DLLG2Handle, "AbreCupomFiscal")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command4_Click()

Dim AliquotaICMS, _
    CodAliquota, _
    CodDepartamento, _
    CodProduto, _
    NomeDepartamento, _
    NomeProduto, _
    PercentualAliquota, _
    PrecoUnitario, _
    Quantidade, _
    Unidade _
    As String

AliquotaICMS = ""
CodAliquota = "-2"
CodDepartamento = ""
CodProduto = "123456789123"
NomeDepartamento = ""
NomeProduto = "Produto Teste"
PercentualAliquota = ""
PrecoUnitario = "1,00"
Quantidade = "1"
Unidade = "Un"


'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(AliquotaICMS) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "AliquotaICMS", AliquotaICMS, 0
End If
If (Len(CodAliquota) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "CodAliquota", CodAliquota, 4
End If
If (Len(CodDepartamento) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "CodDepartamento", CodDepartamento, 4
End If
If (Len(CodProduto) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "CodProduto", CodProduto, 7
End If
If (Len(NomeDepartamento) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "NomeDepartamento", NomeDepartamento, 7
End If
If (Len(NomeProduto) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "NomeProduto", NomeProduto, 7
End If
If (Len(PercentualAliquota) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "PercentualAliquota", PercentualAliquota, 6
End If
If (Len(PrecoUnitario) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "PrecoUnitario", PrecoUnitario, 6
End If
If (Len(Quantidade) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Quantidade", Quantidade, 6
End If
If (Len(Unidade) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Unidade", Unidade, 7
End If


'Executa comando VendaDeItem
iRet = DLLG2_ExecutaComando(DLLG2Handle, "VendaDeItem")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command5_Click()

Dim CodMeioPagamento, _
    NomeMeioPagamento, _
    TextoAdicional, _
    Valor _
    As String

CodMeioPagamento = "-2"
NomeMeioPagamento = ""
TextoAdicional = ""
Valor = "1,50"


'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(CodMeioPagamento) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "CodMeioPagamento", CodMeioPagamento, 4
End If
If (Len(NomeMeioPagamento) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "NomeMeioPagamento", NomeMeioPagamento, 7
End If
If (Len(TextoAdicional) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "TextoAdicional", TextoAdicional, 7
End If
If (Len(Valor) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Valor", Valor, 6
End If


'Executa comando PagaCupom
iRet = DLLG2_ExecutaComando(DLLG2Handle, "PagaCupom")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command6_Click()

Dim Operador, _
    TextoPromocional _
    As String

Operador = "Joao"
TextoPromocional = "Volte Sempre!!!"

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
If (Len(Operador) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "Operador", Operador, 7
End If
If (Len(TextoPromocional) > 0) Then
  DLLG2_AdicionaParam DLLG2Handle, "TextoPromocional", TextoPromocional, 7
End If

'Executa comando EncerraDocumento
iRet = DLLG2_ExecutaComando(DLLG2Handle, "EncerraDocumento")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If


End Sub

Private Sub Command7_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Executa comando ReducaoZ
iRet = DLLG2_ExecutaComando(DLLG2Handle, "EmiteReducaoZ")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
  NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
  Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
  
  MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
  MsgBox "Comando Executado!", vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command8_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeInteiro", "COO", 7

'Executa comando LeInteiro
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeInteiro")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorInteiro", 0, ValorRetorno, 50)
   
   MsgBox " COO:  " & ValorRetorno, vbOKOnly, "Exemplo Simples"
End If

End Sub

Private Sub Command9_Click()

'Limpa parametros da DLLG2
DLLG2_LimpaParams DLLG2Handle

'Adiciona parametros
DLLG2_AdicionaParam DLLG2Handle, "NomeInteiro", "CCF", 7

'Executa comando LeInteiro
iRet = DLLG2_ExecutaComando(DLLG2Handle, "LeInteiro")
If (iRet <= 0) Then
  MsgBox "Problemas de Comunicação", vbOKOnly, "Exemplo Simples"
  Stop
End If

CodErro = DLLG2_ObtemCodErro(DLLG2Handle)
If (CodErro > 0) Then
   NomeErro = DLLG2_ObtemNomeErro(DLLG2Handle, NomeErro, 0)
   Circunstancia = DLLG2_ObtemCircunstancia(DLLG2Handle, Circunstancia, 0)
   
   MsgBox CodErro & " - " & NomeErro & " - " + Circunstancia, vbOKOnly, "Exemplo Simples"
Else
   ValorRetorno = Space(50)
   iRet = DLLG2_Retorno(DLLG2Handle, 0, "ValorInteiro", 0, ValorRetorno, 50)
   
   MsgBox " CCF:  " & ValorRetorno, vbOKOnly, "Exemplo Simples"
   
End If

End Sub

