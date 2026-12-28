Attribute VB_Name = "DeclaracaoNCR"
Public Declare Function IniciaPorta Lib "Ecfdll32.dll" Alias "IF_SetCommPort" (ByVal PortaSerial As Integer) As Double
Public Declare Function EnviaComando Lib "Ecfdll32.dll" Alias "IF_SendCmd" (ByVal COMANDO As String, ByVal Resposta As String, ByVal TamMaxResposta As Double) As Double
Public PortaAberta As String

Function NCR_ReducaoZ(ByVal dInicial As Date, ByVal dFinal As Date)

On Error GoTo dhjdshj

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

InicioReducaoZ = Format(dInicial, "ddmmyy")
FimReducaoZ = Format(dFinal, "ddmmyy")
cComando = "67" + InicioReducaoZ + "\" + FimReducaoZ + Chr(13) + Chr(0)

nRet = EnviaComando(cComando, cResposta, 1024)

nRet = NCR_VerStatusImpressora(cComando)


Exit Function

dhjdshj:
MsgBox Err.Description
Resume Next

End Function


Function NCR_AbrePortaSerial()
On Error GoTo djdfdjkf

PortaAberta = "S"

Dim nRet  As Double
Dim nPortaSerial As Integer

If IsNull(cPorta) Then
    Exit Function
End If
nPos = Rat(cPorta, "COM")
If nPos <> 0 Then
    nPortaSerial = Int(Mid(Trim(cPorta), nPos + 3, 1))
Else
    nPortaSerial = 1
End If
   
If nPortaSerial = 1 Then
   nRet = IniciaPorta(1)
ElseIf nPortaSerial = 2 Then
       nRet = IniciaPorta(2)
ElseIf nPortaSerial = 3 Then
       nRet = IniciaPorta(3)
ElseIf nPortaSerial = 4 Then
       nRet = IniciaPorta(4)
ElseIf nPortaSerial = 5 Then
       nRet = IniciaPorta(5)
ElseIf nPortaSerial = 6 Then
       nRet = IniciaPorta(6)
ElseIf nPortaSerial = 7 Then
       nRet = IniciaPorta(7)
ElseIf nPortaSerial = 8 Then
       nRet = IniciaPorta(8)
ElseIf nPortaSerial = 9 Then
       nRet = IniciaPorta(9)
End If

If nRet <> 0 Then
   
   MsgBox "Porta serial incorreta!!!Favor tentar novamente.", vbInformation

   Exit Function
End If



Exit Function
djdfdjkf:
MsgBox Err.Description
Resume Next


End Function
Function NCR_LeituraX()

On Error GoTo dhjdshj

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

cComando = "700" + Chr(13) + Chr(0)
nRet = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)


Exit Function

dhjdshj:
MsgBox Err.Description
Resume Next



End Function


Function NCR_CancelarUltimoCupomFiscal(Optional ByVal nValorCancelamento As Currency) As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024
If nValorCancelamento = 0 Then
   nValor = InputBox("Cancelamento de Cupom Fiscal", "Informe o Valor do ultimo Cupom Fiscal")
   If Len(Trim(nValor)) > 0 Then
      nValor = CCur(nValor)
   Else
      Exit Function
   End If
   
Else
    nValor = nValorCancelamento
End If

cComando = "02" + tiraVirgula(Format(nValor, "###0.00")) + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)

If nRetCMD = 61 Then
   NCR_CancelarUltimoCupomFiscal = True
Else
   NCR_CancelarUltimoCupomFiscal = False
End If


Exit Function
dhjdshj:
    MsgBox Err.Description
    Resume Next

End Function



Function NCR_FimDia()
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

nretPorta = NCR_AbrePortaSerial()


cResposta = Space(1024)
nTamanho = 1024


cComando = "091" + Chr(13) + Chr(0)

nRet = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)

cResposta = Space(1024)
nTamanho = 1024
cComando = "19"

nRet = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)

Exit Function
dhjdshj:
    MsgBox Err.Description
    Resume Next

End Function

Function NCR_VerStatusImpressora(cComandoEnviado As String) As Integer
On Error GoTo djkdfjk

Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double


nTamanho = 512
cResposta = Space(512)
nRet = EnviaComando("30" + Chr(13) + Chr(0), cResposta, 512)
nRet2 = ApresentaMsgErroNCR(cResposta, cComandoEnviado)
NCR_VerStatusImpressora = nRet2

Exit Function
djkdfjk:
MsgBox Err.Description
Resume Next
End Function


Function NCR_VendeItem(ByVal cCodigo As String, ByVal cDescricao As String, ByVal nQuantidade As Currency, ByVal nPreco As Currency, ByVal cST As String) As Boolean
On Error GoTo dfjkdfjk

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

cTotal = Replace(Replace(CStr(Format(CCur(nQuantidade) * CCur(nPreco), "##.00")), ",", ""), ".", "")
cComando = "11" + Trim(cCodigo) + "\" + Trim(cDescricao) + "\" + TiraPontaBotaVirgula(Trim(Format(nQuantidade, "####0.0"))) + "\" + TiraPontaBotaVirgula(Trim(Format(nPreco, "####0.00"))) + "\" + cTotal + "\" + Trim(cST) + Chr(13) + Chr(0)
 
nRetCMD = EnviaComando(cComando, cResposta, 1024)

If nRetCMD = 61 Then
   NCR_VendeItem = True
Else
   NCR_VendeItem = False
End If

nRet = NCR_VerStatusImpressora(cComando)

Exit Function
dfjkdfjk:
MsgBox Err.Description
Resume Next
End Function


Function NCR_DescontoUltimoItem(ByVal nValorDesconto As Currency) As Boolean
On Error GoTo dfjkdfjk

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024


cDesconto = tiraVirgula(Format(nValorDesconto, "####0.00"))


cComando = "12" + Trim(cDesconto) + Chr(13) + Chr(0)


nRetCMD = EnviaComando(cComando, cResposta, 1024)
'nRet = NCR_VerStatusImpressora(cComando)

If nRetCMD = 61 Then
   NCR_DescontoUltimoItem = True
Else
   NCR_DescontoUltimoItem = False
End If


Exit Function
dfjkdfjk:
MsgBox Err.Description
Resume Next
End Function




 

Function NCR_AbreVenda(ByVal cCliente As String) As Boolean
On Error GoTo djkdfjkd

Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024




cComando = "10" + Trim(cCliente) + Chr(13) + Chr(0)
nRetCMD = EnviaComando(cComando, cResposta, 1024)
If nRetCMD = 61 Then
   NCR_AbreVenda = True
Else
   NCR_AbreVenda = False
End If


nRet = NCR_VerStatusImpressora(cComando)

Exit Function



djkdfjkd:
MsgBox Err.Description
Resume Next

End Function


Function TiraPontaBotaVirgula(cNumero As String) As String
         cNumeroComVirgula = ""
         For i = 1 To Len(cNumero)
             cNumeroComVirgula = cNumeroComVirgula + IIf(Mid(cNumero, i, 1) = ".", ",", Mid(cNumero, i, 1))
         Next
         TiraPontaBotaVirgula = cNumeroComVirgula
         
End Function


 


Function NCR_DescontoSubTotal(ByVal nDesconto As Currency) As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024


cComando = "13" + tiraVirgula(Format(nDesconto, "##0.00")) + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)
'nRet = NCR_VerStatusImpressora(cComando)

If nRetCMD = 61 Then
   NCR_DescontoSubTotal = True
Else
   NCR_DescontoSubTotal = False
End If


Exit Function
dhjdshj:
MsgBox Err.Description
Resume Next


End Function
 


Function NCR_TotalizaCupom(ByVal nTotalNota As Currency) As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double
cResposta = Space(1024)
nTamanho = 1024


cComando = "14" + tiraVirgula(Format(nTotalNota, "##0.00")) + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)
'nRet = NCR_VerStatusImpressora(cComando)
If nRetCMD = 61 Then
    NCR_TotalizaCupom = True
Else
    NCR_TotalizaCupom = False
End If

Exit Function
dhjdshj:
    MsgBox Err.Description
    Resume Next

End Function

 

Function NCR_FormaDePagamento(ByVal cCodForma As String, ByVal nValorForma As Currency) As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024


cComando = "25" + Trim(cCodForma) + "\" + tiraVirgula(Format(nValorForma, "##0.00")) + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)

nRet = NCR_VerStatusImpressora(cComando)

If nRetCMD = 61 Then
   NCR_FormaDePagamento = True
Else
    NCR_FormaDePagamento = False
End If

Exit Function
dhjdshj:
MsgBox Err.Description
Resume Next

End Function


 

Function NCR_FechaCupomFiscal(ByVal cMensagem1 As String, ByVal cMensagem2 As String, ByVal cMensagem3 As String) As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024


cComando = "190" + "\" + Left(Trim(cMensagem1), 40) + "\" + Left(Trim(cMensagem2), 40) + "\" + Left(Trim(cMensagem3), 40) + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)
'nRet = NCR_VerStatusImpressora(cComando)
If nRetCMD = 61 Then
   NCR_FechaCupomFiscal = True
Else
   NCR_FechaCupomFiscal = False
End If

Exit Function
dhjdshj:
    MsgBox Err.Description
    Resume Next

End Function
Function NCR_AbreRelatorioGerencial() As Boolean

On Error GoTo dkjfdkjk


Dim cComando As String
Dim cResposta As String
Dim nRet As Integer

bRetorno = False
cResposta = Space(1024)
nTamanho = 1024


cComando = "701" + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)

If nRetCMD = 61 Then
   bRetorno = True
End If

NCR_AbreRelatorioGerencial = bRetorno

 

Exit Function
dkjfdkjk:
MsgBox Err.Description
Resume Next
End Function
Function NCR_UsaRelatorioGerencial(ByVal cRelatorio As String)
On Error GoTo fkgjfksd

Dim cComando As String
Dim cResposta As String
Dim nRet As Integer

bRetorno = False
cResposta = Space(1024)
nTamanho = 1024


cComando = "08" + cRelatorio + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)

If nRetCMD = 61 Then
   bRetorno = True
End If

NCR_UsaRelatorioGerencial = bRetorno


Exit Function
fkgjfksd:
MsgBox Err.Description
Resume Next

End Function
Function NCR_FechaRelatorioGerencial() As Boolean
On Error GoTo dkfjdjkf

Dim cComando As String
Dim cResposta As String
Dim nRet As Integer

bRetorno = False
cResposta = Space(1024)
nTamanho = 1024


cComando = "190" + Chr(13) + Chr(0)

nRetCMD = EnviaComando(cComando, cResposta, 1024)

If nRetCMD = 61 Then
   bRetorno = True
End If

NCR_FechaRelatorioGerencial = bRetorno


Exit Function
dkfjdjkf:
MsgBox Err.Description
Resume Next
End Function
Function NCR_EncerraOperacaoNaoFiscal()
On Error GoTo kjskdjskj

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

cComando = "19" + Chr(13) + Chr(0)
nRet = EnviaComando(cComando, cResposta, 1024)
nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 2, "S")
Exit Function
kjskdjskj:
MsgBox Err.Description
Resume Next
End Function
Function NCR_EncerraOperacaoFiscal(Optional ByVal cTipoOpFiscal) As Boolean

On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

bRetornoNCR_EncerraOPFiscal = True

cResposta = Space(1024)

nTamanho = 1024

aItemsRetorno = Split(NCR_UltimaOperacaoFiscal(), "|")

nNumeroCupom = aItemsRetorno(0)
nValorVendaLiquida = CCur(aItemsRetorno(1))
nValorRecebido = CCur(aItemsRetorno(2))
If nValorRecebido = 0 And Not cTipoOpFiscal Like "*NAO_TERMINADA*" Then   ' impressora parou na forma de pagamento
   cComando = "18" + Chr(13) + Chr(0)
   nRet = EnviaComando(cComando, cResposta, 1024)
Else  'envia um comando de cancelamento
  nDiferencaRestante = nValorVendaLiquida - nValorRecebido
  
  
  'Efetua forma pgto do cupom com a diferenca
  
    'nRetVerificaImpressora = NCR_VerificarImpressora(True)
    'If Not nRetVerificaImpressora Then
    '   NCR_EncerraOperacaoFiscal = False
    '   Exit Function
    'End If
    nFormaDePagamento = False
    If nDiferencaRestante > 0 Then
    While Not nFormaDePagamento
          nFormaDePagamento = NCR_FormaDePagamento("01", nDiferencaRestante)
          If Not nFormaDePagamento Then
             If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                bRetornoNCR_EncerraOPFiscal = False
                Exit Function
             End If
          End If
    Wend
    End If
    'Fecha o cupom
    'nRetVerificaImpressora = NCR_VerificarImpressora(True)
    'If Not nRetVerificaImpressora Then
    '   NCR_EncerraOperacaoFiscal = False
    '   Exit Function
    'End If
    nFechamentoEmCancelamento = False
    While Not nFechamentoEmCancelamento
          nFechamentoEmCancelamento = NCR_FechaCupomFiscal("CUPOM EM CANCELAMENTO", "", "")
          If Not nFechamentoEmCancelamento Then
             If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                bRetornoNCR_EncerraOPFiscal = False
                Exit Function
             End If
          End If
    Wend
    
    'Cancela o Cupom Fiscal
    'nRetVerificaImpressora = NCR_VerificarImpressora(True)
    'If Not nRetVerificaImpressora Then
    '   NCR_EncerraOperacaoFiscal = False
    '   Exit Function
    'End If
    bCancelamento = False
    While Not bCancelamento
          bCancelamento = NCR_CancelarUltimoCupomFiscal(nValorVendaLiquida)
          If Not bCancelamento Then
             If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                bRetornoNCR_EncerraOPFiscal = False
                Exit Function
             End If
          End If
    Wend
   Orcamento.naofaz = "S"
   nretMensagem = mensagem_tef("Aguarde...Nota em Cancelamento", 2)
   Orcamento.naofaz = "S"
  
  
  
End If


'nRet = NCR_VerStatusImpressora(cComando)


Exit Function
dhjdshj:
    MsgBox Err.Description
    Resume Next

End Function


Function NCR_AbreDia() As Boolean
On Error GoTo dhjdshj
Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024


cComando = "010\1234\1" + Chr(13) + Chr(0)

nRetInicioDia = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)
If nRetInicioDia = 61 Then
   NCR_AbreDia = True
   cResposta = Space(1024)
   nTamanho = 1024
   cComando = "19"
   nRetFechamento = EnviaComando(cComando, cResposta, 1024)
   'nRet = NCR_VerStatusImpressora(cComando)
   If nRetFechamento = 61 Then
      NCR_AbreDia = True
   Else
      NCR_AbreDia = False
   End If
       
Else
   NCR_AbreDia = False
End If



Exit Function
dhjdshj:
MsgBox Err.Description
Resume Next
End Function

Function ApresentaMsgErroNCR(cRetorno As String, cComandoEnviado As String) As Integer
On Error GoTo askjasdjk
 mLetra = Trim(Mid(cRetorno, 1, 1))
 
   vMsg = ""
 
  If mLetra = "!" Then
    vMsg = "Hora / Data não inicializadas"
  ElseIf mLetra = Chr(58) Then
    vMsg = "Fim do Papel"
  ElseIf mLetra = "#" Then
    vMsg = "Inicialização incompleta"
  ElseIf mLetra = "$" Then
    vMsg = "Números não permitidos neste campo"
  ElseIf mLetra = "%" Then
    vMsg = "Função não permitida sem inicio de operação Fiscal"
  ElseIf mLetra = "&" Then
    vMsg = "Valor da venda maior que o permitido"
  ElseIf mLetra = "''" Then
    vMsg = "Time-out na Comunicação com a Impressora"
  ElseIf mLetra = "(" Then
    vMsg = "Impressão abortada pelo usuário"
  ElseIf mLetra = ")" Then
    vMsg = "Memória Fiscal Esgotada"
  ElseIf mLetra = "*" Then
    vMsg = "Não há reduções no intervalo pedido"
  ElseIf mLetra = "+" Then
    vMsg = "Tamanho Máximo do Valor Inválido"
  ElseIf mLetra = "," Then
    vMsg = "DSR desabilitado na transmissão da Impressora"
  ElseIf mLetra = "-" Then
    vMsg = "Sem papel na Autenticação"
  ElseIf mLetra = "." Then
    vMsg = "DSR desabilitado na transmissão para o PC"
  ElseIf mLetra = "/" Then
    vMsg = "Data menor que a da Memória Fiscal"
  ElseIf mLetra = "0" Then
    vMsg = "Caracter inválido na tabela de Tributações Reservada"
  ElseIf mLetra = "1" Then
    vMsg = "Tabela Totalizadores Reservados não inicializada"
  ElseIf mLetra = "2" Then
    vMsg = "Tabela de Tributações Válidas não inicializada"
  ElseIf mLetra = "3" Then
    vMsg = "Função não permitida após o Início do Dia"
  ElseIf mLetra = "4" Then
    vMsg = "Constantes não inicializadas"
  ElseIf mLetra = "5" Then
    vMsg = "CGC, Inscrição Estadual e Inscrição Municipal não inicializadas"
  ElseIf mLetra = "6" Then
    vMsg = "Identificação da Moeda não inicializada"
  ElseIf mLetra = "7" Then
    vMsg = "Numero de dígitos do valor não inicializado"
  ElseIf mLetra = "8" Then
    vMsg = "Tabela de Alíquotas não inicializada"
  ElseIf mLetra = "9" Then
    vMsg = "Não é permitido o Reinicio do Dia após Redução Z"
  ElseIf mLetra = ":" Then
    vMsg = "Pagamento excedeu o total da venda"
  ElseIf mLetra = ";" Then
    vMsg = "Função Não Permitida sem Forma de Pagamento"
  ElseIf mLetra = "<" Then
    vMsg = "Queda de energia durante execução do Comando"
  ElseIf mLetra = ">" Then
    vMsg = "Impressora Não Inicializada"
  ElseIf mLetra = "?" Then
    vMsg = "Cheque Não Impresso Neste Modelo"
  ElseIf mLetra = "A" Then
    vMsg = "Função não permitida após totalização"
  ElseIf mLetra = "B" Then
    vMsg = "Desconto sem venda ou não permitido nesta condição"
  ElseIf mLetra = "C" Then
    vMsg = "Valor do desconto de item maior ou igual ao valor do item"
  ElseIf mLetra = "D" Then
    vMsg = "Cancelamento sem venda ou não permitido nesta condição"
  ElseIf mLetra = "E" Then
    vMsg = "Valor do cancelamento diferente do valor apurado"
  ElseIf mLetra = "F" Then
    vMsg = "Mais de um desconto aplicado. Venda não pode ser cancelada"
  ElseIf mLetra = "G" Then
    vMsg = "Cancelamento de desconto sem desconto aplicado"
  ElseIf mLetra = "H" Then
    vMsg = "Total da operação igual a zero"
  ElseIf mLetra = "I" Then
    vMsg = "Valor do desconto em subtotal maior ou igual ao valor da venda"
  ElseIf mLetra = "J" Then
    vMsg = "Venda de produto com valor igual a zero"
  ElseIf mLetra = "K" Then
    vMsg = "Valor total informado diferente do valor apurado"
  ElseIf mLetra = "L" Then
    vMsg = "Não são permitidos mais comentários"
  ElseIf mLetra = "M" Then
    vMsg = "Função não permitida sem início de operação Fiscal ou Não Fiscal"
  ElseIf mLetra = "N" Then
    vMsg = "Não há cupom para autenticar"
  ElseIf mLetra = "O" Then
    vMsg = "Função não permitida sem totalização"
  ElseIf mLetra = "P" Then
    vMsg = "Memória fiscal não disponível"
  ElseIf mLetra = "Q" Then
    vMsg = "Mensagem inválida"
  ElseIf mLetra = "R" Then
    vMsg = "Equipamento necessita Intervenção Técnica"
  ElseIf mLetra = "S" Then
    vMsg = "Não há mais espaço para esta alteração na EPROM"
  ElseIf mLetra = "T" Then
    vMsg = "Função não permitida sem status de intervenção"
  ElseIf mLetra = "U" Then
    vMsg = "Campo numérico inválido"
  ElseIf mLetra = "V" Then
    vMsg = "Função inexistente"
  ElseIf mLetra = "W" Then
    vMsg = "Função não permitida sem início do Dia"
  ElseIf mLetra = "X" Then
    vMsg = "Hora / Data inválida"
  ElseIf mLetra = "Y" Then
    vMsg = "Função não permitida durante operação Fiscal ou Não Fiscal"
  ElseIf mLetra = "Z" Then
    vMsg = "Função não permitida com status de intervenção"
  ElseIf mLetra = "[" Then
    vMsg = "Descrição dos Totalizadores dos comprovantes não fiscais não inicializada"
  ElseIf mLetra = "\" Then
    vMsg = "Necessita Redução Z"
  ElseIf mLetra = "]" Then
    vMsg = "Palavra de uso exclusivo do firmware fiscal"
  ElseIf mLetra = "^" Then
    vMsg = "Situação tributaria inválida"
  ElseIf mLetra = "_" Then
    vMsg = "Valor Total do Item Diferente do Apurado"
  ElseIf asc(IIf(Trim(Len(mLetra)) = 0, " ", mLetra)) = 0 Then
    vMsg = "Impressora  não responde ( Desligada ou Cabo serial desconectado) ( DLL NCR) "
    ApresentaMsgErroNCR = 1
  End If
  If Len(Trim(vMsg)) > 0 Then
     
  
  
  
  
  

  
  cTexto = "Comando Enviado " & Left(cComandoEnviado, Len(Trim(cComandoEnviado)) - 2) & Chr(10) & Chr(13) + " Mensagem da Impressora " & vMsg
  'MsgBox cTexto, vbInformation, "Impressora NCR"
  End If
Exit Function
askjasdjk:
MsgBox Err.Description
Resume Next
End Function


Function NCR_StatusOperacional(cFuncaoDesejada As String)

On Error GoTo dkfjdfkj
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

'    nTipoFuncao
'0 - Ver se Existe Documento Aberto / Retorno (FISCAL/NAO FISCAL/NDA)
'1 - Ver se o dia foi aberto / Retorno (ABERTO/FECHADO)
'2 - Ver se tem papel na impressora
'3 - Ver se operacao fiscal totalizada nao terminada
'4 - Ver impressora em erro
'5 - ver mensagens

cComando = "31" + Chr(13) + Chr(0)
aMensagensTEF = Array("Inicialização Completa", "Em Intervenção", "Gaveta Aberta ", "Status Ativo (Dia Aberto)", "Em Operação Fiscal", "Operação Fiscal Totalizada e Não Terminada", "Necessita Redução Z", "Em Operação Não Fiscal", "Documento Presente", "Papel Presente", "Erro na Impressora", "Erro de Gravação da Eprom.")

cRetornoFuncao = ""

nRet = EnviaComando(cComando, cResposta, 1024)

'nRet = NCR_VerStatusImpressora(cComando)
nSinalizadores = Array(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
nErroTEF = 0
cMensagensECF = ""

For i = 0 To 11
    nSinalizadores(i) = Val(Mid(cResposta, i + 1, 1))
    If (i = 4 And nSinalizadores(i) = 1) And cFuncaoDesejada Like "*0*" Then
          cRetornoFuncao = cRetornoFuncao + "FISCAL "
    End If
    If (i = 7 And nSinalizadores(i) = 1) And cFuncaoDesejada Like "*0*" Then
        cRetornoFuncao = cRetornoFuncao + "NAO_FISCAL "
    End If
    If cFuncaoDesejada Like "*1*" Then
       If (i = 3) Then
          If nSinalizadores(i) = 1 Then
             cRetornoFuncao = cRetornoFuncao + "DIA_ABERTO "
          Else
             cRetornoFuncao = cRetornoFuncao + "DIA_FECHADO "
         End If
       End If
    End If
    
    If (i = 5 And nSinalizadores(i) = 1) And cFuncaoDesejada Like "*3*" Then
        cRetornoFuncao = cRetornoFuncao + "NAO_TERMINADA"
    End If
    
    If (i = 9 And nSinalizadores(i) = 0) And cFuncaoDesejada Like "*2*" Then
        cRetornoFuncao = cRetornoFuncao + "SEM_PAPEL "
    End If
    If (i = 10 And nSinalizadores(i) = 1) And cFuncaoDesejada Like "*4*" Then
        cRetornoFuncao = cRetornoFuncao + "ERRO_IMPRESSORA "
    End If
    If cFuncaoDesejada Like "*5*" Then
       cMensagensECF = cMensagensECF + aMensagensTEF(i) + IIf(nSinalizadores(i) = 0, "-< NAO >", "-< SIM >") + vbCrLf
    End If
    
Next
If Len(Trim(cMensagensECF)) > 0 Then
    cRetornoFuncao = cMensagensECF
End If

NCR_StatusOperacional = cRetornoFuncao

Exit Function

dkfjdfkj:
MsgBox Err.Description
Resume Next

End Function



Function NCR_UltimaOperacaoFiscal()

On Error GoTo dkfjdfkj
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

cResposta = Space(1024)
nTamanho = 1024

' 1=NumeroCupom Aberto
' 2=Valor venda Liquida
' 3=Valor Recebido


cComando = "30" + Chr(13) + Chr(0)


cRetornoFuncao = ""

nRet = EnviaComando(cComando, cResposta, 1024)


   cNumeroCupomAberto = Mid(cResposta, 2, 6)
   cRetornoFuncao1 = cNumeroCupomAberto


   nValorVendaLiquidaItem = Mid(cResposta, 9, 16)
   cRetornoFuncao2 = Val(Left(nValorVendaLiquidaItem, Len(nValorVendaLiquidaItem) - 2) & "." & Right(nValorVendaLiquidaItem, 2))


   nValorTotalRecebido = Mid(cResposta, 26, 16)
   cRetornoFuncao3 = Val(Left(nValorTotalRecebido, Len(nValorTotalRecebido) - 2) & "." & Right(nValorTotalRecebido, 2))

cRetornoFuncao = cRetornoFuncao1 & "|" & cRetornoFuncao2 & "|" & cRetornoFuncao3

NCR_UltimaOperacaoFiscal = cRetornoFuncao

Exit Function

dkfjdfkj:
MsgBox Err.Description
Resume Next

End Function



 
Function VENDANCR()
nretPorta = NCR_AbrePortaSerial()
RER = NCR_AbreVenda("FERNANDO")
 retr = NCR_VendeItem("0001", "TEF-DINNAMUS", 1, 0.1, "T1")
 djsdk = NCR_FormaDePagamento("1", 0.05)
 
 
End Function

Function NCR_TrataStatusOperacional(ByVal cStatusOperacional As String) As Boolean
On Error GoTo kdjfdkjfk

bRetorno = True

If cStatusOperacional Like "*FISCAL*" Or cStatusOperacional Like "*NAO_FISCAL*" Then
   If cStatusOperacional Like "*_FISCAL*" Then
      nRet = NCR_EncerraOperacaoNaoFiscal()
   Else
      nRet = NCR_EncerraOperacaoFiscal(cStatusOperacional)
   End If
End If


NCR_TrataStatusOperacional = bRetorno

Exit Function
kdjfdkjfk:
MsgBox Err.Description
Resume Next
End Function
Function NCR_VerificarImpressora(bInicio As Boolean) As Boolean
On Error GoTo dkjfdkfjk

    bRetornoTratamento = False
    While Not bRetornoTratamento
             cRetornoOperacional = NCR_StatusOperacional("01234") ' Verifica( Cupom/Dia/Papel/Totalizada/Erro)
             If cRetornoOperacional Like "*SEM_PAPEL*" Or cRetornoOperacional Like "*DIA_FECHADO*" Or cRetornoOperacional Like "*ERRO_IMPRESSORA*" Then
                If cRetornoOperacional Like "*SEM_PAPEL*" Then
                   If MsgBox("Impressora sem papel . Deseja tentar novamente ?", vbYesNo + vbExclamation, "Dinnamus - NCR") = vbNo Then
                      NCR_VerificarImpressora = False
                      bRetornoTratamento = True
                      Exit Function
                  
                   End If
                ElseIf cRetornoOperacional Like "*DIA_FECHADO*" Then
                        MsgBox "O dia fiscal da impressora NCR nao esta aberto. Não é possivel imprimir o cupom fiscal", vbExclamation
                        NCR_VerificarImpressora = False
                        bRetornoTratamento = True
                        Exit Function
                       
                ElseIf cRetornoOperacional Like "*ERRO_IMPRESSORA*" Then
                        If MsgBox("A impressora NCR esta em ERRO. Favor verificar tampa superior e/ou cabeamento. Deseja tentar novamente ?", vbExclamation + vbYesNo) = vbNo Then
                           NCR_VerificarImpressora = False
                           bRetornoTratamento = True
                           Exit Function
                        End If
                End If
             Else
                 If bInicio Then
                    bRetornoTratamento = NCR_TrataStatusOperacional(cRetornoOperacional)
                 Else
                    bRetornoTratamento = True
                 End If
             End If
    Wend
    NCR_VerificarImpressora = bRetornoTratamento
Exit Function

dkjfdkfjk:
MsgBox Err.Description
Resume Next
End Function

Function NCR_RetornaAliquota(cPercentual) As String
On Error GoTo DKFJDKFJDK

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet As Integer
Dim nTamanho As Double

'nretPorta = NCR_AbrePortaSerial()


cResposta = Space(1024)
nTamanho = 1024

If Len(Trim(cPercentual)) = 2 Then
  cPercentualBusca = cPercentual & "00"
Else
  cPercentualBusca = "0" & cPercentual & "00"
End If

cComando = "40" + Chr(13) + Chr(0)

nRet = EnviaComando(cComando, cResposta, 1024)
nRet = NCR_VerStatusImpressora(cComando)

nPosAliquota = InStr(cResposta, cPercentualBusca)
nPosAliquota = 2
If nPosAliquota > 0 Then
   cAliqoutaNCR = "T" & Trim(Str(ContaCaracterAteAPosicao("T", nPosAliquota, cResposta)))
Else
   cAliqoutaNCR = "0"
End If

NCR_RetornaAliquota = cAliqoutaNCR

Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
End Function
Function ContaCaracterAteAPosicao(ByVal cCaracter As String, ByVal nPos As Integer, ByVal cTexto As String) As Integer
On Error GoTo skajdaskj
nContador = 0
For i = 1 To nPos
    cLetra = Mid(cTexto, i, 1)
    If cLetra = cCaracter Then
        nContador = nContador + 1
    End If
Next

ContaCaracterAteAPosicao = nContador
Exit Function
skajdaskj:
MsgBox Err.Description
Resume Next
End Function


