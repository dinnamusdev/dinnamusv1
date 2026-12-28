Attribute VB_Name = "TEF"
Public ControleTEF As String
Public bSituacaoTransacaoTef As Integer
Public ReimprimirFormasdePagamento As Integer
Public statusOnlineECF As String
Public StatusRelAdministracao As String
Public ativacao As Integer
Public cMsg1Cupom, cMsg2Cupom, cMsg3Cupom


Function CriarArquivo(NomeDoArquivo As String) As Integer
On Error GoTo dfkjdfkj

nArquivoLivre = FreeFile

Open NomeDoArquivo For Binary As #nArquivoLivre
CriarArquivo = nArquivoLivre

Exit Function
dfkjdfkj:
MsgBox Err.Description & "-CriaArquivo", vbInformation, "TEF DinnamuS"
CriarArquivo = 0
Exit Function
End Function
Function GravaLinhaNoArquivo(ByVal nArquivo As Integer, ByVal cLinha As String) As Integer
On Error GoTo dkjfdkj

Put #nArquivo, , cLinha

GravaLinhaNoArquivo = 1

Exit Function
dkjfdkj:
MsgBox Err.Description & " - GravaLinhaNoArquivo"

GravaLinhaNoArquivo = 0
Exit Function
End Function

Function MudarNome(cNomeArquivo As String, Optional cPastaTrab As String) As Integer

On Error GoTo sdjfdkj

If Len(Trim(cPastaTrab)) > 0 Then
  cCaminhoTEF_REQ = cPastaTrab
Else
    cCaminhoTEF_REQ = PastaTEF_REQ & "\"
End If

If UCase(Dir(cCaminhoTEF_REQ & "intpos.001")) = "INTPOS.001" Then
   ExcluirTemporario (cCaminhoTEF_REQ & "intpos.001")
   
   MudarNome = 0
   Exit Function
End If

Name cNomeArquivo As cCaminhoTEF_REQ & "intpos.001"
MudarNome = 1


Exit Function
sdjfdkj:
MudarNome = 0
Exit Function
End Function

Public Function LerArquivo2(cNomeArquivo As String, Optional frmForm As Form) As String
On Error GoTo kdjsjdk
'Dim aNomeArquivoSemCaminho As Variant
Dim cConteudoArquivo As String
'Dim nTamanhoArquivo  As double
Dim ObjFSO As New FileSystemObject
Dim FsoLinha As TextStream
'Dim nlinha As double
'Dim nTotalLido As double

'nTotalLido = 0
'aNomeArquivoSemCaminho = Split(cNomeArquivo, "\")

Set FsoLinha = ObjFSO.OpenTextFile(cNomeArquivo, ForReading, False, TristateUseDefault)

'nTamanhoArquivo = FileLen(cNomeArquivo)

LerArquivo2 = FsoLinha.ReadAll

'Exit Function
'While Not FsoLinha.AtEndOfStream
'      linha = FsoLinha.ReadLine
'      nTotalLido = nTotalLido + Len(linha)
'      'cConteudoArquivo = cConteudoArquivo & linha & vbCrLf
'      DoEvents
'      If Not frmForm Is Nothing Then
'          frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round2((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
'      End If
'      nlinha = 1 + nlinha
'Wend'


        
Exit Function
kdjsjdk:
MsgBox Err.Description
End Function
Public Function AbrirArquivo_FSO_2(cNomeArquivo As String) As TextStream
On Error GoTo kdjsjdk

Dim ObjFSO As New FileSystemObject
'Dim FsoLinha As TextStream

Set AbrirArquivo_FSO_2 = ObjFSO.OpenTextFile(cNomeArquivo, ForReading, False, TristateUseDefault)


Exit Function
kdjsjdk:
MsgBox Err.Description
End Function
Public Function LerArquivo_FSO_2(FsoLinha As TextStream) As String
On Error GoTo kdjsjdk

LerArquivo_FSO_2 = FsoLinha.ReadLine
        
Exit Function
kdjsjdk:
MsgBox Err.Description
End Function


Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form, Optional bNaoColocaCRFL As Boolean) As String
On Error GoTo SDKJDFKJ

    nArquivoLivre = FreeFile
    
    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Open cNomeDoArquivo For Input As #nArquivoLivre
     
    cLetra = " "
    nTamanhoArquivo = FileLen(cNomeDoArquivo)
    nTotalLido = 0
    aNomeArquivoSemCaminho = Split(cNomeDoArquivo, "\")
    While Not EOF(nArquivoLivre)
            DoEvents
            Line Input #nArquivoLivre, cLetra
            nTotalLido = nTotalLido + Len(cLetra)
            If Not frmForm Is Nothing Then
              frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round2((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
            End If
     
            cConteudoDoArquivo = cConteudoDoArquivo & cLetra & IIf(Not bNaoColocaCRFL, Chr(10) & Chr(13), "")
            
            
    Wend
    If Not frmForm Is Nothing Then
       frmForm.status_leitura = ""
    End If
    Close #nArquivoLivre
     
    LerArquivo = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
LerArquivo = Err.Number
Exit Function
End Function

Function LerConteudoArquivo_IntPos_sts(cConteudo As String) As String
On Error GoTo dfkjdfjk

For i = 1 To Len(cConteudo)
    
Next

Exit Function
dfkjdfjk:
MsgBox Err.Description
Resume Next
End Function


Function RotinaDeVerificacaoDoGP(Optional cForm As String) As Variant
On Error GoTo fdkfkj
    
    'Criação do Arquivo Temporario
    
    If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("tipotef").Value), 1, Form1.lojaAtual.Recordset.Fields("tipotef").Value) <> 1 Then ' Nao é TEF Discado'
       dData = Format(Mid(cDados, 1, 2) & "/" & Mid(cDados, 3, 2) & "/" & Year(date), "dd/mm/yyyy")
       chora = Mid(cDados, 5, 2) & ":" & Mid(cDados, 7, 2) & ":" & Mid(cDados, 9, 2)
       RotinaDeVerificacaoDoGP = Array(1, dData & " às " & chora)
       Exit Function
    End If
    
   If LCase(cForm) <> "checkout" Then
      Orcamento.Enabled = False
   End If
   mensagem_usuario = ""
      
   If (Len(FileSystem.Dir("c:\tef_dial\tef_dial.exe")) > 0) Then
        nRet = Shell("c:\tef_dial\tef_dial.exe", vbHide)
   Else
        RotinaDeVerificacaoDoGP = Array(2, 0)
        Exit Function
   End If
      
    nArquivoTemp = CriarArquivo(PastaTEF_REQ & "\intpos.tmp")
    If nArquivoTemp = 0 Then
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
     If GravaLinhaNoArquivo(nArquivoTemp, "000-000 = ATV" + Chr(13) + Chr(10)) = 0 Then
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
    
    cIdentificacao = Format(Time(), "HHMMSS")
    If GravaLinhaNoArquivo(nArquivoTemp, "001-000 = " + cIdentificacao + Chr(13) + Chr(10)) = 0 Then
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
    If GravaLinhaNoArquivo(nArquivoTemp, "999-999 = 0" + Chr(13) + Chr(10)) = 0 Then
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
    'Fechar Arquivo Temporario
    Close #nArquivoTemp
    
    'Mudar Nome do Arquivo Para Intpos.001
    Tempoinicial = Time
    
    nTentativas = 10
MudarNome:
    DoEvents
    nMudarNome = MudarNome(PastaTEF_REQ & "\intpos.tmp")
    
    nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
    mensagem_usuario = "Verificando GP, Aguarde....." & nTempoDecorrido
     
     
    If nMudarNome = 0 And nTempoDecorrido <= 7 Then
       nTentativas = nTentativas - 1
       GoTo MudarNome
    End If
    
    mensagem_usuario = ""
    
    If nTentativas = 0 Then
       MsgBox "Foram Feitas 10(dez) tentativas para abrir o arquivo de Transação, porêm este, pode estar em Uso pelo Gerenciador Padrão. Aguarde Alguns Instantes e tente Novamente.CASO O PROBLEMA PERSISTA , ENTRE EM CONTATO COM O SUPORTE DTI-INFORMÁTICA", vbInformation, "TEF DinnamuS"
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
    
    Tempoinicial = Time
    Tempoinicial2 = Time


LerNovamente:
    
    cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.sts")
    
    DoEvents
    
    If cConceudoDoarquivo = "53" Then
        nTempoDecorrido1 = DateDiff("S", Tempoinicial2, Time)
        If nTempoDecorrido1 <= 7 Then
           mensagem_usuario = "Verificando GP, Aguarde....." & nTempoDecorrido1
           GoTo LerNovamente
       End If
       RotinaDeVerificacaoDoGP = Array(0, 0)
       mensagem_usuario = ""
       Exit Function
    End If
    
    If Not cConceudoDoarquivo Like "*" & cIdentificacao & "*" Then
       nTempoDecorrido2 = DateDiff("S", Tempoinicial, Time)
       If nTempoDecorrido2 <= 7 Then
          mensagem_usuario = "Verificando GP, Aguarde....." & nTempoDecorrido2
          GoTo LerNovamente
       End If
       RotinaDeVerificacaoDoGP = Array(0, 0)
       Exit Function
    End If
    
    
    Tempoinicial2 = Time
LerNovamenteAtivo:
    
    cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\ativo.001")
    
    If cConceudoDoarquivo = "53" Then
       nTempoDecorrido2 = DateDiff("S", Tempoinicial2, Time)
       If nTempoDecorrido2 <= 7 Then
          mensagem_usuario = "Verificando GP, Aguarde....." & nTempoDecorrido2
          GoTo LerNovamenteAtivo
       End If
       RotinaDeVerificacaoDoGP = Array(0, 0)
       mensagem_usuario = ""
       Exit Function
    Else
       cDados = ExtraiDados("016", cConceudoDoarquivo)
       If Len(cDados) > 0 Then
          dData = Format(Mid(cDados, 1, 2) & "/" & Mid(cDados, 3, 2) & "/" & Year(date), "dd/mm/yyyy")
          chora = Mid(cDados, 5, 2) & ":" & Mid(cDados, 7, 2) & ":" & Mid(cDados, 9, 2)
          RotinaDeVerificacaoDoGP = Array(1, dData & " às " & chora)
       Else
           RotinaDeVerificacaoDoGP = Array(0, 0)
           Exit Function
       End If
    End If

Exit Function
fdkfkj:
MsgBox Err.Description & "-RotinaVerificacaoDoGP"
Resume Next
End Function


Function ExtraiDados(ByVal cComando As String, ByVal cConteudo As String) As String
On Error GoTo kfdjk

cDados = ""
cComando = cComando & "-"
nPos1 = InStr(1, cConteudo, cComando)
   
If nPos1 > 0 Then
   nPos1 = nPos1 + Len(cComando) + 5
   nPos2 = InStr(nPos1, cConteudo, Chr(10))
   If nPos2 > 0 Then
      cDados = Mid(cConteudo, nPos1, nPos2 - nPos1)
   End If
End If
ExtraiDados = cDados

Exit Function
kfdjk:
MsgBox Err.Description & " ExtraiDados"
Resume Next
End Function

Function ExcluirTemporario(cNomeArquivo As String) As Integer
On Error GoTo DKJFJK
   
   Kill (cNomeArquivo)
   ExcluirTemporario = 1

Exit Function
DKJFJK:
ExcluirTemporario = 0
Exit Function
End Function


Function VerSeExisteTransacaoPendente(Optional cForm As String) As Integer
On Error GoTo dfjkdfjk

nTentativaAtivarGP = 0
VerificaGp:
nTentaAtivarGP = 0
aStatusGp = 0

If nTentativaAtivarGP <= 3 Then
    aStatusGp = RotinaDeVerificacaoDoGP(cForm)
    If aStatusGp(0) = 0 Then
       RER = mensagem_tef("Gerenciador Padrão não esta ativo e sera Ativado pelo DinnamuS", 50)
       nTentativaAtivarGP = nTentativaAtivarGP + 1
       nRet = Shell("c:\tef_dial\tef_dial.exe", vbHide)
       GoTo VerificaGp
    End If
Else
    MsgBox "Não foi possivel iniciar o Gerenciador Padrão. Entre em contato com a Integradora", vbExclamation
    VerSeExisteTransacaoPendente = 0
    Exit Function
End If



Tempoinicial2 = Time
LerNovamenteIntPos001:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.001")

DoEvents


cTipoOperacao = Trim(ExtraiDados("000", cConceudoDoarquivo))
cSalvaConteudoDoAquivo = cConceudoDoarquivo

If cTipoOperacao = "CRT" Or cTipoOperacao = "ADM" Then 'Foi interrompido uma venda  ou adm
   
            'IMPRIME A VARIAVEL cMensagem CONTENDO COMPROVANTE DE COMPRA
      cNumeroCupomFiscal = Space(6)

      If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
         RetornoBematech = Bematech_FI_NumeroCupom(cNumeroCupomFiscal)
         nretNumeroCupom = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
         If nretNumeroCupom < 1 Then
            If MsgBox("Não foi possivel finalizar a TRANSFERÊNCIA TEF pendente. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                nRetControleCupomFiscal = True
                CupomBematech2 = False
                RetornoBematech = CancelamentoCupomBematechNoMeio
                Exit Function
            End If
         End If
      ElseIf vECF = "Corisco" Then

      ElseIf vECF = "NCR" Then
    
      ElseIf vECF = "Daruma" Then
         nretNumeroCupom = Daruma_FIR_NumeroCupom(cNumeroCupomFiscal)
      End If

      nNumeroDoCupomFiscal = cNumeroCupomFiscal '(002-000) Usar funcao da impressora fiscal para obter o numero
      cRede = ExtraiDados("010", cSalvaConteudoDoAquivo) '(010-000)
      cNSU = ExtraiDados("012", cSalvaConteudoDoAquivo) '(012-000)
      cValor = Trim((ExtraiDados("003", cSalvaConteudoDoAquivo))) '(003-000)
      
      cFinalizacao = ExtraiDados("027", cSalvaConteudoDoAquivo) '(027-000)
      
      
      If NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValor) = 0 Then
         nRet = mensagem_tef("Transação não pode ser cancelada", 5, "S")
      End If
      ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
'ElseIf cTipoOperacao = "ADM" Then 'Foi interrompido uma operacao ADMINISTRATIVA

End If
Exit Function
dfjkdfjk:
MsgBox Err.Description & "-VerSeExisteTransacaoPendente"
Resume Next
End Function

Function ConverteStringParaValor(cValor As String) As Currency
On Error GoTo sjksdjksd
If Len(Trim(cValor)) >= 3 Then
   cDecimal = Right(cValor, 2)
   cInteiro = Left(cValor, Len(cValor) - 2)
   cExpressao = cInteiro + "." + cDecimal
   nValor = CCur(cExpressao)
   If CCur(cValor) = nValor Then
      cInteiro = Left(cValor, Len(cValor) - 2)
      cExpressao = cInteiro + "," + cDecimal
      nValor = CCur(cExpressao)
   End If
   ConverteStringParaValor = nValor
Else
   ConverteStringParaValor = 0
End If
Exit Function
sjksdjksd:
MsgBox Err.Description & "-ConverteStringParaValor"
Resume Next
End Function
 


Function MontaCampoNovo(cCampo, cConteudo) As String
On Error GoTo akjaksjkj
cRetorno = ""
If cCampo Like "###-###" Then
   cRetorno = cCampo & " = " & cConteudo & "¨"
End If

MontaCampoNovo = cRetorno

Exit Function
akjaksjkj:
MsgBox Err.Description
Resume Next


End Function
Function ContaCaracteres(cString As String, cCaracter As String) As Integer
On Error GoTo sdkjdfkdjk

Dim nNumero  As Integer
For i = 1 To Len(cString)
    cLetra = Mid(cString, i, 1)
    If cLetra = cCaracter Then
       nNumero = nNumero + 1
    End If
Next

ContaCaracteres = nNumero

Exit Function
sdkjdfkdjk:
MsgBox Err.Description
Resume Next
End Function
Function RetornaCamposNovos(ByVal aCampoNovos As String, ByVal nNumeroCamposNovos As Integer) As String
On Error GoTo ksjdksjdk

aMatriz = Split(aCampoNovos, "¨")
cRetornoFuncao = ""
For i = 0 To nNumeroCamposNovos - 1
    cRetornoFuncao = cRetornoFuncao + aMatriz(i) + vbCrLf
Next
RetornaCamposNovos = cRetornoFuncao
Exit Function
ksjdksjdk:
MsgBox Err.Description & " - RetornaCamposNovos"
Resume Next
End Function
Function VerSeAImpressoraEstaLigada2() As Boolean
On Error GoTo dkjfdkdjk

lImpressoraLigada = True

lFicaNoLaco = True

While lFicaNoLaco
    If Daruma_FI_VerificaImpressoraLigada() <> 1 Then
       If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbNo Then
          lFicaNoLaco = False
          lImpressoraLigada = False
       End If
    Else
        lFicaNoLaco = False
    End If

Wend


VerSeAImpressoraEstaLigada2 = lImpressoraLigada

Exit Function
dkjfdkdjk:
MsgBox Err.Description
Resume Next

End Function
Function IniciarVendaTEF(ByVal cDocumento As String, ByVal cValor As Currency, Optional ByVal cCampoNovos As String, Optional ByVal nNumeroCamposNovos As Integer, Optional ByVal cNomeFormaPagamento As String, Optional cForm As String, Optional cMensagemFechamento As String, Optional cDOcNotaFiscalCidada As String, Optional cNomeNotaFiscalCidada As String) As Integer
On Error GoTo dfgkjsada
Dim cOOInicial As String
mensagem_usuario = ""
If cForm <> "Checkout" Then
   Orcamento.Enabled = False
End If

nRet = 1 'VerSeExisteTransacaoPendente(cForm)

If Not IsNumeric(cValor) Or Len(Trim(cDocumento)) = 0 Then
   IniciarVendaTEF = 0
   Exit Function
End If
 
If CCur(cValor) < 0.01 Then
   IniciarVendaTEF = 0
   nRet = mensagem_tef("Não e possivel realizar a transação com valor zerado", 5)
   IniciarVendaTEF = 0
   Exit Function
End If

cValorVenda = FormatarNumero(cValor)
nTentaAtivarGP = 0
aStatusGp = 0

aStatusGp = RotinaDeVerificacaoDoGP(cForm)
If aStatusGp(0) = 0 Then
   RER = mensagem_tef("Gerenciador Padrão não esta ativo e sera Ativado pelo DinnamuS", 50)
   nRet = Shell("c:\tef_dial\tef_dial.exe", vbHide)
   aStatusGp = RotinaDeVerificacaoDoGP("Checkout")
   If aStatusGp(0) = 0 Then
      nretr = mensagem_tef("O Gerenciador padrão não pode ser ativado ", 50)
      nRet = Shell("c:\tef_dial\tef_dial.exe", vbHide)
      IniciarVendaTEF = 0
      If MsgBox("A venda não pode ser concluida. Deseja mudar a forma de pagamento ? ", vbYesNo + vbExclamation, "TEF DinnamuS") = vbYes Then
         IniciarVendaTEF = 0
         bSituacaoTransacaoTef = 2
         Exit Function
      Else
         If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
            RetornoBematech = CancelamentoCupomBematechNoMeio
         ElseIf vECF = "Elgin X5,600,FIT" Then
                    CancelamentoCupomElginNoMeio
         ElseIf vECF = "SWEDA MFD STxxxx" Then
                ECF_CancelaCupomMFD "", "", ""
         ElseIf vECF = "Daruma" Then
            Daruma_FI_CancelaCupom
         ElseIf vECF = "Daruma Framework" Then
                iCFCancelar_ECF_Daruma
         End If
         bSituacaoTransacaoTef = 0
      End If
      Exit Function
    End If
ElseIf aStatusGp(0) = 2 Then
    RER = mensagem_tef("Gerenciador Padrão não esta INSTALADO NO COMPUTADOR. Favor entrar em contato com a Integradora.", 5)
    bSituacaoTransacaoTef = 0
    Exit Function
End If

nArquivoTemp = CriarArquivo(PastaTEF_REQ & "\intpos.tmp")
If nArquivoTemp = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   RotinaDeVerificacaoDoGP = Array(0, 0)
   Exit Function
End If

cIdentificacao = Trim(Str(Second(Time)))
cLinha1 = "000-000 = CRT" + Chr(13) + Chr(10)
cLinha2 = "001-000 = " + cIdentificacao + Chr(13) + Chr(10)
cLinha3 = "002-000 = " + cDocumento + Chr(13) + Chr(10)
cLinha4 = "003-000 = " + Replace(Replace(cValorVenda, ",", ""), ".", "") + Chr(13) + Chr(10)
cLinha5 = "999-999 = 0" + Chr(13) + Chr(10)
cDadosArquivo = cLinha1 + cLinha2 + cLinha3 + cLinha4 + cLinha5


'nArquivoLog = CriarArquivo("c:\tef_dial\temp\" & cDocumento & "_intpos.tmp")

'GravaLinhaNoArquivo nArquivoLog, cDadosArquivo

'Close #nArquivoLog
   'ExcluirTemporario ("c:\tef_dial\temp\" & cDocumento & "_intpos.tmp")
   'Exit Function
'End If


If GravaLinhaNoArquivo(nArquivoTemp, cDadosArquivo) = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   Exit Function
End If



Close #nArquivoTemp

nTentativas = 10
Tempoinicial = Time
MudarNome:
DoEvents
nMudarNome = MudarNome(PastaTEF_REQ & "\intpos.tmp")

nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
mensagem_usuario = "Arquivo Ocupado, Aguarde....." & nTempoDecorrido
bSituacaoTransacaoTef = 0
 
If nMudarNome = 0 And nTempoDecorrido <= 7 Then
   nTentativas = nTentativas - 1
   GoTo MudarNome
End If

mensagem_usuario = ""

If nTentativas = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   IniciarVendaTEF = 0
   Exit Function
End If

'Aguarda Retorno do Arquivo INTPOS.STS ***********
Tempoinicial2 = Time
LerNovamente:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.sts")

DoEvents

If cConceudoDoarquivo = "53" Then
    nTempoDecorrido1 = DateDiff("S", Tempoinicial2, Time)
    If nTempoDecorrido1 <= 7 Then
      GoTo LerNovamente
   End If
   IniciarVendaTEF = 0
   Exit Function
End If

'If Trim(ExtraiDados("001", cConceudoDoarquivo)) = cIdenticacao > 0 Then
'   nTempoDecorrido2 = DateDiff("S", Tempoinicial, Time)
 '  If nTempoDecorrido2 <= 7 Then
 '     GoTo LerNovamente
 '  End If
 '  IniciarVendaTEF = 0
 '  MsgBox "Gerenciador Padrao não esta ativo", vbInformation, "TEF DinnamuS"
'   Exit Function
'End If
 
'Aguarda Retorno do Arquivo INTPOS.001 ***********
Tempoinicial2 = Time
LerNovamenteIntPos001:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.001")

DoEvents

If Trim(ExtraiDados("001", cConceudoDoarquivo)) <> cIdentificacao Then
    Debug.Print "Procurando Intpos " & Time
    GoTo LerNovamenteIntPos001
Else
    Debug.Print "OK Intpos " & Time
End If
 
'Verificando mensagem para o operador************************************
mensagem_usuario = ""
cTexto = Trim(ExtraiDados("030", cConceudoDoarquivo))
cMensagemUsuario = ""

While Len(cTexto) > 0
      cMensagemUsuario = cMensagemUsuario + cTexto + (Chr(13) + Chr(10))
      cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "030-000", "DDD-DDD", 0)
      cTexto = ExtraiDados("030", cConceudoDoarquivo)
Wend
' Texto especial ao operador ************************************

cTexto = Trim(ExtraiDados("031", cConceudoDoarquivo))

While Len(cTexto) > 0
      cMensagemUsuario = cMensagemUsuario + cTexto + (Chr(13) + Chr(10))
      cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "031-000", "DDD-DDD", 0)
      cTexto = ExtraiDados("031", cConceudoDoarquivo)
Wend

'************************
    cConceudoDoarquivoTESTE = cConceudoDoarquivo
    cTextoECF = Trim(ExtraiDados("029", cConceudoDoarquivoTESTE))
    cMensagemImpressa = ""
      
    While Len(cTextoECF) > 0
          cMensagemImpressa = cMensagemImpressa + cTexto + (Chr(13) + Chr(10))
          cConceudoDoarquivoTESTE = Substitui(cConceudoDoarquivoTESTE, "029-", "DDD-", 1)
          cTextoECF = ExtraiDados("029", cConceudoDoarquivoTESTE)
    Wend

'*************
If cForm <> "Checkout" Then
Orcamento.naofaz = "S"
End If

If Len(Trim(cMensagemUsuario)) > 0 Then
   If vECF = "Daruma" Then
      Daruma_TEF_SetFocus ("TEF")
   End If
   If Len(Trim(cMensagemImpressa)) > 0 Then
      ret = mensagem_tef(cMensagemUsuario, 5, "S")
   Else
      ret = mensagem_tef(cMensagemUsuario, 35)
   End If
Else
   If vECF = "Daruma" Then
      Daruma_TEF_SetFocus ("TEF")
   End If
   If Len(Trim(cMensagem)) > 0 Then
      nRet = mensagem_tef("Imprimindo...", 2)
   End If
End If

'Verificando 028-000 ***********************************************************

cVaiImprimirTEF = "S"
cVerSeAprovouVenda = Trim(ExtraiDados("009", cConceudoDoarquivo)) '(012-000)

IniciarVendaTEF = 1
If Trim(cVerSeAprovouVenda) = "0" Then
   
'****************** novo bloco (FORMA DE PAGAMENTO)
         
         If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
            Dim nRetControleCupomFiscalBematech As Boolean
            Dim vRetornoECF As Integer
            
            If Int(cValor) = cValor Then
               txtforma = Int(cValor) & "00"
            Else
               txtforma = tiraVirgula(Format(cValor, "###.00"))
            End If
            
            nRetControleCupomFiscalBematech = False
            
            If VerSeAImpressoraBematechEstaLigada Then
                While nRetControleCupomFiscalBematech = False
                      RetornoBematech = Bematech_FI_EfetuaFormaPagamento(cNomeFormaPagamento, cValorVenda)
                      vRetornoECF = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
                      If vRetornoECF < 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalBematech = True
                             cVerSeAprovouVenda = ""
                             GoTo pulaBloco
                         End If
                      Else
                         nRetControleCupomFiscalBematech = True
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
               GoTo pulaBloco
            End If
         ElseIf vECF = "SWEDA MFD STxxxx" Then
            Dim nRetControleCupomFiscalSweda As Boolean
            Dim vRetornoECFSweda As Integer
            
            If Int(cValor) = cValor Then
               txtforma = Int(cValor) & "00"
            Else
               txtforma = tiraVirgula(Format(cValor, "###.00"))
            End If
            
            nRetControleCupomFiscalSweda = False
            
            If VerSeAImpressoraSweedaEstaLigada Then
                While nRetControleCupomFiscalSweda = False
                     'MsgBox cNomeFormaPagamento & " " & cValor
                      RetornoBematech = ECF_EfetuaFormaPagamento(cNomeFormaPagamento, cValorVenda)
                      'vRetornoECFSweda = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Finalizando Cupom Fiscal", False)
                      If RetornoBematech < 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalSweda = True
                             cVerSeAprovouVenda = ""
                             GoTo pulaBloco
                         End If
                      Else
                         nRetControleCupomFiscalSweda = True
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
               GoTo pulaBloco
            End If
         ElseIf vECF = "Elgin X5,600,FIT" Then
            Dim nRetControleCupomFiscalElgin As Boolean
            Dim vRetornoECFElgin As Integer
            
            If Int(cValor) = cValor Then
               txtforma = Int(cValor) & "00"
            Else
               txtforma = tiraVirgula(Format(cValor, "###.00"))
            End If
            
            nRetControleCupomFiscalElgin = False
            
            If VerSeAImpressoraElginEstaLigada Then
                While nRetControleCupomFiscalElgin = False
                      RetornoBematech = Elgin_EfetuaFormaPagamento(cNomeFormaPagamento, cValorVenda)
                      vRetornoECFElgin = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Finalizando Cupom Fiscal", False)
                      If vRetornoECFElgin < 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalElgin = True
                             cVerSeAprovouVenda = ""
                             GoTo pulaBloco
                         End If
                      Else
                         nRetControleCupomFiscalElgin = True
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
               GoTo pulaBloco
            End If
         ElseIf vECF = "NCR" Then
            
                  
                  bRetFormaPagto = False
                  While Not bRetFormaPagto
                        bRetFormaPagto = NCR_FormaDePagamento(cNomeFormaPagamento, cValorVenda)
                        If Not bRetFormaPagto Then
                           If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                              cVerSeAprovouVenda = ""
                              GoTo pulaBloco
                           End If
                        End If
                 Wend
                 
            
        ElseIf vECF = "Daruma Framework" Then
            If DarumaFramework_VerificarImpLigada Then
                  nRetVendeItemCupom = True
                  While nRetVendeItemCupom
                        nRetVendeItemCupom = iCFEfetuarPagamento_ECF_Daruma(cNomeFormaPagamento, cValorVenda, "") <> 1
                        If nRetVendeItemCupom Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                               cVerSeAprovouVenda = ""
                               GoTo pulaBloco
                            End If
                        End If
                  Wend
            Else
               cVerSeAprovouVenda = ""
               GoTo pulaBloco
            End If
        
        ElseIf vECF = "Daruma" Then
            If VerSeAImpressoraEstaLigada Then
                  nRetVendeItemCupom = True
                  While nRetVendeItemCupom
                        nRetVendeItemCupom = Daruma_FI_EfetuaFormaPagamento(cNomeFormaPagamento, cValorVenda) <> 1
                        If nRetVendeItemCupom Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                               cVerSeAprovouVenda = ""
                               GoTo pulaBloco
                            End If
                        End If
                  Wend
            Else
               cVerSeAprovouVenda = ""
               GoTo pulaBloco
            End If
         End If
         
'****************************** (FECHAMENTO CUPOM)

         If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
            Dim nRetControleCupomFiscalBematech2 As Boolean
            Dim vRetornoECF2 As Integer
            nRetControleCupomFiscalBematech2 = False
            
            cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DinnamuS - Automação", Form1.lojaAtual.Recordset!mensagem)
            
            If VerSeAImpressoraBematechEstaLigada Then
                While nRetControleCupomFiscalBematech2 = False
                      RetornoBematech = Bematech_FI_TerminaFechamentoCupom(cMensagemFechamento)
                      vRetornoECF2 = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
                      If vRetornoECF2 < 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalBematech2 = True
                             cVerSeAprovouVenda = ""
                         End If
                      Else
                            Dim cOOFinal As String
                            cOOFinal = String(6, " ")
                            Bematech_FI_NumeroCupom cOOFinal
                            AtualizarCOOVenda Orcamento.dDaoDinnamus, CDbl(cDocumento), cOOFinal
                            
                            NumeroSerie = Space(16)
                    
                            Bematech_FI_NumeroSerie (NumeroSerie)
                            
                            If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                                NotaFiscalCidada_Registrar cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), cOOFinal, date, cValor, cDocumento
                            End If
                            
                            nRetControleCupomFiscalBematech2 = True
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
            End If
         ElseIf vECF = "SWEDA MFD STxxxx" Then
            Dim nRetControleCupomFiscalSweda2 As Boolean
            'Dim vRetornoECF2 As Integer
            nRetControleCupomFiscalSweda2 = False
            
            cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DinnamuS - Automação", Form1.lojaAtual.Recordset!mensagem)
            
            If VerSeAImpressoraSweedaEstaLigada Then
                While nRetControleCupomFiscalBematech2 = False
                      RetornoBematech = ECF_TerminaFechamentoCupom(cMensagemFechamento)
                      If RetornoBematech <> 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalBematech2 = True
                             cVerSeAprovouVenda = ""
                         End If
                      Else
                         nRetControleCupomFiscalBematech2 = True
                         
                         If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                             NumeroSerie = Space(15)
                             cOOInicial = Space(6)
                             ECF_NumeroSerie NumeroSerie
                             ECF_RetornaCOO cOOInicial
                             NotaFiscalCidada_Registrar cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), CStr(cOOInicial), date, cValor, cDocumento
                         End If
                         
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
            End If
        ElseIf vECF = "Elgin X5,600,FIT" Then
            Dim nRetControleCupomFiscalElgin2 As Boolean
            'Dim vRetornoECF2 As Integer
            nRetControleCupomFiscalSweda2 = False
            
            cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DinnamuS - Automação", Form1.lojaAtual.Recordset!mensagem)
            
            If VerSeAImpressoraElginEstaLigada Then
                While nRetControleCupomFiscalElgin2 = False
                      RetornoBematech = Elgin_TerminaFechamentoCupom(cMensagemFechamento)
                      If RetornoBematech <> 1 Then
                         If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                             nRetControleCupomFiscalElgin2 = True
                             cVerSeAprovouVenda = ""
                         End If
                      Else
                         nRetControleCupomFiscalElgin2 = True
                      End If
                Wend
            Else
               cVerSeAprovouVenda = ""
            End If
         ElseIf vECF = "NCR" Then
         
                bRetEncerraCupom = False
                If IsEmpty(cMsg3Cupom) Then cMsg3Cupom = "TEF DINNAMUS"
                
                While Not bRetEncerraCupom
                          bRetEncerraCupom = NCR_FechaCupomFiscal(cMsg1Cupom, Trim(cMsg2Cupom), cMsg3Cupom)
                          If Not bRetEncerraCupom Then
                            If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                               cVerSeAprovouVenda = ""
                               bRetEncerraCupom = True
                            End If
                          End If
                Wend
        ElseIf vECF = "Daruma" Then
            If VerSeAImpressoraEstaLigada Then
                  nRetVendeItemCupom = True
                  While nRetVendeItemCupom
                        cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DinnamuS - Automação", Form1.lojaAtual.Recordset!mensagem)
                        nRetVendeItemCupom = Daruma_FI_TerminaFechamentoCupom(cMensagemFechamento) <> 1
                        If nRetVendeItemCupom Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                               cVerSeAprovouVenda = ""
                               nRetVendeItemCupom = False
                            End If
                        Else
                            
                            cOOInicial = String(6, " ")
                            
                            Daruma_FI_NumeroCupom cOOInicial
                            
                            AtualizarCOOVenda Orcamento.dDaoDinnamus, CDbl(cDocumento), cOOInicial
                            
                        End If
                  Wend
            Else
               cVerSeAprovouVenda = ""
            End If
         ElseIf vECF = "Daruma Framework" Then
            If DarumaFramework_VerificarImpLigada Then
                  nRetVendeItemCupom = True
                  While nRetVendeItemCupom <> 1
                  
                        cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "DinnamuS - Automação", Form1.lojaAtual.Recordset!mensagem)
                        
                        nRetVendeItemCupom = iCFEncerrar_ECF_Daruma("0", cMensagemFechamento)
                        If nRetVendeItemCupom <> 1 Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                               cVerSeAprovouVenda = ""
                               nRetVendeItemCupom = False
                            End If
                        End If
                  Wend
                  
                  
            
                  If nRetVendeItemCupom = 1 Then
                     NumeroSerie = Darumaframework_NumeroSerieECF()
                     cOOInicial = Darumaframework_COO_ATUAL_ECF()
                     AtualizarCOOVenda Orcamento.dDaoDinnamus, CDbl(cDocumento), cOOInicial
                     If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                        NotaFiscalCidada_Registrar cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), cOOInicial, date, CCur(cValor), cDocumento
                     End If
                  End If
            Else
               cVerSeAprovouVenda = ""
            End If
         End If

'***************************
pulaBloco:
     '******************
Else
   'desenvolver a rotina para mudar a forma de pagamento.
   If MsgBox("A venda não pode ser concluida. Deseja mudar a forma de pagamento ? ", vbYesNo + vbExclamation, "TEF DinnamuS") = vbYes Then
      cVerSeAprovouVenda = ""
      bSituacaoTransacaoTef = 2
   Else
      cVerSeAprovouVenda = ""
      
      If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        If VerSeAImpressoraBematechEstaLigada Then
            RetornoBematech = CancelamentoCupomBematechNoMeio
            bSituacaoTransacaoTef = 3
        End If
      ElseIf vECF = "SWEDA MFD STxxxx" Then
        
      ElseIf vECF = "NCR" Then
      
             bRetEncerramento = NCR_EncerraOperacaoFiscal("FISCAL")
      ElseIf vECF = "Elgin X5,600,FIT" Then
        If VerSeAImpressoraElginEstaLigada Then
           Elgin_CancelaCupom
           bSituacaoTransacaoTef = 3
        End If
      ElseIf vECF = "Daruma" Then
        If VerSeAImpressoraEstaLigada Then
           Daruma_FI_CancelaCupom
           bSituacaoTransacaoTef = 3
        End If
      ElseIf vECF = "Daruma Framework" Then
        If DarumaFramework_VerificarImpLigada Then
           iCFCancelar_ECF_Daruma
           bSituacaoTransacaoTef = 3
        End If
        
      End If
      
   End If
End If


cTexto028 = Trim(ExtraiDados("028", cConceudoDoarquivo))


If Val(cTexto028) = 0 Then ' Nao existe Nenhum comprovante de venda para ser impresso
   IniciarVendaTEF = 0
   ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
   Exit Function
Else
'Existe linhas a serem impressas pelo operador
volta:

    cSalvaConteudoDoAquivo = cConceudoDoarquivo
    
    cTexto = Trim(ExtraiDados("029", cConceudoDoarquivo))
    cMensagem = ""
      
    While Len(cTexto) > 0
          cMensagem = cMensagem + cTexto + (Chr(13) + Chr(10))
          cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "029-", "DDD-", 1)
          cTexto = ExtraiDados("029", cConceudoDoarquivo)
    Wend
    
    'OBTEM DADOS SOBRE A SITUACAO DA TRANSACAO 009-000 (0-APROVADA)
    cSituacaoTransacao = ExtraiDados("009", cSalvaConteudoDoAquivo)
    
    
    'IMPRIME A VARIAVEL cMensagem CONTENDO COMPROVANTE DE COMPRA
    nNumeroDoCupomFiscal = cDocumento  '(002-000) Usar funcao da impressora fiscal para obter o numero
    cRede = ExtraiDados("010", cSalvaConteudoDoAquivo) '(010-000)
    cNSU = ExtraiDados("012", cSalvaConteudoDoAquivo) '(012-000)
    cFinalizacao = ExtraiDados("027", cSalvaConteudoDoAquivo) '(027-000)
    cValorVendaCupomFiscal = Trim((ExtraiDados("003", cSalvaConteudoDoAquivo))) '(003-000)
    
    nFimDaImpressao = 0
    
    
    
    If Trim(cVerSeAprovouVenda) = "0" Then ' Transacao aprovada
       
        If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
            If Not ImprimeCupomTefBematech(cMensagem, 0, cNomeFormaPagamento) Then
                nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
                bSituacaoTransacaoTef = 4 'NCN
                IniciarVendaTEF = 0
                ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
                Exit Function
            End If

        ElseIf vECF = "SWEDA MFD STxxxx" Then
                If Not ImprimeCupomTefSweda(cMensagem, 0, cNomeFormaPagamento) Then
                    nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
                    bSituacaoTransacaoTef = 4 'NCN
                    IniciarVendaTEF = 0
                    ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
                    Exit Function
                End If
        ElseIf vECF = "Elgin X5,600,FIT" Then
                If Not ImprimeCupomTefElgin(cMensagem, 0, cNomeFormaPagamento) Then
                    nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
                    bSituacaoTransacaoTef = 4 'NCN
                    IniciarVendaTEF = 0
                    ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
                    Exit Function
                End If
                
        ElseIf vECF = "NCR" Then
        
        ElseIf vECF = "Daruma Framework" Then
            If Not ImprimeCupomTefDarumaFramework(cMensagem, 0, cNomeFormaPagamento, CStr(cValor)) Then
                nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
                bSituacaoTransacaoTef = 4 'NCN
                IniciarVendaTEF = 0
                ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
                Exit Function
            End If
        
        ElseIf vECF = "Daruma" Then
            If Not ImprimeCupomTefDaruma(cMensagem, 0, cNomeFormaPagamento) Then
                nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
                bSituacaoTransacaoTef = 4 'NCN
                IniciarVendaTEF = 0
                ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
                Exit Function
            End If
        End If
    Else 'transação negada ou não iniciado a impressao do cupom
        nretNC = NaoConfirmacaoDaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao, cValorVendaCupomFiscal)
        ReimprimirFormasdePagamento = 1
        bSituacaoTransacaoTef = 4 'NCN
        IniciarVendaTEF = 0
        ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
        Exit Function
    End If

  
   cImprimiuOk = "S" 'Verificar impressao
           
    'Inicia a confirmacao da venda - APOS A IMPRESSAO DO CUPOM FISCAL TEF
    If ConfirmaVendaTEF(nNumeroDoCupomFiscal, cRede, cNSU, cFinalizacao) = 0 Then
       IniciarVendaTEF = 0
       ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
       Exit Function
    End If
    bSituacaoTransacaoTef = 1
End If

' Excluir o arquivo INTPOS.001 da pasta RESP
ExcluirTemporario (PastaTEF_RESP & "\intpos.001")

IniciarVendaTEF = 1

Exit Function
dfgkjsada:
MsgBox Err.Description & "- IniciarVendaTEF"

End Function

Function ImprimeCupomTefBematech(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk

cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0
 
nContador = 1

InicioCupomTEF:

While Bematech_FI_AbrePortaSerial() = -5 And nContador <= 3
    Call BlockInput(True)
    MsgBox "Falha na comunicação com a impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
    Call BlockInput(False)
    nContador = nContador + 1
    If nContador > 3 Then
         ImprimeCupomTefBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
         Exit Function
    End If
Wend

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

nRetAbertura = 1
If VerSeAImpressoraBematechEstaLigada Then
   If nReimpressao = 0 Then
      RetornoBematech = Bematech_FI_AbreComprovanteNaoFiscalVinculado(cNomeFormaPagamento, "", "")
      nRetAbertura = VerificaRetornoImpressora("", "", "Abertura do CNFV", False)
   End If
   
   If nRetAbertura < 1 Then
      Call BlockInput(True)
      If MsgBox("Erro na Abertura do comprovante TEF. Deseja Tentar novamente ? ", vbYesNo + vbInformation, "TEF DinnamuS") = vbYes Then
         Call BlockInput(False)
         GoTo InicioCupomTEF
      Else
         ImprimeCupomTefBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
         RetornoBematech = Bematech_FI_FechaPortaSerial()
         Call BlockInput(False)
         Exit Function
      End If
   End If
   nCopia = 2
   Call BlockInput(True)
   
   Dim vMensagemTerminada As Boolean
   Dim MensagemOriginal As String
   Dim vPosisaoMensagem, vPosisao, vCorte As Integer
   
   MensagemOriginal = cMensagem
   While nCopia > 0
        cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            If nReimpressao = 0 Then
               RetornoBematech = Bematech_FI_UsaComprovanteNaoFiscalVinculado(cMensagem)
            Else
               RetornoBematech = Bematech_FI_RelatorioGerencial(cMensagem)
            End If
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            If nReimpressao = 0 Then
               RetornoBematech = Bematech_FI_UsaComprovanteNaoFiscalVinculado(Left(cMensagem, vCorte))
            Else
               RetornoBematech = Bematech_FI_RelatorioGerencial(Left(cMensagem, vCorte))
            End If
        End If
        If nReimpressao = 0 Then
           nRetDocumento = VerificaRetornoImpressora("", "", "Impressão do CNFV", False)
        Else
           nRetDocumento = VerificaRetornoImpressora("", "", "Impressão do Relatório Gerencial", False)
        End If
        If nRetDocumento < 1 Or nRetDocumento = 99 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              VerOTipoDeRelatorioEfechar
              nRet = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              nReimpressao = 1
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              If nReimpressao = 0 Then
                RetornoBematech = Bematech_FI_FechaComprovanteNaoFiscalVinculado()
              Else
                RetornoBematech = Daruma_FI_FechaRelatorioGerencial()
              End If
              ImprimeCupomTefBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
              RetornoBematech = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               RetornoBematech = Bematech_FI_UsaComprovanteNaoFiscalVinculado(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   Call BlockInput(True)
   If nReimpressao = 0 Then
      RetornoBematech = Bematech_FI_FechaComprovanteNaoFiscalVinculado()
   Else
      RetornoBematech = Daruma_FI_FechaRelatorioGerencial()
   End If
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       VerOTipoDeRelatorioEfechar
       RetornoBematech = Bematech_FI_FechaPortaSerial()
       GoTo InicioCupomTEF
   Else
      ImprimeCupomTefBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
      RetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
Call BlockInput(False)
RetornoBematech = Bematech_FI_FechaPortaSerial()

ImprimeCupomTefBematech = True

Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomTefBematech"

End Function

Function ImprimeCupomTefDaruma(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

 
 nContador = 1

InicioCupomTEF:

While Daruma_FI_AbrePortaSerial() <> 1 And nContador <= 3
    Call BlockInput(True)
    MsgBox "Não consegui comunicação com Impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
    Call BlockInput(False)
    nContador = nContador + 1
    If nContador > 3 Then
         ImprimeCupomTefDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
         Exit Function
    End If
    
Wend
If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

statusOnlineECF = Space(2)

nRetAbertura = 1
If Daruma_FI_VerificaImpressoraLigada() = 1 And Daruma_FI_StatusCupomFiscal(statusOnlineECF) = 1 Then
   If nReimpressao = 0 Then
      nRetAbertura = Daruma_FI_AbreComprovanteNaoFiscalVinculado(cNomeFormaPagamento, "", "")
      
   End If
   
   
   If nRetAbertura <> 1 Then
      Call BlockInput(True)
      If MsgBox("Erro na Abertura do comprovante TEF. Deseja Tentar novamente ? ", vbYesNo + vbInformation, "TEF DinnamuS") = vbYes Then
         Call BlockInput(False)
         GoTo InicioCupomTEF
      Else
         ImprimeCupomTefDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
         i1Retorno = Daruma_FI_FechaPortaSerial()
         Call BlockInput(False)
         Exit Function
      End If
   End If
   nCopia = 2
   Call BlockInput(True)
   While nCopia > 0
        If nReimpressao = 0 Then
           nRetDocumento = Daruma_FI_UsaComprovanteNaoFiscalVinculado(cMensagem)
        Else
           nRetDocumento = Daruma_FI_RelatorioGerencial(cMensagem)
        End If
   
        If nRetDocumento <> 1 Then
            Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
           
              'If nReimpressao = 0 Then
              '   nRet = Daruma_FI_FechaComprovanteNaoFiscalVinculado
              'Else
              '  nRet = Daruma_FI_FechaRelatorioGerencial()
              'End If
              VerOTipoDeRelatorioEfechar
              nRet = Daruma_FI_FechaPortaSerial
              Call BlockInput(False)
              nReimpressao = 1
              GoTo InicioCupomTEF
           Else
              Call BlockInput(True)
              If nReimpressao = 0 Then
                 nRet = Daruma_FI_FechaComprovanteNaoFiscalVinculado
              Else
                nRet = Daruma_FI_FechaRelatorioGerencial()
              End If
              ImprimeCupomTefDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
              i1Retorno = Daruma_FI_FechaPortaSerial()
             Call BlockInput(False)
              Exit Function
           End If
        Else
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = Daruma_FI_UsaComprovanteNaoFiscalVinculado(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               
            End If
        End If
        nCopia = nCopia - 1
   Wend
   Call BlockInput(True)
   If nReimpressao = 0 Then
   
      nRet = Daruma_FI_FechaComprovanteNaoFiscalVinculado
   Else
      nRet = Daruma_FI_FechaRelatorioGerencial()
   End If
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       VerOTipoDeRelatorioEfechar
       nRet = Daruma_FI_FechaPortaSerial
       GoTo InicioCupomTEF
   Else
      
      ImprimeCupomTefDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
      i1Retorno = Daruma_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
Call BlockInput(False)
i1Retorno = Daruma_FI_FechaPortaSerial()

ImprimeCupomTefDaruma = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomTefDaruma"
Resume Next
End Function

Function ImprimeCupomADMDaruma(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(True)

While Daruma_FI_AbrePortaSerial() <> 1 And nContador <= 3
    Call BlockInput(False)
    MsgBox "Não consegui comunicação com Impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
    nContador = nContador + 1
    If nContador > 3 Then
         ImprimeCupomADMDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
         Call BlockInput(False)
         Exit Function
    End If
    
Wend
If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If


 

statusOnlineECF = Space(2)
nRetAbertura = 1
Call BlockInput(True)
If Daruma_FI_VerificaImpressoraLigada() = 1 And Daruma_FI_StatusCupomFiscal(statusOnlineECF) = 1 Then
    
   
   nCopia = 2
   Dim vrCupomTEFSeparado As New Collection
   While nCopia > 0
          
          
          
          Set vrCupomTEFSeparado = QuebraMensagemBematech(cMensagem)
          For i = 1 To vrCupomTEFSeparado.Count
              nRetDocumento = Daruma_FI_RelatorioGerencial(vrCupomTEFSeparado(i))
          Next
          
         
          
        
         
        If nRetDocumento <> 1 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              nRet = Daruma_FI_FechaRelatorioGerencial()
              nRet = Daruma_FI_FechaPortaSerial
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              
              GoTo InicioCupomTEF
           Else
              Call BlockInput(True)
              nRet = Daruma_FI_FechaRelatorioGerencial()
              ImprimeCupomADMDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
              i1Retorno = Daruma_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = Daruma_FI_UsaComprovanteNaoFiscalVinculado(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(True)
   nRet = Daruma_FI_FechaRelatorioGerencial()
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       nRet = Daruma_FI_FechaRelatorioGerencial()
       nRet = Daruma_FI_FechaPortaSerial
       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
       GoTo InicioCupomTEF
   Else
      ImprimeCupomADMDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
      i1Retorno = Daruma_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
    
i1Retorno = Daruma_FI_FechaPortaSerial()
Call BlockInput(False)
ImprimeCupomADMDaruma = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMDaruma"
Resume Next
End Function


Function ImprimeCupomADMNCR(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(False)

nRetVerificaImpressora = NCR_VerificarImpressora(True)
If Not nRetVerificaImpressora Then
       Exit Function
End If
Call BlockInput(True)
'While Daruma_FI_AbrePortaSerial() <> 1 And nContador <= 3
'    Call BlockInput(False)
'    MsgBox "Não consegui comunicação com Impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
'    nContador = nContador + 1
'    If nContador > 3 Then
'         ImprimeCupomADMDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
'         Call BlockInput(False)
'         Exit Function
'    End If
'
'Wend
If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If


statusOnlineECF = Space(2)
nRetAbertura = 1
Call BlockInput(True)
'If Daruma_FI_VerificaImpressoraLigada() = 1 And Daruma_FI_StatusCupomFiscal(statusOnlineECF) = 1 Then
    
   
   nCopia = 2
   nRetorno_NCR_AbreRelatorioGerencial = False
   While Not nRetorno_NCR_AbreRelatorioGerencial
         nRetorno_NCR_AbreRelatorioGerencial = NCR_AbreRelatorioGerencial
         If Not nRetorno_NCR_AbreRelatorioGerencial Then
            Call BlockInput(False)
            If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbExclamation + vbYesNo, "TEF DinnamuS") = vbNo Then
                Exit Function
            Else
                GoTo InicioCupomTEF
            End If
            Call BlockInput(True)
         End If
   Wend
   
   cMensagem = cMensagem & "'"
   While nCopia > 0
          
        cLetra = ""
        cLinha = ""
        nLetraAtual = 1
        cMensagemNova = ""
        While cLetra <> "'"
               cLetra = Mid(cMensagem, nLetraAtual, 1)
               If cLetra <> "'" Then
               If cLetra = Chr(13) Then
                  nLetraAtual = nLetraAtual + 1
                  bRetDocumento_NCR_UsaRelatorioGerencial = NCR_UsaRelatorioGerencial(cLinha)
                  cLinha = ""
               Else
                  cLinha = cLinha + cLetra
               End If
               End If
               nLetraAtual = nLetraAtual + 1
        Wend
        
         
        If Not bRetDocumento_NCR_UsaRelatorioGerencial Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              bRetorno_NCR_FechaRelatorioGerencial = NCR_FechaRelatorioGerencial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              
              GoTo InicioCupomTEF
           Else
              Call BlockInput(True)
              bRetorno_NCR_FechaRelatorioGerencial = NCR_FechaRelatorioGerencial()
              ImprimeCupomADMNCR = False ' Inicia o processo de não confirmacao de venda (NCN)
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If nCopia = 2 Then
               Call BlockInput(True)
                 bRetDocumento_NCR_UsaRelatorioGerencial = False
                 While Not bRetDocumento_NCR_UsaRelatorioGerencial
                           For i = 1 To 7
                               bRetDocumento_NCR_UsaRelatorioGerencial = NCR_UsaRelatorioGerencial(" " + vbCrLf)
                               If Not bRetDocumento_NCR_UsaRelatorioGerencial Then
                                  Call BlockInput(False)
                                  If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbExclamation + vbYesNo, "TEF DinnamuS") = vbNo Then
                                     ImprimeCupomADMNCR = False
                                     Exit Function
                                  Else
                                     GoTo InicioCupomTEF
                                  End If
                                  Call BlockInput(True)
                               End If
                           Next
                 Wend
                 nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(False)
   nRet = NCR_FechaRelatorioGerencial()
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
   
'Else
'   Call BlockInput(False)
'   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
'       Call BlockInput(True)
'       nRet = Daruma_FI_FechaRelatorioGerencial()
'       nRet = Daruma_FI_FechaPortaSerial
'       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
'       GoTo InicioCupomTEF
'   Else
'      ImprimeCupomADMDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
'      i1Retorno = Daruma_FI_FechaPortaSerial()
'      Call BlockInput(False)
'      Exit Function
'   End If
'End If
 
    
'i1Retorno = Daruma_FI_FechaPortaSerial()
Call BlockInput(False)
ImprimeCupomADMNCR = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMDaruma"
Resume Next
End Function



Function ImprimeCupomADMBematech(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(True)

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

statusOnlineECF = Space(2)
nRetAbertura = 1
Call BlockInput(True)

Dim vMensagemTerminada As Boolean
Dim MensagemOriginal As String
Dim vPosisaoMensagem, vPosisao, vCorte As Integer

If Bematech_FI_VerificaImpressoraLigada() = 1 Then
   nCopia = 2
   
   MensagemOriginal = cMensagem
   
   While nCopia > 0
   
   cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            RetornoBematech = Bematech_FI_RelatorioGerencial(cMensagem)
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            RetornoBematech = Bematech_FI_RelatorioGerencial(Left(cMensagem, vCorte))
        End If
        nRetDocumento = VerificaRetornoImpressora("", "", "Impressão de Comprovante", False)
        If nRetDocumento < 1 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              RetornoBematech = Bematech_FI_FechaRelatorioGerencial()
              RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              RetornoBematech = Bematech_FI_FechaRelatorioGerencial()
              ImprimeCupomADMBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
              RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = Bematech_FI_UsaComprovanteNaoFiscalVinculado(Left(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ", 618))
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(True)
   RetornoBematech = Bematech_FI_FechaRelatorioGerencial()
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       RetornoBematech = Bematech_FI_FechaRelatorioGerencial()
       RetornoBematech = Bematech_FI_FechaPortaSerial()
       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
       GoTo InicioCupomTEF
   Else
      ImprimeCupomADMBematech = False ' Inicia o processo de não confirmacao de venda (NCN)
      iRetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
    
iRetornoBematech = Bematech_FI_FechaPortaSerial()
Call BlockInput(False)
ImprimeCupomADMBematech = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMDaruma"
Resume Next
End Function
Public Sub VerOTipoDeRelatorioEfechar_Sweda()
On Error GoTo skdsdksjk
       StatusRelAdministracao = Space(2)
       nRet2 = ECF_StatusComprovanteNaoFiscalVinculado(StatusRelAdministracao)
       nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If nRetornoVerificacao = 1 Then ' existe um CNFV Aberto
          nRetCancelamentoCNFV = ECF_TEF_FechaRelatorio()
       End If
       
       StatusRelAdministracao = Space(2)
       nRet3 = ECF_StatusRelatorioGerencial(StatusRelAdministracao)
       nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If nRetornoVerificacao = 1 Then ' existe um relatorio gerencial Aberto
          nRetCancelamentoCNFV = ECF_TEF_FechaRelatorio()
       End If
Exit Sub
skdsdksjk:
MsgBox Err.Description
Resume Next
End Sub
Public Sub VerOTipoDeRelatorioEfechar_Elgin()
On Error GoTo skdsdksjk
       'StatusRelAdministracao = Space(2)
       'nRet2 = elgin_StatusComprovanteNaoFiscalVinculado(StatusRelAdministracao)
       'nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If Elgin_StatusComprovanteNaoFiscalVinculado = 1 Then ' existe um CNFV Aberto
        nRetCancelamentoCNFV = Elgin_FechaRelatorioGerencial()
       End If
       
       
       'StatusRelAdministracao = Space(2)
       'nRet3 = elgin_StatusRelatorioGerencial(StatusRelAdministracao)
       'nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If Elgin_StatusRelatorioGerencial = 1 Then  ' existe um relatorio gerencial Aberto
          nRetCancelamentoCNFV = ECF_TEF_FechaRelatorio()
       End If
Exit Sub
skdsdksjk:
MsgBox Err.Description
Resume Next
End Sub


Public Sub DarumaFramework_VerOTipoDeRelatorioEfechar()
On Error GoTo skdsdksjk
         If DarumaFramework_Mostrar_Retorno_ECF(100) = 100 Then ' existe um CNFV Aberto
            nRetCancelamentoCNFV = iCNFCancelar_ECF_Daruma()
         ElseIf DarumaFramework_Mostrar_Retorno_ECF(80) = 80 Then ' existe um relatorio gerencial Aberto
                    nRetCancelamentoCNFV = iCCDFechar_ECF_Daruma
         ElseIf DarumaFramework_Mostrar_Retorno_ECF(101) = 101 Then ' existe um relatorio gerencial Aberto
            nRetCancelamentoCNFV = iRGFechar_ECF_Daruma()
        End If
Exit Sub
skdsdksjk:
MsgBox Err.Description
Resume Next
End Sub


Public Sub VerOTipoDeRelatorioEfechar()
On Error GoTo skdsdksjk
       StatusRelAdministracao = Space(2)
       nRet2 = Daruma_FI_StatusComprovanteNaoFiscalVinculado(StatusRelAdministracao)
       nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If nRetornoVerificacao = 1 Then ' existe um CNFV Aberto
          nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
       End If
       
       StatusRelAdministracao = Space(2)
       nRet3 = Daruma_FI_StatusRelatorioGerencial(StatusRelAdministracao)
       nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
       If nRetornoVerificacao = 1 Then ' existe um relatorio gerencial Aberto
          nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
       End If
Exit Sub
skdsdksjk:
MsgBox Err.Description
Resume Next
End Sub

Function NaoConfirmacaoDaVendaTEF(ByVal cNumeroCupom As String, ByVal cRede As String, ByVal cNSU As String, ByVal cFinalizacao As String, ByVal nValorVendaECFTotal As String) As Integer
On Error GoTo sdjkdfjk

nArquivoTemp = CriarArquivo(PastaTEF_REQ & "\intpos.tmp")
If nArquivoTemp = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   RotinaDeVerificacaoDoGP = Array(0, 0)
   NaoConfirmacaoDaVendaTEF = 0
   Exit Function
End If

cIdentificacao = Trim(Str(Second(Time)))
cLinha1 = "000-000 = NCN" + Chr(13) + Chr(10)
cLinha2 = "001-000 = " + cIdentificacao + Chr(13) + Chr(10)
If Len(Trim(cNumeroCupom)) > 0 Then
   cLinha3 = "002-000 = " + cNumeroCupom + Chr(13) + Chr(10)
Else
   cLinha3 = ""
End If
If Len(Trim(cRede)) > 0 Then
   cLinha4 = "010-000 = " + Trim(cRede) + Chr(13) + Chr(10)
Else
   cLinha4 = ""
End If
If Len(Trim(cNSU)) > 0 Then
   cLinha5 = "012-000 = " + Trim(cNSU) + Chr(13) + Chr(10)
Else
   cLinha5 = ""
End If
If Len(Trim(cFinalizacao)) > 0 Then
   cLinha5 = "027-000 = " + Trim(cFinalizacao) + Chr(13) + Chr(10)
Else
   cLinha5 = ""
End If
cLinha6 = "999-999 = 0" + Chr(13) + Chr(10)

cDadosArquivo = cLinha1 + cLinha2 + cLinha3 + cLinha4 + cLinha5 + cLinha6

If GravaLinhaNoArquivo(nArquivoTemp, cDadosArquivo) = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   NaoConfirmacaoDaVendaTEF = 0
   Exit Function
End If

Close #nArquivoTemp

nTentativas = 10
Tempoinicial = Time
MudarNome:
DoEvents
nMudarNome = MudarNome(PastaTEF_REQ & "\intpos.tmp")

nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
 
If nMudarNome = 0 And nTempoDecorrido <= 7 Then
   nTentativas = nTentativas - 1
   GoTo MudarNome
End If

If nTentativas = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   NaoConfirmacaoDaVendaTEF = 0
   Exit Function
End If

'Aguarda Retorno do Arquivo INTPOS.STS ***********
Tempoinicial2 = Time
LerNovamente:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.sts")

DoEvents

If cConceudoDoarquivo = "53" Then
    nTempoDecorrido1 = DateDiff("S", Tempoinicial2, Time)
    If nTempoDecorrido1 <= 7 Then
      GoTo LerNovamente
   End If

   NaoConfirmacaoDaVendaTEF = 0
   Exit Function
End If

If Trim(ExtraiDados("001", cConceudoDoarquivo)) = cIdenticacao > 0 Then
   nTempoDecorrido2 = DateDiff("S", Tempoinicial, Time)
   If nTempoDecorrido2 <= 7 Then
      GoTo LerNovamente
   End If
   NaoConfirmacaoDaVendaTEF = 0
   MsgBox "Gerenciador Padrao não esta ativo", vbInformation, "TEF DinnamuS"
   Exit Function
End If

If Len(Trim(nValorVendaECFTotal)) > 0 Then
   cValorACancelar = "Valor R$ " & Format(CCur(FormatStringEmValor(nValorVendaECFTotal)), "###,##0.00")
Else
   cValorACancelar = " "
End If
nRet = mensagem_tef("Cancelada a Transação " + vbLf + vbCr + IIf(Len(Trim(cNumeroCupom)) = 0, "", "Doc Nº " + cNumeroCupom + vbLf + vbCr) + "Rede " + cRede + vbLf + vbCr + IIf(Len(Trim(cNSU)) > 0, " NSU " + cNSU, "") + vbLf + vbCr + cValorACancelar, 50)


NaoConfirmacaoDaVendaTEF = 1

Exit Function
sdjkdfjk:
MsgBox Err.Description & "-NaoConfirmacaoDaVendaTEF"
Resume Next
End Function
Function ConfirmaVendaTEF(ByVal cNumeroCupom As String, ByVal cRede As String, ByVal cNSU As String, ByVal cFinalizacao As String) As Integer
On Error GoTo DKDFJK

Dim cPastaTrab As String
cPastaTrab = PastaTEF_REQ & "\" '"c:\Auttar_TefIP\req\"

Dim cPastaTrabResp As String
cPastaTrabResp = PastaTEF_RESP & "\" '"c:\Auttar_TefIP\resp\"

'"c:\tef_dial\req\'
nArquivoTemp = CriarArquivo(cPastaTrab & "intpos.tmp")
If nArquivoTemp = 0 Then
   ExcluirTemporario (cPastaTrab & "intpos.tmp")
   RotinaDeVerificacaoDoGP = Array(0, 0)
   Exit Function
End If

cIdentificacao = Trim(Str(Second(Time)))
cLinha1 = "000-000 = CNF" + Chr(13) + Chr(10)
cLinha2 = "001-000 = " + cIdentificacao + Chr(13) + Chr(10)
If Len(Trim(cNumeroCupom)) > 0 Then
   cLinha3 = "002-000 = " + cNumeroCupom + Chr(13) + Chr(10)
Else
   cLinha3 = ""
End If
If Len(Trim(cRede)) > 0 Then
   cLinha4 = "010-000 = " + Trim(cRede) + Chr(13) + Chr(10)
Else
   cLinha4 = ""
End If
If Len(Trim(cNSU)) > 0 Then
   cLinha5 = "012-000 = " + Trim(cNSU) + Chr(13) + Chr(10)
Else
   cLinha5 = ""
End If
If Len(Trim(cFinalizacao)) > 0 Then
   cLinha5 = "027-000 = " + Trim(cFinalizacao) + Chr(13) + Chr(10)
Else
   cLinha5 = ""
End If
'cLinha6 = "099-000 = 1" + Chr(13) + Chr(10)
cLinha6 = "999-999 = 0" + Chr(13) + Chr(10)

cDadosArquivo = cLinha1 + cLinha2 + cLinha3 + cLinha4 + cLinha5 + cLinha6

If GravaLinhaNoArquivo(nArquivoTemp, cDadosArquivo) = 0 Then
   ExcluirTemporario (cPastaTrab & "intpos.tmp")
   ConfirmaVendaTEF = 0
   Exit Function
End If

Close #nArquivoTemp
'MsgBox "Criou arquivo ... " & cPastaTrab & "intpos.tmp  - conteudo : " & vbCrLf & LerArquivo(cPastaTrab & "intpos.tmp")
nTentativas = 10
Tempoinicial = Time
MudarNome:
DoEvents
nMudarNome = MudarNome(cPastaTrab & "intpos.tmp")

 nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
 mensagem_usuario = "Arquivo Ocupado, Aguarde....." & nTempoDecorrido
 
 
If nMudarNome = 0 And nTempoDecorrido <= 7 Then
   nTentativas = nTentativas - 1
   GoTo MudarNome
End If

'MsgBox "renomeou arquivo ... " & cPastaTrab & "intpos.tmp para intpos.001 - conteudo : " & vbCrLf & LerArquivo(cPastaTrab & "intpos.001")


 mensagem_usuario = ""

If nTentativas = 0 Then
   ExcluirTemporario (cPastaTrab & "intpos.tmp")
   ConfirmaVendaTEF = 0
   Exit Function
End If

'Aguarda Retorno do Arquivo INTPOS.STS ***********
Tempoinicial2 = Time
LerNovamente:

cConceudoDoarquivo = LerArquivo(cPastaTrabResp & "intpos.sts")

DoEvents

If cConceudoDoarquivo = "53" Then
    nTempoDecorrido1 = DateDiff("S", Tempoinicial2, Time)
    If nTempoDecorrido1 <= 7 Then
      GoTo LerNovamente
   End If

   ConfirmaVendaTEF = 0
   Exit Function
End If

If Trim(ExtraiDados("001", cConceudoDoarquivo)) = cIdenticacao > 0 Then
   nTempoDecorrido2 = DateDiff("S", Tempoinicial, Time)
   If nTempoDecorrido2 <= 7 Then
      GoTo LerNovamente
   End If
   ConfirmaVendaTEF = 0
   MsgBox "Gerenciador Padrao não esta ativo", vbInformation, "TEF DinnamuS"
   Exit Function
End If

ConfirmaVendaTEF = 1

Exit Function
DKDFJK:
MsgBox Err.Description & "-ConfirmaVendaTEF"
Resume Next

End Function

Function AcionaAdministracao(Optional cForm As String) As Integer
On Error GoTo sdsdsdjh

nTentativaAtivarGP = 0
VerificaGp:
nTentaAtivarGP = 0
aStatusGp = 0

If nTentativaAtivarGP <= 3 Then
    
        aStatusGp = RotinaDeVerificacaoDoGP(cForm)
        If aStatusGp(0) = 0 Then
           RER = mensagem_tef("Gerenciador Padrão não esta ativo e sera Ativado pelo DinnamuS", 50)
           nTentativaAtivarGP = nTentativaAtivarGP + 1
           nRet = Shell("c:\tef_dial\tef_dial.exe", vbHide)
           GoTo VerificaGp
        ElseIf aStatusGp(0) = 2 Then
            RER = mensagem_tef("Gerenciador Padrão não esta INSTALADO NO COMPUTADOR. Favor entrar em contato com a Integradora.", 5)
            AcionaAdministracao = 0
            Exit Function
        End If
     
Else
    MsgBox "Não foi possivel iniciar o Gerenciador Padrão. Entre em contato com a Integradora", vbExclamation
    AcionaAdministracao = 0
    Exit Function
End If

    'nRet = VerSeExisteTransacaoPendente(cForm)
    
   'Criar arquivo Temporario
    nArquivoTmp = CriarArquivo(PastaTEF_REQ & "\intpos.tmp")
    
    
    cIdentificacao = Trim(Str(Second(Time)))
    cLinha1 = "000-000 = ADM" + Chr(13) + Chr(10)
    cLinha2 = "001-000 = " + cIdentificacao + Chr(13) + Chr(10)
    cLinha3 = "999-999 = 0" + Chr(13) + Chr(10)
    cDadosArquivo = cLinha1 + cLinha2 + cLinha3
    If GravaLinhaNoArquivo(nArquivoTmp, cDadosArquivo) = 0 Then
       ExcluirTemporario (PastaTEF_RESP & "\intpos.tmp")
       ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
       AcionaAdministracao = 0
       Exit Function
    End If

    Close #nArquivoTmp
    
    
nTentativas = 10
Tempoinicial = Time
MudarNome:
DoEvents
nMudarNome = MudarNome(PastaTEF_REQ & "\INTPOS.TMP")

nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
 
If nMudarNome = 0 And nTempoDecorrido <= 7 Then
   nTentativas = nTentativas - 1
   GoTo MudarNome
End If

If nTentativas = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
   AcionaAdministracao = 0
   Exit Function
End If

'Aguarda Retorno do Arquivo INTPOS.001 ***********

Tempoinicial2 = Time
LerNovamenteIntPos001:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.001")

DoEvents

If Trim(ExtraiDados("001", cConceudoDoarquivo)) <> cIdentificacao Then
    GoTo LerNovamenteIntPos001
End If

mensagem_usuario = ""
  
  cTexto = Trim(ExtraiDados("030", cConceudoDoarquivo))
  cMensagem = ""

While Len(cTexto) > 0
      cMensagem = cMensagem + cTexto
      cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "030-000", "DDD-DDD", 0)
      cTexto = ExtraiDados("030", cConceudoDoarquivo)
       

Wend
If vECF = "Daruma" Then
    Daruma_TEF_SetFocus ("TEF")
End If
 
cRede = Trim(ExtraiDados("010", cConceudoDoarquivo)) '(010-000)
cNSU = Trim(ExtraiDados("012", cConceudoDoarquivo)) '(012-000)
cFinalizacao = Trim(ExtraiDados("027", cConceudoDoarquivo)) '(027-000)
cNumeroCupom = Trim(ExtraiDados("002", cConceudoDoarquivo)) '(002-000)
cValorTotalComprovante = Trim(ExtraiDados("003", cConceudoDoarquivo))

cTipoDeOperacao = Trim(ExtraiDados("011", cConceudoDoarquivo))

 
cTexto = Trim(ExtraiDados("029", cConceudoDoarquivo))

cMensagem029 = ""
cSalvaConteudoDeRetorno = cConceudoDoarquivo

While Len(cTexto) > 0

      cMensagem029 = cMensagem029 + cTexto + (Chr(13) + Chr(10))
      cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "029-", "DDD-", 1)
      cTexto = ExtraiDados("029", cConceudoDoarquivo)
Wend

'************************
 
'*************
If cForm = "CheckOut" Then
    CheckOut.CarregaForm = 1
Else
   Orcamento.naofaz = "S"
End If
If Len(Trim(cMensagem)) > 0 Then
   If vECF = "Daruma" Then
      Daruma_TEF_SetFocus ("DinnamuS - Vendas")
   End If
   If Len(Trim(cMensagem029)) > 0 Then
      ret = mensagem_tef(cMensagem, 5, "S")
   Else
       ret = mensagem_tef(cMensagem, 35)
   End If
Else
    If vECF = "Daruma" Then
       Daruma_TEF_SetFocus ("DinnamuS - Vendas")
    End If
   If Len(Trim(cMensagem029)) > 0 Then
      nRet = mensagem_tef("Imprimindo...", 2)
   End If
End If

If Len(Trim(cMensagem029)) > 5 Then
    
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        If Not VerSeAImpressoraBematechEstaLigada Then
           nRetornoECFDar = False
        Else
            nRetornoECFDar = True
        End If
        If nRetornoECFDar Then
            nRetornoVerificacao = IIf(VerificaCupomBematechAberto, 1, 0)
            If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
                RetornoBematech = CancelamentoCupomBematechNoMeio
            End If
            nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
        End If
    ElseIf vECF = "SWEDA MFD STxxxx" Then
        If Not VerSeAImpressoraSweedaEstaLigada Then
           nRetornoECFDar = False
        Else
            nRetornoECFDar = True
        End If
        If nRetornoECFDar Then
            nRetornoVerificacao = IIf(VerificaCupomSwedaAberto, 1, 0)
            If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
                RetornoBematech = CancelamentoCupomSwedaNoMeio
            End If
            nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
        End If


    ElseIf vECF = "NCR" Then
           nRetVerificaImpressora = NCR_VerificarImpressora(True)
           If Not nRetVerificaImpressora Then
              AcionaAdministracao = 0
              Exit Function
           End If
           
    ElseIf vECF = "Daruma" Then
        nRet = Daruma_FI_AbrePortaSerial()
        nRetornoECFDar = VerSeAImpressoraEstaLigada
        If nRetornoECFDar Then
            StatusRelAdministracao = Space(2)
            nRet = Daruma_FI_StatusCupomFiscal(StatusRelAdministracao)
            nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
            If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
               nRetCancelamento = Daruma_CancelamentoCupomNoMeio
            End If
            StatusRelAdministracao = Space(2)
            nRet2 = Daruma_FI_StatusComprovanteNaoFiscalVinculado(StatusRelAdministracao)
            nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
            If nRetornoVerificacao = 1 Then ' existe um CNFV Aberto
               nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
            End If
            StatusRelAdministracao = Space(2)
            nRet3 = Daruma_FI_StatusRelatorioGerencial(StatusRelAdministracao)
            nRetornoVerificacao = Val(Left(StatusRelAdministracao, 1))
            If nRetornoVerificacao = 1 Then ' existe um relatorio gerencial Aberto
               nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
            End If
            nRet = Daruma_FI_FechaPortaSerial()
            nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
        End If
    ElseIf vECF = "Daruma Framework" Then
        'nRet = Daruma_FI_AbrePortaSerial()
        nRetornoECFDar = DarumaFramework_VerificarImpLigada
        If nRetornoECFDar Then
            StatusRelAdministracao = Space(2)
            
            DarumaFramework_VerOTipoDeRelatorioEfechar
            
         
            nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
        End If
        
    ElseIf vECF = "Elgin X5,600,FIT" Then
    
        nRet = Elgin_AbrePortaSerial()
        nRetornoECFDar = VerSeAImpressoraElginEstaLigada
        If nRetornoECFDar Then
            StatusRelAdministracao = Space(2)
            
            If Elgin_StatusCupomFiscal() = 1 Then ' existe um cupom fiscal aberto
               nRetCancelamento = Elgin_CancelamentoCupomNoMeio
            End If
            
            
            If Elgin_StatusComprovanteNaoFiscalVinculado = 1 Then ' existe um CNFV Aberto
               nRetCancelamentoCNFV = Elgin_FechaComprovanteNaoFiscalVinculado()
            End If
            
            
            If Elgin_StatusRelatorioGerencial = 1 Then ' existe um relatorio gerencial Aberto
               nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
            End If
            
            nRet = Daruma_FI_FechaPortaSerial()
            
            nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
        End If
        
    End If
    
    

         If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
            If nRetornoECFDar Then
               nRet = ImprimeCupomADMBematech(cMensagem029, 1, "")   ' Usar relatorio Gerencial
            End If
         ElseIf vECF = "SWEDA MFD STxxxx" Then
            If nRetornoECFDar Then
               nRet = ImprimeCupomADMSweda(cMensagem029, 1, "")    ' Usar relatorio Gerencial
            End If
         ElseIf vECF = "Corisco" Then

         ElseIf vECF = "NCR" Then
            nRet = ImprimeCupomADMNCR(cMensagem029, 1, "")
         ElseIf vECF = "Daruma" Then
            nRet = ImprimeCupomADMDaruma(cMensagem029, 1, "")  ' Usar relatorio Gerencial
            
        ElseIf vECF = "Daruma Framework" Then
            nRet = ImprimeCupomADMDarumaFramework(cMensagem029, 1, "")   ' Usar relatorio Gerencial
                     
        ElseIf vECF = "Elgin X5,600,FIT" Then
            nRet = ImprimeCupomADMElgin(cMensagem029, 1, "")  ' Usar relatorio Gerencial
         End If
    
    
    If Not nRet Then
       nRetNaoConfirmacao = NaoConfirmacaoDaVendaTEF(cNumeroCupom, cRede, cNSU, cFinalizacao, cValorTotalComprovante)
    ElseIf nRet Then
           nRetConfirmacao = ConfirmaVendaTEF("", ByVal cRede, cNSU, cFinalizacao)
    End If
    
    nRet = mensagem_tef("Aguarde...", 5, "S")

End If

ExcluirTemporario (PastaTEF_RESP & "\intpos.001")


AcionaAdministracao = 1
    
Exit Function
sdsdsdjh:
MsgBox Err.Description & "- AcionaAdministracao"
Resume Next
 End Function
Function CancelarTransacaoTEF(cRede As String, cNSU As String, cValorCancelamento As String, cDataComprovante As String, cHoraComprovante As String, cNumeroCupom As String) As Integer

On Error GoTo dfjkdfjkdf

    

    'Ver Status GP
    
    aStatusGp = RotinaDeVerificacaoDoGP()
    If aStatusGp(0) = 0 Then
       MsgBox "Gerenciador Padrão não esta ativo!!!", vbInformation, "TEF DinnamuS"
       CancelarTransacaoTEF = 0
       Exit Function
    End If
    
    
    'NRET = VerSeExisteTransacaoPendente()
    
    
   'Criar arquivo Temporario
    
    nArquivoTmp = CriarArquivo(PastaTEF_REQ & "\intpos.tmp")
    
    
    cIdentificacao = Trim(Str(Second(Time)))
    cLinha1 = "000-000 = CNC" + Chr(13) + Chr(10)
    cLinha2 = "001-000 = " + cIdentificacao + Chr(13) + Chr(10)
    cLinha3 = "003-000 = " + cValorCancelamento + Chr(13) + Chr(10)
    cLinha4 = "010-000 = " + cRede + Chr(13) + Chr(10)
    cLinha5 = "012-000 = " + cNSU + Chr(13) + Chr(10)
    cLinha6 = "022-000 = " + cDataComprovante + Chr(13) + Chr(10)
    cLinha7 = "023-000 = " + cHoraComprovante + Chr(13) + Chr(10)
    cLinha3 = "999-999 = 0" + Chr(13) + Chr(10)
    
    cDadosArquivo = cLinha1 + cLinha2 + cLinha3
    If GravaLinhaNoArquivo(nArquivoTmp, cDadosArquivo) = 0 Then
       ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
       ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
       CancelarTransacaoTEF = 0
       Exit Function
    End If

    Close #nArquivoTmp
    
    
nTentativas = 10
Tempoinicial = Time
MudarNome:
DoEvents
nMudarNome = MudarNome(PastaTEF_REQ & "\INTPOS.TMP")

nTempoDecorrido = DateDiff("S", Tempoinicial, Time)
mensagem_usuario = "Arquivo Ocupado, Aguarde....." & nTempoDecorrido
 
If nMudarNome = 0 And nTempoDecorrido <= 7 Then
   nTentativas = nTentativas - 1
   GoTo MudarNome
End If

If nTentativas = 0 Then
   ExcluirTemporario (PastaTEF_REQ & "\intpos.tmp")
   ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
   CancelarTransacaoTEF = 0
   Exit Function
End If

'Aguarda Retorno do Arquivo INTPOS.001 ***********

Tempoinicial2 = Time
LerNovamenteIntPos001:

cConceudoDoarquivo = LerArquivo(PastaTEF_RESP & "\intpos.001")

DoEvents

If Trim(ExtraiDados("001", cConceudoDoarquivo)) <> cIdentificacao Then
    GoTo LerNovamenteIntPos001
End If

mensagem_usuario = ""

cTexto028 = Trim(ExtraiDados("028", cConceudoDoarquivo))

If Val(cTexto028) = 0 Then ' Nao existe Nenhum comprovante de venda para ser impresso
   CancelarTransacaoTEF = 0
   ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
   Exit Function
End If

   cTexto = Trim(ExtraiDados("030", cConceudoDoarquivo))
   cMensagem = ""
   While Len(cTexto) > 0
         cMensagem = cMensagem + cTexto
         cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "030-000", "DDD-DDD", 0)
         cTexto = ExtraiDados("030", cConceudoDoarquivo)
   Wend
   
   nRet = mensagem_tef(cMensagem, 5)
   
   ExcluirTemporario (PastaTEF_RESP & "\intpos.001")
   
   cTexto = Trim(ExtraiDados("029", cConceudoDoarquivo))
   cMensagem029 = ""
   While Len(cTexto) > 0
         cMensagem029 = cMensagem029 + cTexto + (Chr(13) + Chr(10))
         cConceudoDoarquivo = Substitui(cConceudoDoarquivo, "029-", "DDD-", 1)
         cTexto = ExtraiDados("029", cConceudoDoarquivo)
   Wend
   
   If Len(Trim(cMensagem029)) > 0 Then
      MsgBox cMensagem029, vbInformation, "Imprimir ECF"
      If Not ImprimeCupomTefDaruma(cMensagem029, 1, "") Then
         nRet = NaoConfirmacaoDaVendaTEF(cNumeroCupom, cRede, cNSU, cFinalizacao, cValorCancelamento)
      End If
   End If



CancelarTransacaoTEF = 1





Exit Function
dfjkdfjkdf:
MsgBox Err.Description & "-CancelarTransacaoTEF"
Resume Next

End Function

Function TranformaEmValor(cTexto) As Currency
cRetorno = 0
cTexto = Trim(cTexto)

If Len(cTexto) > 0 Then
   cRetorno = CCur(Left(cTexto, Len(cTexto) - 2) & "." & Right(cTexto, 2))
End If
TranformaEmValor = cRetorno
End Function


Function Substitui(ByVal cString1 As String, ByVal cAlvo As String, ByVal cSubstituto As String, ByVal nNumeroDeVezes As Integer)

On Error GoTo dkjdfjk

repeteprocesso:
 
nPos = InStr(1, cString1, cAlvo)
If nPos = 0 Then
   Substitui = cString1
   Exit Function
End If
cTextoAntes = Mid(cString1, 1, nPos - 1)
cTextoDepois = Mid(cString1, nPos + Len(cAlvo), Len(cString1) - Len(cTextoAntes) + Len(cAlvo))

cStringNova = cTextoAntes & cSubstituto & cTextoDepois
cString1 = cStringNova
If nNumeroDeVezes = 0 Then
   GoTo repeteprocesso
End If
nNumeroDeVezes = nNumeroDeVezes - 1
If nNumeroDeVezes > 0 Then
   GoTo repeteprocesso
End If

Substitui = cString1

Exit Function

dkjdfjk:
MsgBox Err.Description & " Substitui"
Resume Next


End Function

Function mensagem_tef(ByVal cMensagem As String, ByVal nTempo As Integer, Optional ByVal cVIP As String, Optional cTitulo As String) As Integer
On Error GoTo skjsdkj

'Orcamento.naofaz = "S"
If Len(Trim(cTitulo)) = 0 Then
   MensagemTEF.TITULO = "TEF DinnamuS  - " & Time
Else
   MensagemTEF.TITULO = cTitulo
End If
MensagemTEF.mensagem = cMensagem
MensagemTEF.duracao = nTempo
If Not IsNull(cVIP) Then
   MensagemTEF.VIP = cVIP
End If

MensagemTEF.Show 1
DoEvents
Exit Function
skjsdkj:
MsgBox Err.Description
Resume Next
End Function



Function LerLinhas(nArquivo As Variant) As String
On Error GoTo sdkjfdkj
         Dim cLetra As String
         cLetra = Space(1)
         cLF = ""
         cCR = ""
         cLinha = ""
         While Not EOF(nArquivo) And cLF <> Chr(10) And cCR <> Chr(13)
         
               Get #nArquivo, , cLetra
               If cLetra = Chr(13) Or cLetra = Chr(10) Then
                  cCR = Chr(13)
               Else
                  If asc(cLetra) <> 34 Then
                     cLinha = cLinha + cLetra
                  End If
               End If
               
         Wend
         LerLinhas = cLinha
         Exit Function
sdkjfdkj:
         MsgBox Err.Description & " - LerLinhas"
         Resume Next
         
End Function
Function ContarLinhas(cNomeDoArquivo As String) As Double
On Error GoTo SDKJDFKJ

    Dim nTotalLinha As Double
    nArquivoLivre = FreeFile
    
    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Open cNomeDoArquivo For Input As #nArquivoLivre
     
    cLetra = " "
    nTamanhoArquivo = FileLen(cNomeDoArquivo)
    nTotalLido = 0
    aNomeArquivoSemCaminho = Split(cNomeDoArquivo, "\")
    While Not EOF(nArquivoLivre)
            DoEvents
            Line Input #nArquivoLivre, cLetra
            
            nTotalLinha = nTotalLinha + 1
            
            
    Wend
    
    Close #nArquivoLivre
     
    ContarLinhas = nTotalLinha
 
Exit Function
SDKJDFKJ:
MsgBox Err.Description
Exit Function
         
End Function


Function LerLinhasArquivo(nArquivo As Variant) As String


On Error GoTo sdkjfdkj
         Dim cLetra As String
         cLetra = Space(1)
         cLF = ""
         cCR = ""
         cLinha = ""
         While Not EOF(nArquivo) And cLF <> Chr(10) And cCR <> Chr(13)
         
               Line Input #nArquivoLivre, cLetra
               If cLetra = Chr(13) Or cLetra = Chr(10) Then
                  cCR = Chr(13)
               Else
                  If asc(cLetra) <> 34 Then
                     cLinha = cLinha + cLetra
                  End If
               End If
               
         Wend
         LerLinhasArquivo = cLinha
         Exit Function
sdkjfdkj:
         MsgBox Err.Description & " - LerLinhas"
         Resume Next
         
End Function



Public Function tiraVirgula(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula = cTextoSemVirgula
End Function

'Ler os Valores dos parâmetros nas seções do arquivo ini
Function LeParametrosIni(Secao As String, Label As String) As String
  
   Const TamanhoParametro = 80
   Dim ParametroIni As String * TamanhoParametro
   Dim RetornoFuncao
   Dim Contador As Integer
   ParametroIni = ""
     
   RetornoFuncao = GetPrivateProfileString(Secao, Label, "-2", ParametroIni, TamanhoParametro, "BemaFI32.ini")
   RetornoFuncao = Mid(ParametroIni, 1, 2)
   If Val(RetornoFuncao) <> -2 Then
       Contador = 1
       Do
           Tst = Mid(ParametroIni, Contador, 1)
           If asc(Tst) <> 0 Then
               Contador = Contador + 1
           End If
       Loop While ((asc(Tst) <> 0) And (Contador < Len(ParametroIni)))
       RetornoFuncao = Mid(ParametroIni, 1, Contador)
   End If
   LeParametrosIni = RetornoFuncao
End Function

Public Sub CentralizaJanela(Form As Form)
    Form.Top = (Screen.Height - Form.Height) / 2
    Form.Left = (Screen.Width - Form.Width) / 2
End Sub

Public Function AnalisaStatusCheque(StatusCheque As Integer) As String
    Dim StringRetorno As String
    
    If (StatusCheque = 1) Then
        StringRetorno = "Impressora ok." & vbCr
    
    ElseIf (StatusCheque = 2) Then
        StringRetorno = "Cheque em impressão." & vbCr
    
    ElseIf (StatusCheque = 3) Then
        StringRetorno = "Cheque posicionado." & vbCr

    ElseIf (StatusCheque = 4) Then
        StringRetorno = "Aguardando o posicionamento do cheque." & vbCr
    
    End If
    
    AnalisaStatusCheque = StringRetorno

End Function

Public Sub DestacaTexto(Objeto As TextBox)
    Objeto.SelStart = 0
    Objeto.SelLength = Len(Objeto.Text)
End Sub


Public Function SeraparCampos(cLinhas As String) As Variant
On Error GoTo dfkjdfjk
If Len(Trim(cLinhas)) <= 1 Then
   SeraparCampos = Array(Null, Null)
   Exit Function
End If
Dim aMatriz As Variant
If Right(cLinhas, 1) = ";" Then
   cLinhas = cLinhas & "  ;"
Else
   cLinhas = cLinhas & ";"
End If
cCampo = ""
cLetra = ""
nIndice = 0
For i = 1 To Len(cLinhas)
    cLetra = Mid(cLinhas, i, 1)
    If cLetra <> ";" Then
       cCampo = cCampo + cLetra
    Else
       
       If nIndice = 0 Then
          aMatriz = Array(cCampo)
          nIndice = 1
       Else
          
          ReDim Preserve aMatriz(nIndice)
          aMatriz(nIndice) = cCampo
          nIndice = nIndice + 1
       End If
       cCampo = ""
    End If
Next
 
If nIndice = 0 Then
   SeraparCampos = Array(Null, Null)
Else
   aRetorno = Array(aMatriz, nIndice - 1)
   SeraparCampos = aRetorno
End If

Exit Function
dfkjdfjk:
MsgBox Err.Description
Resume Next
End Function



Function FormatStringEmPeso(cValor) As String
On Error GoTo skjdskdjsk

cNovoNumero = ""

For i = 1 To Len(cValor)

    cNumero = Mid(cValor, i, 1)
    cNovoNumero = cNovoNumero & IIf(i = Len(cValor) - 2, ".", "") & cNumero
Next
If Len(cNovoNumero) = 1 Then
   cNovoNumero = "0.00" & cNovoNumero
ElseIf Len(cNovoNumero) = 2 Then
       cNovoNumero = "0.0" & cNovoNumero
ElseIf Len(cNovoNumero) = 2 Then
       cNovoNumero = "0." & cNovoNumero
End If
FormatStringEmPeso = cNovoNumero
Exit Function
skjdskdjsk:
MsgBox Err.Description
Resume Next
End Function

Function FormatStringEmValor(cValor) As String
On Error GoTo skjdskdjsk

cNovoNumero = ""

If Len(Trim(cValor)) > 0 Then
    cNovoNumero = Left(cValor, Len(cValor) - 2) & "." & Right(cValor, 2)
Else
    cNovoNumero = ""
End If
 
 
FormatStringEmValor = cNovoNumero
Exit Function
skjdskdjsk:
MsgBox Err.Description
Resume Next
End Function


Function QuebraMensagemBematech(cMensagem As String) As Collection
  On Error GoTo sdsdhjhs
  Dim clMensagemQuebrada As New Collection
  Dim vrCupomTEF As Variant
  Dim cMensagemSeparada
  vrCupomTEF = Split(cMensagem, vbCrLf)
  
    For i = 0 To UBound(vrCupomTEF)
         If Len(cMensagemSeparada & vrCupomTEF(i)) > 600 Then
             clMensagemQuebrada.Add (cMensagemSeparada & vbCrLf)
             cMensagemSeparada = vrCupomTEF(i) & vbCrLf
         Else
            cMensagemSeparada = cMensagemSeparada & vrCupomTEF(i) & vbCrLf
         End If
     Next
     
     If Len(cMensagemSeparada) > 0 Then
         clMensagemQuebrada.Add (cMensagemSeparada & vbCrLf)
     End If
     
     Set QuebraMensagemBematech = clMensagemQuebrada

Exit Function
sdsdhjhs:
MsgBox Err.Description
Resume Next
End Function
Function TESTE_MENSAGEM()
Dim CL As New Collection

Set CL = QuebraMensagem("TESTE DE MENSAGEM QUE PRECISA SER QUEBRADA MMMMMMMMA A  ASDSDA ASDSD SDSAD DASDAS FIM", 40)
For i = 1 To CL.Count
    Debug.Print "LINHA " & i & " - " & CL(i)
Next

End Function
Function QuebraMensagem(cMensagem As String, nTamanho As Integer) As Collection
  On Error GoTo sdsdhjhs
  Dim clMensagemQuebrada As New Collection
  Dim vrCupomTEF As Variant
  Dim cMensagemSeparada
  vrCupomTEF = Split(cMensagem, " ")
  
    For i = 0 To UBound(vrCupomTEF)
         If Len(cMensagemSeparada & vrCupomTEF(i)) > nTamanho Then
             clMensagemQuebrada.Add (cMensagemSeparada)
             cMensagemSeparada = vrCupomTEF(i)
         Else
            cMensagemSeparada = cMensagemSeparada & vrCupomTEF(i) & " "
            
         End If
     Next
     
     If Len(cMensagemSeparada) > 0 Then
         clMensagemQuebrada.Add (cMensagemSeparada & vbCrLf)
     End If
     
     Set QuebraMensagem = clMensagemQuebrada

Exit Function
sdsdhjhs:
MsgBox Err.Description
Resume Next
End Function


Function ImprimeCupomTefSweda(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk

cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0
 
nContador = 1

InicioCupomTEF:

While nContador <= 3
    Call BlockInput(False)
    If ECF_VerificaImpressoraLigada() <> 1 Then
        MsgBox "Falha na comunicação com a impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
        Call BlockInput(True)
        nContador = nContador + 1
        If nContador > 3 Then
             ImprimeCupomTefSweda = False ' Inicia o processo de não confirmacao de venda (NCN)
             Exit Function
        End If
    Else
        nContador = 4
    End If
Wend

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

nRetAbertura = 1
 
If ECF_VerificaImpressoraLigada Then
   If nReimpressao = 0 Then
      RetornoBematech = ECF_AbreComprovanteNaoFiscalVinculado(cNomeFormaPagamento, "", "")
      'nRetAbertura = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Abertura do CNFV", False)
   End If
   
   If RetornoBematech < 1 Then
      Call BlockInput(True)
      If MsgBox("Erro na Abertura do comprovante TEF. Deseja Tentar novamente ? ", vbYesNo + vbInformation, "TEF DinnamuS") = vbYes Then
         Call BlockInput(False)
         GoTo InicioCupomTEF
      Else
         ImprimeCupomTefSweda = False  ' Inicia o processo de não confirmacao de venda (NCN)
         'RetornoBematech = ec_FechaPortaSerial()
         Call BlockInput(False)
         Exit Function
      End If
   End If
   nCopia = 2
   Call BlockInput(True)
   
   Dim vMensagemTerminada As Boolean
   Dim MensagemOriginal As String
   Dim vPosisaoMensagem, vPosisao, vCorte As Integer
   
   MensagemOriginal = cMensagem
   While nCopia > 0
        cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            If nReimpressao = 0 Then
               RetornoBematech = ECF_UsaComprovanteNaoFiscalVinculado(cMensagem)
            Else
               RetornoBematech = ECF_RelatorioGerencial(cMensagem)
            End If
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            If nReimpressao = 0 Then
               RetornoBematech = ECF_UsaComprovanteNaoFiscalVinculado(Left(cMensagem, vCorte))
            Else
               RetornoBematech = ECF_RelatorioGerencial(Left(cMensagem, vCorte))
            End If
        End If
        If nCopia = 2 Then
            For i = 1 To 10
                If nReimpressao = 0 Then
                   RetornoBematech = ECF_UsaComprovanteNaoFiscalVinculado(" " & vbCrLf)
                Else
                   RetornoBematech = ECF_RelatorioGerencial(" " & vbCrLf)
                End If
            Next
        End If

        'If nReimpressao = 0 Then
        '   nRetDocumento = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Impressão do CNFV", False)
        'Else
        '   nRetDocumento = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Impressão do Relatório Gerencial", False)
        'End If
        If RetornoBematech < 1 Or nRetDocumento = 99 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              VerOTipoDeRelatorioEfechar_Sweda
              'nRet = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              nReimpressao = 1
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              If nReimpressao = 0 Then
                RetornoBematech = ECF_FechaComprovanteNaoFiscalVinculado()
              Else
                RetornoBematech = ECF_FechaRelatorioGerencial()
              End If
              ImprimeCupomTefSweda = False  ' Inicia o processo de não confirmacao de venda (NCN)
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               RetornoBematech = ECF_UsaComprovanteNaoFiscalVinculado(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   Call BlockInput(True)
   If nReimpressao = 0 Then
      RetornoBematech = ECF_FechaComprovanteNaoFiscalVinculado()
   Else
      RetornoBematech = ECF_FechaRelatorioGerencial()
   End If
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       VerOTipoDeRelatorioEfechar_Sweda
       'RetornoBematech = Bematech_FI_FechaPortaSerial()
       GoTo InicioCupomTEF
   Else
      ImprimeCupomTefSweda = False  ' Inicia o processo de não confirmacao de venda (NCN)
      'RetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
Call BlockInput(False)
'RetornoBematech = Bematech_FI_FechaPortaSerial()

ImprimeCupomTefSweda = True

Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomTefSweda"
Resume Next
End Function



Function ImprimeCupomADMSweda(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(True)

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

statusOnlineECF = Space(2)
nRetAbertura = 1
Call BlockInput(True)

Dim vMensagemTerminada As Boolean
Dim MensagemOriginal As String
Dim vPosisaoMensagem, vPosisao, vCorte As Integer

If ECF_VerificaImpressoraLigada() = 1 Then
   nCopia = 2
   
   MensagemOriginal = cMensagem
   
   While nCopia > 0
   
   cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            RetornoBematech = ECF_RelatorioGerencial(cMensagem)
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            RetornoBematech = ECF_RelatorioGerencial(Left(cMensagem, vCorte))
        End If
        If nCopia = 2 Then
            For i = 1 To 10
                ECF_RelatorioGerencial " " & vbCrLf
            Next
        End If
        'nRetDocumento = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Impressão de Comprovante", False)
        If RetornoBematech < 1 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              
              RetornoBematech = ECF_FechaRelatorioGerencial()
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              
              RetornoBematech = ECF_FechaRelatorioGerencial()
              ImprimeCupomADMSweda = False ' Inicia o processo de não confirmacao de venda (NCN)
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = ECF_UsaComprovanteNaoFiscalVinculado(Left(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ", 618))
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(True)
   RetornoBematech = ECF_FechaRelatorioGerencial()
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       RetornoBematech = ECF_FechaRelatorioGerencial()
       'RetornoBematech = Bematech_FI_FechaPortaSerial()
       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
       GoTo InicioCupomTEF
   Else
      ImprimeCupomADMSweda = False ' Inicia o processo de não confirmacao de venda (NCN)
      'iRetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
    
'iRetornoBematech = Bematech_FI_FechaPortaSerial()

Call BlockInput(False)
ImprimeCupomADMSweda = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMSweda"
Resume Next
End Function



Function ImprimeCupomTefElgin(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk

cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0
 
nContador = 1

InicioCupomTEF:

While nContador <= 3
    Call BlockInput(False)
    If Elgin_VerificaImpressoraLigada() <> 1 Then
        MsgBox "Falha na comunicação com a impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
        Call BlockInput(True)
        nContador = nContador + 1
        If nContador > 3 Then
             ImprimeCupomTefElgin = False ' Inicia o processo de não confirmacao de venda (NCN)
             Exit Function
        End If
    Else
        nContador = 4
    End If
Wend

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

nRetAbertura = 1
 
If Elgin_VerificaImpressoraLigada = 1 Then
   If nReimpressao = 0 Then
      RetornoBematech = Elgin_AbreComprovanteNaoFiscalVinculado(cNomeFormaPagamento, "", "")
      nRetAbertura = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Abertura do CNFV", False)
   End If
   
   If nRetAbertura < 1 Then
      Call BlockInput(True)
      If MsgBox("Erro na Abertura do comprovante TEF. Deseja Tentar novamente ? ", vbYesNo + vbInformation, "TEF DinnamuS") = vbYes Then
         Call BlockInput(False)
         GoTo InicioCupomTEF
      Else
         ImprimeCupomTefElgin = False  ' Inicia o processo de não confirmacao de venda (NCN)
         'RetornoBematech = ec_FechaPortaSerial()
         Call BlockInput(False)
         Exit Function
      End If
   End If
   nCopia = 2
   Call BlockInput(True)
   
   Dim vMensagemTerminada As Boolean
   Dim MensagemOriginal As String
   Dim vPosisaoMensagem, vPosisao, vCorte As Integer
   
   MensagemOriginal = cMensagem
   While nCopia > 0
        cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            If nReimpressao = 0 Then
               RetornoBematech = Elgin_UsaComprovanteNaoFiscalVinculado(cMensagem)
            Else
               RetornoBematech = Elgin_RelatorioGerencial(cMensagem)
            End If
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            If nReimpressao = 0 Then
               RetornoBematech = Elgin_UsaComprovanteNaoFiscalVinculado(Left(cMensagem, vCorte))
            Else
               RetornoBematech = Elgin_RelatorioGerencial(Left(cMensagem, vCorte))
            End If
        End If
        If nCopia = 2 Then
            For i = 1 To 10
                If nReimpressao = 0 Then
                   RetornoBematech = Elgin_UsaComprovanteNaoFiscalVinculado(" " & vbCrLf)
                Else
                   RetornoBematech = Elgin_RelatorioGerencial(" " & vbCrLf)
                End If
            Next
        End If

        If nReimpressao = 0 Then
           nRetDocumento = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Impressão do CNFV", False)
        Else
           nRetDocumento = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Impressão do Relatório Gerencial", False)
        End If
        If nRetDocumento < 1 Or nRetDocumento = 99 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta respondendo. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              VerOTipoDeRelatorioEfechar_Elgin
              'nRet = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              nReimpressao = 1
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              If nReimpressao = 0 Then
                RetornoBematech = Elgin_FechaComprovanteNaoFiscalVinculado()
              Else
                RetornoBematech = Elgin_FechaRelatorioGerencial()
              End If
              ImprimeCupomTefElgin = False  ' Inicia o processo de não confirmacao de venda (NCN)
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               RetornoBematech = Elgin_UsaComprovanteNaoFiscalVinculado(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   Call BlockInput(True)
   If nReimpressao = 0 Then
      RetornoBematech = Elgin_FechaComprovanteNaoFiscalVinculado()
   Else
      RetornoBematech = Elgin_FechaRelatorioGerencial()
   End If
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       VerOTipoDeRelatorioEfechar_Elgin
       'RetornoBematech = Bematech_FI_FechaPortaSerial()
       GoTo InicioCupomTEF
   Else
      ImprimeCupomTefElgin = False  ' Inicia o processo de não confirmacao de venda (NCN)
      'RetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
Call BlockInput(False)
'RetornoBematech = Bematech_FI_FechaPortaSerial()

ImprimeCupomTefElgin = True

Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomTefElgin"

End Function

Function ImprimeCupomADMElgin(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(True)

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

statusOnlineECF = Space(2)
nRetAbertura = 1
Call BlockInput(True)

Dim vMensagemTerminada As Boolean
Dim MensagemOriginal As String
Dim vPosisaoMensagem, vPosisao, vCorte As Integer

If Elgin_VerificaImpressoraLigada() = 1 Then
   nCopia = 2
   
   MensagemOriginal = cMensagem
   
   While nCopia > 0
   
   cMensagem = MensagemOriginal
TerminaImpressaoTEF:
        If Len(cMensagem) <= 618 Then
            RetornoBematech = Elgin_RelatorioGerencial(cMensagem)
            vMensagemTerminada = True
        Else
            vPosisaoMensagem = 0
            vPosisao = 0
            While vPosisao <= 618 And vPosisao < Len(cMensagem)
                vCorte = vPosisao
                vPosisao = vPosisao + vPosisaoMensagem
                vPosisaoMensagem = InStr(Right(cMensagem, (Len(cMensagem) - vPosisao)), vbCrLf)
            Wend
            RetornoBematech = Elgin_RelatorioGerencial(Left(cMensagem, vCorte))
        End If
        If nCopia = 2 Then
            For i = 1 To 10
                Elgin_RelatorioGerencial " " & vbCrLf
            Next
        End If
        nRetDocumento = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Impressão de Comprovante", False)
        If nRetDocumento < 1 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              
              RetornoBematech = Elgin_FechaRelatorioGerencial()
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              If vMensagemTerminada = True Then
                GoTo InicioCupomTEF
              Else
                GoTo TerminaImpressaoTEF
              End If
           Else
              Call BlockInput(True)
              
              RetornoBematech = Elgin_FechaRelatorioGerencial()
              ImprimeCupomADMElgin = False ' Inicia o processo de não confirmacao de venda (NCN)
              'RetornoBematech = Bematech_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If vMensagemTerminada = False Then
                If Len(Left(cMensagem, vCorte)) < Len(cMensagem) Then
                    cMensagem = Right(cMensagem, (Len(cMensagem) - vCorte))
                    vPosisaoMensagem = 0
                    vMensagemTerminada = False
                Else
                    vMensagemTerminada = True
                End If
                GoTo TerminaImpressaoTEF
            End If
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = Elgin_UsaComprovanteNaoFiscalVinculado(Left(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ", 618))
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               vMensagemTerminada = False
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(True)
   RetornoBematech = Elgin_FechaRelatorioGerencial()
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       RetornoBematech = Elgin_FechaRelatorioGerencial()
       'RetornoBematech = Bematech_FI_FechaPortaSerial()
       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
       GoTo InicioCupomTEF
   Else
      ImprimeCupomADMElgin = False ' Inicia o processo de não confirmacao de venda (NCN)
      'iRetornoBematech = Bematech_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
    
'iRetornoBematech = Bematech_FI_FechaPortaSerial()

Call BlockInput(False)
ImprimeCupomADMElgin = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMElgin"

End Function


Function ImprimeCupomTefDarumaFramework(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String, nValor As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

 
 nContador = 1

InicioCupomTEF:

'While Daruma_FI_AbrePortaSerial() <> 1 And nContador <= 3
'    Call BlockInput(True)
'    MsgBox "Não consegui comunicação com Impressora. Favor Verificar conexão ou Botão On-line", vbInformation, Trim(Str(nContador)) & "ª Tentativa de 3"
'    Call BlockInput(False)
'    nContador = nContador + 1
'    If nContador > 3 Then
'         ImprimeCupomTefDaruma = False ' Inicia o processo de não confirmacao de venda (NCN)
'         Exit Function
'    End If
'
'Wend
If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If


statusOnlineECF = Space(2)


nRetAbertura = 1
Dim pszStatus As String
Dim piStatus As Integer
Dim Str_Informacao As String
Str_Informacao = Space(1211)

pszStatus = Space(2)

rCFVerificarStatus_ECF_Daruma pszStatus, piStatus

If DarumaFramework_VerificarImpLigada() And piStatus = 0 Then
   If nReimpressao = 0 Then
      'nRetAbertura = Daruma_FI_AbreComprovanteNaoFiscalVinculado(cNomeFormaPagamento, "", "")
      
      'Int_Retorno = rRetornarInformacaoSeparador_ECF_Daruma("26", "1", Str_Informacao)

      iCCDAbrirPadrao_ECF_Daruma
      
   End If
   
   If nRetAbertura <> 1 Then
      Call BlockInput(True)
      If MsgBox("Erro na Abertura do comprovante TEF. Deseja Tentar novamente ? ", vbYesNo + vbInformation, "TEF DinnamuS") = vbYes Then
         Call BlockInput(False)
         GoTo InicioCupomTEF
      Else
         ImprimeCupomTefDarumaFramework = False  ' Inicia o processo de não confirmacao de venda (NCN)
         'i1Retorno = Daruma_FI_FechaPortaSerial()
         Call BlockInput(False)
         Exit Function
      End If
   End If
   nCopia = 2
   Call BlockInput(True)
   Dim clMensagemQuebrada As New Collection
   While nCopia > 0
        Set clMensagemQuebrada = QuebraMensagemBematech(cMensagem)
   
        For ij = 1 To clMensagemQuebrada.Count
            If nReimpressao = 0 Then
               nRetDocumento = iCCDImprimirTexto_ECF_Daruma(clMensagemQuebrada(ij))
            Else
               nRetDocumento = iRGImprimirTexto_ECF_Daruma(clMensagemQuebrada(ij))
            End If
        Next
   
        If nRetDocumento <> 1 Then
            Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
           
              'If nReimpressao = 0 Then
              '   nRet = Daruma_FI_FechaComprovanteNaoFiscalVinculado
              'Else
              '  nRet = Daruma_FI_FechaRelatorioGerencial()
              'End If
              DarumaFramework_VerOTipoDeRelatorioEfechar
              'nRet = Daruma_FI_FechaPortaSerial
              Call BlockInput(False)
              nReimpressao = 1
              GoTo InicioCupomTEF
           Else
              Call BlockInput(True)
              If nReimpressao = 0 Then
                 nRet = iCCDFechar_ECF_Daruma
              Else
                nRet = iRGFechar_ECF_Daruma()
              End If
              ImprimeCupomTefDarumaFramework = False  ' Inicia o processo de não confirmacao de venda (NCN)
              'i1Retorno = Daruma_FI_FechaPortaSerial()
             Call BlockInput(False)
              Exit Function
           End If
        Else
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = iCCDImprimirTexto_ECF_Daruma(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
               
            End If
        End If
        nCopia = nCopia - 1
   Wend
   Call BlockInput(True)
   If nReimpressao = 0 Then
   
      nRet = iCCDFechar_ECF_Daruma
   Else
      nRet = iRGFechar_ECF_Daruma()
   End If
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       DarumaFramework_VerOTipoDeRelatorioEfechar
       'nRet = Daruma_FI_FechaPortaSerial
       GoTo InicioCupomTEF
   Else
      
      ImprimeCupomTefDarumaFramework = False  ' Inicia o processo de não confirmacao de venda (NCN)
      'i1Retorno = Daruma_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
Call BlockInput(False)
'i1Retorno = Daruma_FI_FechaPortaSerial()

ImprimeCupomTefDarumaFramework = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomTefDarumaFramework"
 
End Function



Function ImprimeCupomADMDarumaFramework(ByVal cMensagem As String, nReimpressao As Integer, ByVal cNomeFormaPagamento As String) As Boolean
On Error GoTo dkjdfjkdfjk
cMensagem = Replace(cMensagem, Chr(34), " ")
'nReimpressao=0 -> Comprovante fiscal Vinculado
'nReimpressao=1 -> Relatorio Gerencial

cFormaDePagamento = "Cartao de Credito" ' Receber esta informação do Sistema
nTentativas = 0

nContador = 1

InicioCupomTEF:

Call BlockInput(True)

If Trim(cNomeFormaPagamento) = "" Then
   cNomeFormaPagamento = "CARTAO"
End If

Dim pszStatus As String
Dim piStatus As Integer
Dim Str_Informacao As String
Str_Informacao = Space(1211)

pszStatus = Space(2)


rCFVerificarStatus_ECF_Daruma pszStatus, piStatus
nRetAbertura = 1
Call BlockInput(True)
If DarumaFramework_VerificarImpLigada() And piStatus = 0 Then
    
   
   nCopia = 2
   Dim vrCupomTEFSeparado As New Collection
   While nCopia > 0
          
          
          
          Set vrCupomTEFSeparado = QuebraMensagemBematech(cMensagem)
          For i = 1 To vrCupomTEFSeparado.Count
              nRetDocumento = iRGImprimirTexto_ECF_Daruma(vrCupomTEFSeparado(i))
          Next
          
        
        If nRetDocumento <> 1 Then
           Call BlockInput(False)
           If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
              Call BlockInput(True)
              iRGFechar_ECF_Daruma
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              GoTo InicioCupomTEF
           Else
              Call BlockInput(True)
              nRet = iRGFechar_ECF_Daruma()
              ImprimeCupomADMDarumaFramework = False  ' Inicia o processo de não confirmacao de venda (NCN)
              'i1Retorno = Daruma_FI_FechaPortaSerial()
              nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
              Call BlockInput(False)
              Exit Function
           End If
        Else
            If nCopia = 2 Then
               Call BlockInput(True)
               nRet = iRGImprimirTexto_ECF_Daruma(" " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " " + " " + vbCrLf + " ")
               nRet = mensagem_tef("Destaque a primeira Via do comprovante. " + vbCr + vbLf + "Você tem 5(cinco) segundos para o inicio da impressão da 2º Via", 5, "S")
            End If
        End If
        nCopia = nCopia - 1
   Wend
   
   Call BlockInput(True)
   iRGFechar_ECF_Daruma
   nRet = mensagem_tef("Aguarde..... " + vbCr + vbLf, 5, "S")
   
   
Else
   Call BlockInput(False)
   If MsgBox("Impressora não esta ligada. Favor verificar." + vbCr + vbLf + " Deseja tentar novamente a impressão ?", vbYesNo, "DinnamuS TEF") = vbYes Then
       Call BlockInput(True)
       nRet = iRGFechar_ECF_Daruma()
       'nRet = Daruma_FI_FechaPortaSerial
       nRet = mensagem_tef("Aguarde.... " + vbCr + vbLf, 5, "S")
       GoTo InicioCupomTEF
   Else
      ImprimeCupomADMDarumaFramework = False  ' Inicia o processo de não confirmacao de venda (NCN)
      'i1Retorno = Daruma_FI_FechaPortaSerial()
      Call BlockInput(False)
      Exit Function
   End If
End If
 
    
'i1Retorno = Daruma_FI_FechaPortaSerial()
Call BlockInput(False)
ImprimeCupomADMDarumaFramework = True
Exit Function
dkjdfjkdfjk:
MsgBox Err.Description & "-ImprimeCupomADMDarumaFramework"

End Function

Function PastaTEF_REQ() As String
On Error GoTo dsdksjkj

If IsNull(Form1.lojaAtual.Recordset.Fields("tef_pasta_req").Value) Then
    PastaTEF_REQ = "c:\tef_dial\req"
Else
    PastaTEF_REQ = Form1.lojaAtual.Recordset.Fields("tef_pasta_req").Value
End If


Exit Function
dsdksjkj:
MsgBox Err.Description
End Function



Function PastaTEF_RESP() As String
On Error GoTo dsdksjkj

If IsNull(Form1.lojaAtual.Recordset.Fields("tef_pasta_resp").Value) Then
    PastaTEF_RESP = "c:\tef_dial\resp"
Else
    PastaTEF_RESP = Form1.lojaAtual.Recordset.Fields("tef_pasta_resp").Value
End If


Exit Function
dsdksjkj:
MsgBox Err.Description
End Function


