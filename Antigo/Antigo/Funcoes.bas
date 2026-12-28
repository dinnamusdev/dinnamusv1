Attribute VB_Name = "Funcoes"
Public bInstalacaoValida As Boolean
Public ativacao As Integer
Public UsuarioCaixa As Boolean
Public CodUsuarioCaixa As Integer
Public CodUsuarioCaixaVenda As Integer
Private Const nBUFFER As Long = 1024
Public Const nExecucao_Verde As Long = 65280
Public Const nAberto_Amarelo As Long = 65535
Public Const nConcluido_Azul As Long = 16711680
Public Const nEntregue_Preto As Long = 0


 
Public Function tiraVirgula2(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula2 = cTextoSemVirgula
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

Function Padr(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padr = cTexto + Repli(cCar, nTam - Len(cTexto))

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Function PadC(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

PadC = Repli(cCar, nTam - Len(cTexto) / 2) + cTexto + Repli(cCar, nTam - Len(cTexto) / 2)

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function



Function Padl(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padl = Repli(cCar, nTam - Len(cTexto)) + cTexto

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Function mensagem_Dinnamus(ByVal cMensagem As String, ByVal nTempo As Integer, cTitulo As String, Optional ByVal cVIP As String) As Integer
On Error GoTo skjsdkj
Dim Form1 As Form
MensagemTEF.TITULO = cTitulo
MensagemTEF.mensagem = cMensagem
MensagemTEF.duracao = nTempo
If Not IsNull(cVIP) Then
   MensagemTEF.VIP = cVIP
End If

MensagemTEF.Show 1

Exit Function
skjsdkj:
MsgBox Err.Description
Resume Next

End Function

Function RetornaPrecoVenda(nChaveunica As Currency) As Currency
On Error GoTo sdjskdjsk
 
 MovProdEst.adoTabPreco.RecordSource = "select * from itenstabelapreco where codigoproduto=" & nChaveunica
 MovProdEst.adoTabPreco.Refresh
 
 With MovProdEst.adoTabPreco.Recordset
      If .RecordCount > 0 Then
         RetornaPrecoVenda = IIf(IsNull(!PrecoVenda) = True, 0, !PrecoVenda)
      Else
        RetornaPrecoVenda = 0
      End If
 End With

Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
End Function

Public Sub SalvaImagensGrandes(f As ADODB.Field, File As String)
    Dim b()      As Byte
    Dim ff       As Long
    Dim i        As Long
    Dim FileLen  As Long
    Dim Blocks   As Long
    Dim LeftOver As Long

    On Error GoTo ErrHandler
    ff = FreeFile
    If Len(File) = 0 Then
        File = "temppic.bmp"
    End If
        
        Open File For Binary Access Read As ff

    FileLen = LOF(ff)
    Blocks = Int(FileLen / nBUFFER)
    LeftOver = FileLen Mod nBUFFER
    
    ReDim b(LeftOver)
    Get ff, , b()
    f.AppendChunk b()
  
    ReDim b(nBUFFER)
    For i = 1 To Blocks
        Get ff, , b()
        f.AppendChunk b()
    Next
    Close ff

Exit Sub
ErrHandler:
MsgBox "ERROR: " & Err.Description
End Sub

Function FormatarNumero(ByVal cNumero) As String
On Error GoTo DKFJDKJ
 
    cNumeroNovo = cNumero
    If VarType(cNumeroNovo) <> vbString Then
       cNumeroNovo = CStr(cNumeroNovo)
    End If
    
    cNumeroNovo = Replace(cNumeroNovo, ",", ".")
    nPosPonto = Rat(cNumeroNovo, ".")
    
    nFaltaDecimal = (nPosPonto + 2) - Len(Trim(cNumeroNovo))
    cNumeroNovo = cNumeroNovo & IIf(nPosPonto = 0, ".00", Repli("0", nFaltaDecimal))
    
    FormatarNumero = cNumeroNovo

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Function Truncamento(ByVal cNumero As String) As String
On Error GoTo DKFJDKJ
    
    If IsNull(CDbl(Trim(cNumero))) = False Then
        Dim vPosicao, vNumeroDeCasas As Integer
        Dim vNumeroTratado As String
        vNumeroTratado = CStr(CDbl(Trim(cNumero)))
        vPosicao = InStr(vNumeroTratado, ".")
        If vPosicao > 0 Then
            vNumeroDeCasas = Len(vNumeroTratado) - vPosicao
            If vNumeroDeCasas > 2 Then
                Truncamento = Left(vNumeroTratado, Len(vNumeroTratado) - (vNumeroDeCasas - 2))
            Else
                Truncamento = vNumeroTratado
            End If
        Else
            Truncamento = vNumeroTratado
        End If
    End If
    
Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Sub FileToBlob(fld As ADODB.Field, filename As String, _
    Optional ChunkSize As Long = 8192)
    Dim fnum As Integer, bytesLeft As Long, bytes As Long
    Dim tmp() As Byte
    
    ' Raise an error if the field doesn't support GetChunk.
    If (fld.Attributes And adFldLong) = 0 Then
        Err.Raise 1001, , "Field doesn't support the GetChunk method."
    End If
    ' Open the file; raise an error if the file doesn't exist.
    If Dir$(filename) = "" Then Err.Raise 53, , "File not found"
    
    fnum = FreeFile
    Open filename For Binary As fnum
    ' Read the file in chunks, and append data to the field.
    bytesLeft = LOF(fnum)
    Do While bytesLeft
        bytes = bytesLeft
        If bytes > ChunkSize Then bytes = ChunkSize
        ReDim tmp(1 To bytes) As Byte
        Get #1, , tmp
        fld.AppendChunk tmp
        bytesLeft = bytesLeft - bytes
    Loop
    
    Close #fnum
End Sub

Function DiaDaSemana(dData As Date, cCidade As String) As String
On Error Resume Next
vrMes = Array("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")

DiaDaSemana = cCidade & " , " & Format(Day(dData), "00") & " de " & vrMes(Month(dData) - 1) & " de " & Year(dData)

End Function

Function Consulta_Financeiras_Detalhada(nTipo As Integer, dHoje As Date, nLoja As Integer, cStringConexao As String) As ADODB.Recordset
On Error GoTo kfdjfdkjk

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
Dim nPGEmDia As Currency: Dim nPGAntecipada As Currency: Dim nPGAtrasado As Currency
Dim nAbertoAtrasados As Currency: Dim nAbertoHoje As Currency: Dim nAbertoAVencer As Currency
Dim clValores As New Collection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

If nTipo = 1 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 2 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento >apagar.vencimento and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 3 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento < apagar.vencimento and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 4 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento<'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

 
ElseIf nTipo = 5 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

 
ElseIf nTipo = 6 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

           
End If
 

Set Consulta_Financeiras_Detalhada = cnConexao.Execute(cStringSQL)

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function


Function Consulta_Financeiras(dHoje As Date, nLoja As Integer, cStringConexao As String) As Collection
On Error GoTo kfdjfdkjk

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
Dim nPGEmDia As Currency: Dim nPGAntecipada As Currency: Dim nPGAtrasado As Currency
Dim nAbertoAtrasados As Currency: Dim nAbertoHoje As Currency: Dim nAbertoAVencer As Currency
Dim clValores As New Collection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoHoje  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and " & _
             "apagar.loja=" & nLoja

nPGEmDia = cnConexao.Execute(cStringSQL)!ValorPagoHoje

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoAtrasado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento >apagar.vencimento and " & _
             "apagar.loja=" & nLoja

nPGAtrasado = cnConexao.Execute(cStringSQL)!ValorPagoAtrasado

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoAntecipado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento < apagar.vencimento and " & _
             "apagar.loja=" & nLoja

nPGAntecipada = cnConexao.Execute(cStringSQL)!ValorPagoAntecipado


cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoAtrasado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento<'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoAtrasados = cnConexao.Execute(cStringSQL)!ValorAbertoAtrasado

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoHoje  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoHoje = cnConexao.Execute(cStringSQL)!ValorAbertoHoje

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoAVencer  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoAVencer = cnConexao.Execute(cStringSQL)!ValorAbertoAVencer

clValores.Add nPGEmDia
clValores.Add nPGAntecipada
clValores.Add nPGAtrasado
clValores.Add nAbertoAtrasados
clValores.Add nAbertoHoje
clValores.Add nAbertoAVencer

cnConexao.Close

Set cnConexao = Nothing

Set Consulta_Financeiras = clValores

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function
Function DiaDocumentos_Aberto(dDataInicial As Date, dDataFinal As Date, nLoja As Integer, cStringCon As String) As ADODB.Recordset
On Error GoTo dfkdfdkjk

Dim cStringSQL As String
Dim rstDocumentoAberto As New ADODB.Recordset
Dim cnConexao As New ADODB.Connection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringCon

cStringSQL = "SELECT vencimento " & _
             "vencimento  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>='" & Format(dDataInicial, "mm/dd/yyyy") & "' and " & _
             "apagar.vencimento<='" & Format(dDataFinal, "mm/dd/yyyy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja & " " & _
             "group by apagar.vencimento"

Set rstDocumentoAberto = cnConexao.Execute(cStringSQL)

Set DiaDocumentos_Aberto = rstDocumentoAberto

Exit Function

dfkdfdkjk:
MsgBox Err.Description
Resume Next

End Function


Function FormularioIdentificarUsuario() As Integer
On Error GoTo skdjsdkjsk
 

IdentificarUsuario.Show 1

FormularioIdentificarUsuario = IdentificarUsuario.nCodigoUsuario


Exit Function
skdjsdkjsk:
MsgBox Err.Description

End Function
Function AjustaComissoes_Conexao(cStringConexao As String) As Boolean
On Error GoTo skdjskj
Dim bRetornoAcao As Boolean
If Not InicializaConexao(cStringConexao) Then Exit Function

bRetornoAcao = AjustaComissoes_Conexao_Acao()

If Not TerminaConexao(Not bRetornoAcao) Then Exit Function

AjustaComissoes_Conexao = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function AjustaComissoes_Conexao_Acao() As Boolean
On Error GoTo kdjskdjsk

If Not AjustaComissoes_Conexao_SQL() Then Exit Function

AjustaComissoes_Conexao_Acao = True

Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function
Function AjustaComissoes_Conexao_SQL() As Boolean
On Error GoTo sdkjskjdsk
Dim cStringSQL As String

Dim rst_ListaDeOS As New ADODB.Recordset

Set rst_ListaDeOS = cnConexaoUniversal.Execute("select  distinct codigo from atendimento where situacao ='Concluido' or situacao='Entregue' order by codigo")
With rst_ListaDeOS
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
       
                  If Not AtendimentoServicos.CalculaComissaoServico(!codigo, 1, True) Then Exit Function
                  
                  If Not AtendimentoServicos.CalculaComissaoServico(!codigo, 2, True) Then Exit Function
                 .MoveNext
       Wend
    End If
    
    
End With

AjustaComissoes_Conexao_SQL = True

Exit Function
sdkjskjdsk:
MsgBox Err.Description & "-" & cStringSQL & vbCrLf & vbCrLf & cMensagemContateOSuporte

End Function
Function NomeComEspacos(cTexto As String, nTam As Integer)
        If Len(Trim(cTexto)) < nTam Then
             NomeComEspacos = cTexto & Space(nTam - Len(Trim(cTexto)))
        Else
             NomeComEspacos = cTexto
        End If
End Function

Public Function CopiarRecordset(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CopiarRecordset = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function CarregarFotosCliente(dDaoDinnamuSFoto As DAO_DINNAMUS.Conexao, nCodigoCliente As Long, Optional nIDFotoAnterior As Long) As ADODB.Recordset
On Error GoTo skjskdj

Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamuSFoto.Gerar_ResultSet_Editaval("select top 1 Id,CodigoCliente,Foto from clientes_foto where CodigoCliente=" & nCodigoCliente & IIf(nIDFotoAnterior > 0, " id >=" & nIDFotoAnterior, ""), adOpenStatic, adLockPessimistic)

Set CarregarFotosCliente = rstTmp

Exit Function
skjskdj:
MsgBox Err.Description
End Function




Public Function PrepararArquivo()
Dim cConteudo, cNovaLinha, cNovoConteudo As String, vrDados As Variant
Dim nid As Integer
cConteudo = LerArquivo("H:\BANCOS_DINNAMUS\RIO JORDAO\produtos.txt")
vrDados = Split(cConteudo, vbLf & vbCr)

For i = 0 To UBound(vrDados) - 1
    If Len(Trim(vrDados(i))) > 3 Then
       
       cNovaLinha = Mid(vrDados(i), 1, 18) & ";" & Mid(vrDados(i), 19, Len(vrDados(i)) - 20)
       cNovoConteudo = cNovoConteudo & cNovaLinha & vbCrLf
       
    End If

Next



GravaArquivoComConteudo "H:\BANCOS_DINNAMUS\RIO JORDAO\produtos2.txt", cNovoConteudo

Debug.Print "fim"

End Function





Function GravaArquivoComConteudo(cNomeArquivo As String, cConteudo As String) As Boolean
On Error GoTo sdkjskdjk


nHdlArquivo = FreeFile

cNomeArquivo = Replace(cNomeArquivo, "\\", "\")

Open cNomeArquivo For Binary As #nHdlArquivo
Put #nHdlArquivo, , cConteudo
Close #nHdlArquivo

GravaArquivoComConteudo = True


Exit Function
sdkjskdjk:
Close #nHdlArquivo
MsgBox Err.Description
GravaArquivo = False

End Function



Function AlinhaNumero(cTexto As String, nTam As Integer)
        If Len(Trim(cTexto)) < nTam Then
             AlinhaNumero = Space(nTam - Len(Trim(cTexto))) & cTexto
        Else
             AlinhaNumero = cTexto
        End If
End Function

