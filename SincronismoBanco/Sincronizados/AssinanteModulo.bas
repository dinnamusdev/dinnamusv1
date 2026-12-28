Attribute VB_Name = "AssinanteModulo_FrmAssinante"
Private clDadosUltimoPacote As New Collection
Function Assinante_ReceberPacote(cNomeArquivoPacote As String, cUsuario As String, nCodigoAssinante As Integer, cChaveAssinante As String, sServidorSQLAssinanteSelecionado As ServidorSQL, Optional bIgnorarExcecao As Boolean) As Boolean
On Error GoTo jdfkjdk

If Not Assinante_LimparArquivoTmp() Then Exit Function

If Assinante_ReceberPacote_PrepararArquivos(cNomeArquivoPacote, cChaveAssinante) Then
   
   If Not Assinante_ReceberPacote_ConexaoOffline_Inicializar(sServidorSQLAssinanteSelecionado) Then Exit Function
   Dim nStatus As Integer
   nStatus = Assinante_ReceberPacote_VerificarAExistenciaDoPacote(cNomeArquivoPacote, cChaveAssinante)
   If nStatus = 1 Then
      MensagemAoUsuario "O Pacote " & Dir(cNomeArquivoPacote) & " já foi recebido", "Alerta"
      Exit Function
   ElseIf nStatus < 0 Then 'Falha na verificação
          Exit Function
   End If
      
   Dim rstTransacaoes As ADODB.Recordset
   
   Set rstTransacaoes = XML_Para_Recordset(LerArquivo(Replace(UCase(Dir(cNomeArquivoPacote)), ".DTZ", ".DT"), frmAssinante))
   
   If Not Assinante_ReceberPacote_ProcessarTransacoes(rstTransacaoes, cNomeArquivoPacote, cUsuario, nCodigoAssinante, cChaveAssinante, bIgnorarExcecao) Then Exit Function
   
      
Else
    Exit Function
End If

Assinante_ReceberPacote = True

Exit Function
jdfkjdk:
MsgBox "Assinante_ReceberPacote & " - Err.Description, vbExclamation

End Function
Function Assinante_LimparArquivoTmp() As Boolean
On Error GoTo dkfjdkj

Dim cNomeArquivo As String
For i = 1 To clTiposArquivo.Count
    
    cNomeArquivo = Dir("*." & clTiposArquivo(i))
    While Len(Trim(cNomeArquivo)) > 0
          Kill cNomeArquivo
          cNomeArquivo = Dir
    Wend
    
Next

Assinante_LimparArquivoTmp = True

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function
Function Assinante_ReceberPacote_PrepararArquivos(cNomeArquivo As String, cChaveAssinante As String) As Boolean
On Error GoTo skjskdjsk

Dim cCRC_Origem As String
Dim cCRC_Dados As String
Dim cCRC_Header As String
Dim vrCRC As Variant
Dim cNomeArquivoDados As String
Dim cNomeArquivoHeader As String
Dim cMensagemVerificacao As String

MensagemAoUsuario "Obtendo o arquivo de transação do pacote recebido", "Alerta"

If Not ExtractZipArquivo(cNomeArquivo, CurDir) Then Exit Function
   
cMensagemVerificacao = Assinante_ReceberPacote_VerificarProcedenciaDoPacote(cNomeArquivo, cChaveAssinante)

If Len(Trim(cMensagemVerificacao)) > 0 Then
   MensagemAoUsuario cMensagemVerificacao
   Exit Function
End If

cCRC_Origem = Replace(LerArquivo(Replace(UCase(Dir(cNomeArquivo)), ".DTZ", ".CRC")), vbLf, "")

cNomeArquivoHeader = Replace(UCase(Dir(cNomeArquivo)), "DTZ", "DTH")
cNomeArquivoDados = Replace(UCase(Dir(cNomeArquivo)), "DTZ", "DT")

vrCRC = Split(cCRC_Origem, vbCr)

For i = 0 To UBound(vrCRC)
    If vrCRC(i) Like cNomeArquivoHeader & "*" Then
       vrCRCArquivo = Split(vrCRC(i), "=")
       cCRC_Header = vrCRCArquivo(1)
    ElseIf vrCRC(i) Like cNomeArquivoDados & "*" Then
           vrCRCArquivo = Split(vrCRC(i), "=")
           cCRC_Dados = vrCRCArquivo(1)
    End If
Next

MensagemAoUsuario "Validando o arquivo de transação...aguarde", "Alerta"

If cCRC_Dados <> GetFileMD5HashCode(cNomeArquivoDados) Then
   MensagemAoUsuario "O arquivo de transações não passou pelo processo de validação. Recebimento não realizado", "Alerta"
   Exit Function
End If

If cCRC_Header <> GetFileMD5HashCode(cNomeArquivoHeader) Then
   MensagemAoUsuario "O arquivo de cabeçalho não passou pelo processo de validação. Recebimento não realizado", "Alerta"
   Exit Function
End If
MensagemAoUsuario "Validação realizada com sucesso", "Alerta"

Assinante_ReceberPacote_PrepararArquivos = True


Exit Function
skjskdjsk:
MsgBox "Assinante_ReceberPacote_PrepararArquivos - " & Err.Description, vbExclamation
Resume Next

End Function
Function Assinante_ReceberPacote_ProcessarTransacoes(rstTransacoes As ADODB.Recordset, cNomeArquivoPacote As String, cNomeUsuario As String, nCodigoAssinante As Integer, cChaveAssinante As String, Optional bIgnorarExcecao As Boolean) As Boolean
On Error GoTo jdfkjdk

dDao_Assinante_Selecionado.IniciarTransacao

If Assinante_ReceberPacote_ProcessarTransacoes_ExecutarComando(rstTransacoes, cNomeArquivoPacote, cNomeUsuario, nCodigoAssinante, cChaveAssinante, bIgnorarExcecao) Then
   dDao_Assinante_Selecionado.ConfirmarTransacao
   Assinante_ReceberPacote_ProcessarTransacoes = True
Else
   dDao_Assinante_Selecionado.DesfazerTransacao
End If

Exit Function
jdfkjdk:
MsgBox "Assinante_ReceberPacote_ProcessarTransacoes - " & Err.Description, vbExclamation

End Function
Function Assinante_ReceberPacote_ProcessarTransacoes_ExecutarComando(rstTransacoes As ADODB.Recordset, cNomeArquivoPacote As String, cNomeUsuario As String, nCodigoAssinante As Integer, cChaveAssinante As String, Optional bIgnorarExcecao As Boolean) As Boolean
On Error GoTo jdfkjdk
Dim nUltimaTransacao As Long
Dim bInclusao As Boolean
With rstTransacoes
     
     If .RecordCount > 0 Then
        MensagemAoUsuario "Processando transações...Aguarde", "Alerta"
        .MoveFirst
        Dim rstTmp As ADODB.Recordset
        Dim cStringExcecao As String
        cStringExcecao = "INSERT INTO LOJAS"
        While Not .EOF
                  DoEvents
                  bInclusao = False
                 ' MensagemAoUsuario !comandoSQL & vbCrLf, "Alerta"
                  If Left(UCase(!comandosql), Len(cStringExcecao)) <> cStringExcecao Then
                    frmAssinante.Caption = "Replicador DinnamuS 1.0 -  Assinante : Processando " & .AbsolutePosition & "/" & .RecordCount
                    If UCase(Trim(Left(!comandosql, 6))) = "INSERT" Then
                       Set rstTmp = dDao_Assinante_Selecionado.GerarResultSet("select isnull(IDENT_INCR('" & !nometabela & "'),-1) Identidade ")
                       If rstTmp.RecordCount > 0 Then
                          If rstTmp!identidade >= 0 Then
                             If Not dDao_Assinante_Selecionado.ExecutarSQL("set identity_insert " & !nometabela & " on ") Then
                                MensagemAoUsuario dDao_Assinante_Selecionado.MensagemErro, "Erro"
                                Exit Function
                             End If
                             bInclusao = True
                          End If
                       End If
                    End If
                    
                    If Not dDao_Assinante_Selecionado.ExecutarSQL(!comandosql) Then
                      MensagemAoUsuario dDao_Assinante_Selecionado.MensagemErro, "Alerta"
                      If Not bIgnorarExcecao Then
                         Exit Function
                      End If
                    End If
                    
                    If bInclusao Then
                       If Not dDao_Assinante_Selecionado.ExecutarSQL("set identity_insert " & !nometabela & " off ") Then
                          MensagemAoUsuario dDao_Assinante_Selecionado.MensagemErro, "Erro"
                          Exit Function
                       End If
                    End If
                  End If
                  nUltimaTransacao = !IdentificadorDeProcesso
                  .MoveNext
        Wend
     End If
     
     
End With
Dim dData As Date
dData = date
Dim cHora As String
cHora = Time

If Not Assinante_ReceberPacote_GerarArquivoDeConfirmacao(nCodigoAssinante, cChaveAssinante, cNomeArquivoPacote, nUltimaTransacao, dData, cHora, cNomeUsuario) Then Exit Function

If Not Assinante_ReceberPacote_GravarDadosDoPacote(nCodigoAssinante, cChaveAssinante, cNomeArquivoPacote, cNomeUsuario, dData, cHora) Then Exit Function

Assinante_ReceberPacote_ProcessarTransacoes_ExecutarComando = True

Exit Function
jdfkjdk:
MsgBox "Assinante_ReceberPacote_ProcessarTransacoes_ExecutarComando - " & Err.Description, vbExclamation

End Function

Function Assinante_ReceberPacote_GravarDadosDoPacote(nCodigoAssinante As Integer, cChaveAssinante As String, cNomeArquivoPacote As String, cUsuario As String, dData As Date, cHora As String) As Boolean
On Error GoTo sdskjk

Dim cIdentiticacaoDoPacote As String
Dim vrConteudoArquivoHeader As Variant
Dim dDataEnviada As Date
Dim cHoraEnviada As String
Dim cStringSQL As String

vrConteudoArquivoHeader = Split(Assinante_ReceberPacote_ObterInformacaoDoPacote(cNomeArquivoPacote), "|")

dDataEnviada = CDate(Format(vrConteudoArquivoHeader(0), "0#/0#/####"))
cHoraEnviada = Format(vrConteudoArquivoHeader(1), "0#:0#:0#")
cIdentiticacaoDoPacote = Replace(Replace(vrConteudoArquivoHeader(2), vbCr, ""), vbLf, "")


cStringSQL = "insert into Sincronismo_Assinante_PacotesRecebidos (CodigoAssinante,ChaveAssinante,Pacote,Enviado,Recebido,Usuario) values(" & nCodigoAssinante & ",'" & cChaveAssinante & "','" & cIdentiticacaoDoPacote & "','" & Format(dDataEnviada, "mm/dd/yyyy") & " " & cHoraEnviada & "','" & Format(dData, "mm/dd/yyyy") & " " & cHora & "','" & Left(cUsuario, 100) & "')"

If dDao_ServidorAssinantes.ExecutarSQL(cStringSQL) Then
   Assinante_ReceberPacote_GravarDadosDoPacote = True
Else
   MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro, "Alerta"
End If

Exit Function
sdskjk:
MsgBox "Assinante_ReceberPacote_GravarDadosDoPacote - " & Err.Description, vbExclamation
End Function
Function Assinante_ReceberPacote_VerificarProcedenciaDoPacote(cNomeArquivoPacote As String, cChaveAssinante As String) As String
On Error GoTo asdjsak
Dim vrConteudoArquivoPacote As Variant
Dim cMensagemAoOperador As String
Dim vrDadosPacote As Variant
vrConteudoArquivoPacote = Split(Assinante_ReceberPacote_ObterInformacaoDoPacote(cNomeArquivoPacote), "|")

vrDadosPacote = Split(Base64Decode(vrConteudoArquivoPacote(2)), "|")

If cChaveAssinante <> Trim(vrDadosPacote(2)) Then
   cMensagemAoOperador = "O pacote não foi enviado para este assinante. O destino correto do arquivo é :" & vrDadosPacote(1)
Else
   If UCase(Trim(vrDadosPacote(5))) <> "TRANSACAO" Then
       cMensagemAoOperador = "Este arquivo não possui a identificação dos arquivo de transação"
   Else
       Dim nUltimaTransacao_UltimoPacoteRecebido As Long
       Dim nPrimeiraTransacaoDoPacoteAtual As Long
       nUltimaTransacao_UltimoPacoteRecebido = Assinante_ReceberPacote_ObterInfoUltimoPacoteRecebido_UltimaTransacao(CInt(vrDadosPacote(0)), cChaveAssinante)
       nPrimeiraTransacaoDoPacoteAtual = CDbl(vrDadosPacote(3))
       If nUltimaTransacao_UltimoPacoteRecebido + 1 <> nPrimeiraTransacaoDoPacoteAtual Then
          cMensagemAoOperador = "O pacote não esta na sequência adequada. A ultima transação recebida é:" & nUltimaTransacao_UltimoPacoteRecebido & ". A Primeira transação do Pacote atual é:" & nPrimeiraTransacaoDoPacoteAtual
       End If
   End If
   
End If


Assinante_ReceberPacote_VerificarProcedenciaDoPacote = cMensagemAoOperador

Exit Function
asdjsak:
MsgBox "Assinante_ReceberPacote_VerificarProcedenciaDoPacote - " & Err.Description, vbExclamation

End Function
Private Function Assinante_ReceberPacote_ObterInfoUltimoPacoteRecebido_UltimaTransacao(nCodigoAssinante As Integer, cChaveAssinante As String) As Long
On Error GoTo dkfjdkfj

Dim nUltimaTransacao As Long
Dim vrDadosPacote As Variant
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDao_ServidorAssinantes.GerarResultSet("select top 1 pacote from Sincronismo_Assinante_PacotesRecebidos where ChaveAssinante='" & cChaveAssinante & "' order by Recebido desc")

With rstTmp
     If .RecordCount > 0 Then
        vrDadosPacote = Split(Base64Decode(!pacote), "|")
        nUltimaTransacao = CDbl(vrDadosPacote(4))
        
     End If
End With

Assinante_ReceberPacote_ObterInfoUltimoPacoteRecebido_UltimaTransacao = nUltimaTransacao

Exit Function
dkfjdkfj:
MsgBox "Assinante_ReceberPacote_ObterInfoUltimoPacoteRecebido_UltimaTransacao - " & Err.Description, vbExclamation
End Function

Public Function Assinante_ReceberPacote_ObterInformacaoDoPacote(cNomeArquivoPacote As String) As String
On Error GoTo skdjskjk


Assinante_ReceberPacote_ObterInformacaoDoPacote = LerArquivo(Replace(UCase(Dir(cNomeArquivoPacote)), ".DTZ", ".DTH"))


Exit Function
skdjskjk:
MsgBox "Assinante_ReceberPacote_ObterInformacaoDoPacote - " & Err.Description, vbExclamation
End Function
Function Assinante_ReceberPacote_VerificarAExistenciaDoPacote(cNomeArquivoPacote As String, cChaveAssinante As String) As Integer
On Error GoTo skdjskjk
'0  Não Existe
'1  Existe
'-1 Error
Dim nRetorno As Integer
Dim vrDadosHeader As Variant
nRetorno = 0
vrDadosHeader = Split(Replace(Replace(Assinante_ReceberPacote_ObterInformacaoDoPacote(cNomeArquivoPacote), vbCr, ""), vbLf, ""), "|")
Dim nCodigoAssinante As String
Dim rstTmp As ADODB.Recordset
Dim cStringSQL As String

cStringSQL = "select 1 from Sincronismo_Assinante_PacotesRecebidos where ChaveAssinante ='" & cChaveAssinante & "' and pacote='" & Replace(Replace(vrDadosHeader(2), vbCr, ""), vbLf, "") & "'"

Set rstTmp = dDao_ServidorAssinantes.GerarResultSet(cStringSQL)

If rstTmp.RecordCount > 0 Then
   nRetorno = 1
End If

Assinante_ReceberPacote_VerificarAExistenciaDoPacote = nRetorno

Exit Function
skdjskjk:
Assinante_ReceberPacote_VerificarAExistenciaDoPacote = -1
MsgBox "Assinante_ReceberPacote_VerificarAExistenciaDoPacote - " & Err.Description, vbExclamation
MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro
End Function

Function Assinante_ReceberPacote_ConexaoOffline_Inicializar(sServidorSQLAssinanteSelecionado As ServidorSQL) As Boolean
On Error GoTo sdjskdj

If dDao_Assinante_Selecionado Is Nothing Then
    Set dDao_Assinante_Selecionado = New DAO_DinnamuS.DAO_Generico
    If dDao_Assinante_Selecionado.InicializaConexao(sServidorSQLAssinanteSelecionado) Then
        MensagemAoUsuario "Conectando ao servidor " & sServidorSQLAssinanteSelecionado.Host & " - Banco : " & sServidorSQLAssinanteSelecionado.Banco, "Alerta"
    Else
        MensagemAoUsuario dDao_Assinante_Selecionado.MensagemErro & " - " & "Não foi possível conectar o servidor", "Alerta"
        Exit Function
    End If
End If
  
    

Assinante_ReceberPacote_ConexaoOffline_Inicializar = True

Exit Function
sdjskdj:
MsgBox "Assinante_ReceberPacote_ConexaoOffline_Inicializar - " & Err.Description, vbExclamation
End Function


Private Function Assinante_ReceberPacote_GerarArquivoDeConfirmacao(nCodigoAssinante As Integer, cChaveAssinante As String, cNomeArquivoPacote As String, nUltimaTransacaoProcessada As Long, dData As Date, cHora As String, cNomeUsuario As String) As Boolean
On Error GoTo ksdjskj
Dim nRetorno As Integer
Dim cConteudoDoArquivoConfirmacao As String
Dim nHandle As Integer
Dim cNomeArquivoConfirmacao As String


cNomeArquivoConfirmacao = Replace(UCase(Dir(cNomeArquivoPacote)), ".DTZ", ".DCF")

cConteudoDoArquivoConfirmacao = Trim(CStr(nCodigoAssinante)) & "|" & cChaveAssinante & "|" & Format(dData, "ddmmyyyy") & "|" & Format(cHora, "HHMMSS") & "|" & Trim(Str(nUltimaTransacaoProcessada)) & "|" & cNomeUsuario

cConteudoDoArquivoConfirmacao = Base64Encode(crc32_Validador.CalculateString(cConteudoDoArquivoConfirmacao) & "<<CONFIRMACAO>>" & cConteudoDoArquivoConfirmacao)

nHandle = CriarArquivo(cNomeArquivoConfirmacao)

nRetorno = GravaLinhaNoArquivo(nHandle, cConteudoDoArquivoConfirmacao)
Close #nHandle
If nRetorno <> 0 Then
   Dim clArquivo As New Collection
   clArquivo.Add (cNomeArquivoConfirmacao)
   Assinante_ReceberPacote_GerarArquivoDeConfirmacao = ZipArquivo(clArquivo, cNomeArquivoPacote, True)
End If
  
Exit Function
ksdjskj:
MsgBox "Assinante_ReceberPacote_GerarArquivoDeConfirmacao - " & Err.Description, vbExclamation

End Function

Private Sub MensagemAoUsuario(cMensagem As String, Optional cTipo As String)
On Error GoTo skdjskj

If Len(Trim(cMensagem)) > 0 Then
   frmAssinante.rtLog.Text = frmAssinante.rtLog.Text & date & ":" & Time & " " & cMensagem & vbCrLf
   
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Public Function Assinante_ListaPacotes(Optional cChaveAssinante As String) As ADODB.Recordset
On Error GoTo skdjsk


Set Assinante_ListaPacotes = dDao_ServidorAssinantes.GerarResultSet("select * from Sincronismo_Assinante_PacotesRecebidos " & IIf(Len(Trim(cChaveAssinante)) > 0, " where ChaveAssinante='" & cChaveAssinante & "'", "") & " order by Recebido ")
 
If Len(Trim(dDao_ServidorAssinantes.MensagemErro)) > 0 Then MsgBox dDao_ServidorAssinantes.MensagemErro, vbExclamation

Exit Function
skdjsk:
MsgBox "Assinante_ListaPacotes - " & Err.Description, vbExclamation
End Function

