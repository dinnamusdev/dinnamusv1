Attribute VB_Name = "Assinante_VB"
Private rstAssinantes_PacotesEnviados As ADODB.Recordset
Private rstAssinantes As ADODB.Recordset

Public Function Assinantes_PacotesEnviados(nCodigoAssiante As Integer) As ADODB.Recordset
On Error GoTo skdjskdjks


Set rstAssinantes_PacotesEnviados = dDao_Editor.GerarResultSet("select Transacao_Inicial,Transacao_Final,Enviado from Sincronismo_Assinante_PacotesEnviados where CodigoAssinante=" & nCodigoAssiante)

Set Assinantes_PacotesEnviados = rstAssinantes_PacotesEnviados

Exit Function
skdjskdjks:
MsgBox Err.Description
End Function

Public Function Assinantes() As ADODB.Recordset
On Error GoTo kjdksj

Set rstAssinantes = dDao_Editor.GerarResultSet("SELECT     Sincronismo_Assinante.chaveAssinante ,Sincronismo_Assinante.id, Sincronismo_Assinante.Nome,case when ISNULL(Sincronismo_Assinante.tipo,0) = 0 then 'ONLINE' ELSE 'OFFLINE' END TIPO, Sincronismo_Assinante.UltimaTransacaoEnviada," & _
                      " Sincronismo_Assinante.UltimaTransacaoConfirmada, Sincronismo_Assinante_Conf_Online.servidor, Sincronismo_Assinante_Conf_Online.usuario, " & _
                      " Sincronismo_Assinante_Conf_Online.senha , Sincronismo_Assinante_Conf_Online.banco " & _
                      " FROM Sincronismo_Assinante LEFT OUTER JOIN " & _
                      " Sincronismo_Assinante_Conf_Online ON Sincronismo_Assinante.id = Sincronismo_Assinante_Conf_Online.CodigoAssinante")



If Len(Trim(dDao_Editor.MensagemErro)) > 0 Then
   MensagemAoUsuario dDao_Editor.MensagemErro, "Erro"
   Set Assinantes = Nothing
Else
   Set Assinantes = rstAssinantes
   
End If

Exit Function
kjdksj:
MensagemAoUsuario Err.Description, "Erro"
End Function

Public Function Assinante_AdicionarConexaoAssinante(nIdAssinante As Integer, sServidorSQLAdicionar As ServidorSQL) As Boolean
On Error GoTo kdjsjkj

If Len(Trim(sServidorSQLAdicionar.Host)) > 0 Then
   If Not clDAO_Assinantes.Add(CStr(nIdAssinante)).InicializaConexao(sServidorSQLAdicionar) Then
      MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Error"
      Exit Function
   Else
      Assinante_AdicionarConexaoAssinante = True
   End If
End If
Exit Function
kdjsjkj:
MsgBox Err.Description
End Function
Public Function Assinante_MontarConexoesAssinantes() As Boolean
On Error GoTo ksdjskdj
Dim sServidorSQL As New DAO_DinnamuS.ServidorSQL


With rstAssinantes
     If .RecordCount > 0 Then
        .MoveFirst
        Dim nStatus As Integer
        While Not .EOF
                   
                   sServidorSQL.Host = IIf(IsNull(!SERVIDOR), "", !SERVIDOR)
                   sServidorSQL.Usuario = IIf(IsNull(!Usuario), "", !Usuario)
                   sServidorSQL.Senha = IIf(IsNull(!Senha), "", !Senha)
                   sServidorSQL.Banco = IIf(IsNull(!Banco), "", !Banco)
                      
                   If Assinante_AdicionarConexaoAssinante(!Id, sServidorSQL) Then
                      nStatus = 0 ' servidor online
                   Else
                      nStatus = 1 ' precisa explicar??????
                   End If
                   If Not Assinante_AlterarStatusConexaoAssinante(!Id, nStatus) Then Exit Function
                   
                   
                  .MoveNext
        Wend
     End If
End With


Assinante_MontarConexoesAssinantes = True


Exit Function
ksdjskdj:
MensagemAoUsuario Err.Description, "Erro"

End Function

Function Assinante_AlterarStatusConexaoAssinante(nIdAssinante As Integer, nStatus As Integer) As Boolean
On Error GoTo skdjskj

If Not dDao_Editor.ExecutarSQL("update Sincronismo_Assinante set Tipo =" & nStatus & " where id=" & nIdAssinante) Then
   MensagemAoUsuario dDao_Editor.MensagemErro
   Exit Function
End If

Assinante_AlterarStatusConexaoAssinante = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Assinante_UltimaTransacaoSincronizada(nIdEditor As Integer, nIdAssinante As Integer) As Long
On Error GoTo sdkjsk


Assinante_UltimaTransacaoSincronizada = dDao_Editor.GerarResultSet("select isnull(max(UltimaTransacaoEnviada),0) UltimaTransacaoEnviada from Sincronismo_Assinante where id=" & nIdAssinante)!UltimaTransacaoEnviada

If Len(Trim(dDao_Editor.MensagemErro)) > 0 Then
   MensagemAoUsuario dDao_Editor.MensagemErro, "Erro"
End If

Exit Function
sdkjsk:
Assinante_UltimaTransacaoSincronizada = -1
MensagemAoUsuario Err.Description, "Erro"
End Function
Function Assinante_UltimaTransacaoConfirmada(nIdEditor As Integer, nIdAssinante As Integer) As Long
On Error GoTo sdkjsk


Assinante_UltimaTransacaoConfirmada = CDbl(dDao_Editor.GerarResultSet("select isnull(max(UltimaTransacaoConfirmada),0) UltimaTransacaoConfirmada from Sincronismo_Assinante where id=" & nIdAssinante)!UltimaTransacaoConfirmada)

If Len(Trim(dDao_Editor.MensagemErro)) > 0 Then
   MensagemAoUsuario dDao_Editor.MensagemErro, "Erro"
End If


Exit Function
sdkjsk:
Assinante_UltimaTransacaoConfirmada = -1
MensagemAoUsuario Err.Description, "Erro"
End Function
Function Assinante_GravarPacoteEnviado(nIdAssinante As Integer, dData As Date, cHora As String, nPrimeiraTransacao As Long, nUltimaTRansacao As Long) As Boolean
On Error GoTo sdkjsdk


Assinante_GravarPacoteEnviado = dDao_Editor.ExecutarSQL("INSERT INTO Sincronismo_Assinante_PacotesEnviados " & _
                       "(CodigoAssinante, Transacao_Inicial, Transacao_Final, Enviado) " & _
                        "VALUES     (" & nIdAssinante & "," & nPrimeiraTransacao & "," & nUltimaTRansacao & ",'" & Format(dData, "mm/dd/yy") & " " & cHora & "')")

Assinante_GravarPacoteEnviado = True

Exit Function
sdkjsdk:
MsgBox Err.Description
End Function
Function Assinante_TransacoesParaSincronizar(nTransacaoInicial As Long, nTransacaoFinal As Long) As ADODB.Recordset

On Error GoTo kfjdkj

Set Assinante_TransacoesParaSincronizar = dDao_Editor.GerarResultSet("select s_tr.IdentificadorDeProcesso , s_tab.nometabela, s_tr.ComandoSQL from Sincronismo_TransacoesRealizadas s_tr inner join Sincronismo_Tabelas  s_tab on s_tab.Codigo=s_tr.CodigoTabela   where s_tr.IdentificadorDeProcesso>=" & nTransacaoInicial & " and s_tr.IdentificadorDeProcesso <=" & nTransacaoFinal & " ORDER BY s_tr.IdentificadorDeProcesso ")

Exit Function
kfjdkj:
MsgBox Err.Description
End Function
Function Assinante_Sincronizar(nIdAssinante As Integer, nTransacaoInicial As Long, nTransacaoFinal As Long) As Boolean
On Error GoTo skdfjkj
Dim bRetornoExecucaoSQL As Boolean
Dim bInclusao As Boolean
Dim rstTransacoesASincronizar As ADODB.Recordset

Set rstTransacoesASincronizar = Assinante_TransacoesParaSincronizar(nTransacaoInicial, nTransacaoFinal)

MensagemAoUsuario dDao_Editor.MensagemErro, "Error"

With rstTransacoesASincronizar
     If .RecordCount > 0 Then
        .MoveFirst
        bRetornoExecucaoSQL = clDAO_Assinantes(CStr(nIdAssinante)).IniciarTransacao
        
        MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
        If Not bRetornoExecucaoSQL Then Exit Function
        While Not .EOF
                                                    
                  If UCase(Trim(Left(!comandoSQL, 6))) = "INSERT" Then
                     If clDAO_Assinantes(CStr(nIdAssinante)).GerarResultSet("select isnull(IDENT_INCR('" & !nometabela & "'),-1) Identidade ")!Identidade >= 0 Then
                       bInclusao = True
                     End If
                     MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
                  End If
                  If bInclusao Then
                    clDAO_Assinantes(CStr(nIdAssinante)).ExecutarSQL ("set identity_insert " & !nometabela & " on ")
                    MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
                  End If
                  
                  bRetornoExecucaoSQL = clDAO_Assinantes(CStr(nIdAssinante)).ExecutarSQL(!comandoSQL)
                  MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
                  If bInclusao Then
                    clDAO_Assinantes(CStr(nIdAssinante)).ExecutarSQL ("set identity_insert " & !nometabela & " off ")
                    MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
                  End If
                  
                  If Not bRetornoExecucaoSQL Then .MoveLast
                  
                  bInclusao = False
                  
                  .MoveNext
        Wend
        If bRetornoExecucaoSQL Then
           bRetornoExecucaoSQL = Assinante_AtualizarUltimaTransacaoEnviada(nIdAssinante, nTransacaoFinal) 'dDao_Editor.ExecutarSQL("update Sincronismo_Assinante set UltimaTransacaoEnviada=" & nTransacaoFinal & " where id=" & nIdAssinante)
           MensagemAoUsuario dDao_Editor.MensagemErro, "Erro"
        End If
        
        If bRetornoExecucaoSQL Then
           bRetornoExecucaoSQL = Assinante_AtualizarUltimaTransacaoConfirmada(nIdAssinante, nTransacaoFinal) 'dDao_Editor.ExecutarSQL("update Sincronismo_Assinante set UltimaTransacaoEnviada=" & nTransacaoFinal & " where id=" & nIdAssinante)
           MensagemAoUsuario dDao_Editor.MensagemErro, "Erro"
        End If
                
        If clDAO_Assinantes(CStr(nIdAssinante)).ErrosTransacao = 0 And bRetornoExecucaoSQL Then
           clDAO_Assinantes(CStr(nIdAssinante)).ConfirmarTransacao
        Else
           clDAO_Assinantes(CStr(nIdAssinante)).DesfazerTransacao
           Exit Function
        End If
        MensagemAoUsuario clDAO_Assinantes(CStr(nIdAssinante)).MensagemErro, "Erro"
     End If
End With



Assinante_Sincronizar = True

Exit Function
skdfjkj:
MensagemAoUsuario Err.Description, "Erro"


End Function
Function Assinantes_VerificarConexoesAssinantes() As Boolean
On Error GoTo dsjkdsj

Dim i As Integer
Dim nStatus As Integer
With clDAO_Assinantes
     For i = 1 To clDAO_Assinantes.Count
          
          
        MensagemAoUsuario "Verificação padrão de conexão ao assinante " & Assinantes_ObterDadosAssinante(clDAO_Assinantes.Key(i))!Nome & " Iniciada...Aguarde"
         nStatus = IIf(clDAO_Assinantes(i).VerificarConexao(), 0, 1)
         If nStatus = 1 Then
            MensagemAoUsuario clDAO_Assinantes(i).MensagemErro
         Else
            MensagemAoUsuario "Conexão ao assinante ativa e operante"
         End If
         If Not Assinante_AlterarStatusConexaoAssinante(clDAO_Assinantes.Key(i), nStatus) Then Exit Function
     Next
End With

Assinantes_VerificarConexoesAssinantes = True

Exit Function
dsjkdsj:
MsgBox Err.Description
Resume Next
End Function
Function Assinantes_ObterDadosAssinante(nCodigoAssinante As Integer) As ADODB.Recordset
On Error GoTo sdjskjdk

Assinantes().Find ("id=" & nCodigoAssinante)

Set Assinantes_ObterDadosAssinante = rstAssinantes

Exit Function
sdjskjdk:
MsgBox Err.Description
End Function
Function Assinantes_VerificarSincronismo(nIdEditor As Integer) As Boolean
On Error GoTo ksdjskj
Dim nIdUltimaTransacaoAssinante As Long
Dim nIdUltimaTransacaoRepositorio As Long

With Assinantes
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
               If UCase(!tipo) = "ONLINE" Then
                  nIdUltimaTransacaoAssinante = Assinante_UltimaTransacaoSincronizada(nIdEditor, !Id)
                  nIdUltimaTransacaoRepositorio = Repositorio_UltimaTransacao()
                  If nIdUltimaTransacaoAssinante <> nIdUltimaTransacaoRepositorio Then
                     If Not Assinante_Sincronizar(!Id, nIdUltimaTransacaoAssinante + 1, nIdUltimaTransacaoRepositorio) Then
                        Exit Function
                     End If
                        
                  End If
               End If
        
              .MoveNext
        Wend
     End If
End With

If nIdUltimaTransacaoAssinante <> nIdUltimaTransacaoRepositorio Then

   Assinantes_VerificarSincronismo = True
   
End If
Exit Function
ksdjskj:
MensagemAoUsuario Err.Description, "Erro"
End Function


Function Assinante_PrepararPacote(nIdEditor As Integer, nIdAssinante As Integer, cNomeAssinante As String, cChaveAssinante As String, cLocalGravacao As String, Optional nTransacaoInicial_Assinante As Long, Optional nTransacaoFinal_Assinante As Long) As Boolean

On Error GoTo skdjsjk

Dim nIdUltimaTransacaoAssinante As Long
Dim nIdUltimaTransacaoRepositorio As Long
Dim rstTransacoesParaOAssinante As ADODB.Recordset
nIdUltimaTransacaoAssinante = Assinante_UltimaTransacaoConfirmada(nIdEditor, nIdAssinante)
If nIdUltimaTransacaoAssinante < 0 Then Exit Function


If nTransacaoInicial_Assinante > 0 Then
   nIdUltimaTransacaoAssinante = nTransacaoInicial_Assinante
   nIdUltimaTransacaoRepositorio = nTransacaoFinal_Assinante
Else
   nIdUltimaTransacaoRepositorio = Repositorio_UltimaTransacao()
End If

If nTransacaoInicial_Assinante = 0 Then
   If nIdUltimaTransacaoRepositorio = nIdUltimaTransacaoAssinante Then
      MensagemAoUsuario "Não existem transações para serem copiadas para o assinante", "Alerta"
      Exit Function
   End If
   nIdUltimaTransacaoAssinante = nIdUltimaTransacaoAssinante + 1
End If

If nIdUltimaTransacaoAssinante <> nIdUltimaTransacaoRepositorio Then
   Set rstTransacoesParaOAssinante = Assinante_TransacoesParaSincronizar(nIdUltimaTransacaoAssinante, nIdUltimaTransacaoRepositorio)
   Dim cNomeArquivoDados As String
   Dim cNomeArquivoInfo As String
   Dim cNomeArquivoCRC As String
   Dim cNomeArquivoZIP As String
   Dim clArquivos As New Collection
   
   cNomeArquivoDados = "TRDINNAMUS_" & Trim(Str(nIdUltimaTransacaoAssinante)) & "_" & Trim(Str(nIdUltimaTransacaoRepositorio)) & ".DT"
   cNomeArquivoInfo = Replace(cNomeArquivoDados, ".DT", ".DTH")
   cNomeArquivoCRC = Replace(cNomeArquivoDados, ".DT", ".CRC")
   
   MensagemAoUsuario "Gravando arquivo de Transações", "Alerta"
      
   If nTransacaoInicial_Assinante = 0 Then
   
      If Not Assinante_AtualizarUltimaTransacaoEnviada(nIdAssinante, nIdUltimaTransacaoRepositorio) Then Exit Function
   
      If Not Assinante_AtualizarUltimaTransacaoConfirmada(nIdAssinante, nIdUltimaTransacaoRepositorio, cChaveAssinante) Then Exit Function
   
      If Not Assinante_GravarPacoteEnviado(nIdAssinante, date, Time, nIdUltimaTransacaoAssinante, nIdUltimaTransacaoRepositorio) Then Exit Function
   End If
   
   If Not Assinante_GravarArquivoAssinante(rstTransacoesParaOAssinante, cNomeArquivoDados) Then Exit Function
   
   MensagemAoUsuario "Gravando arquivo de Header de Transações", "Alerta"
   
   If Not Asssinante_GravarArquivoHeader(nIdAssinante, cNomeAssinante, cChaveAssinante, cNomeArquivoInfo, nIdUltimaTransacaoAssinante, nIdUltimaTransacaoRepositorio, date, Format(Time, "HHMMSS")) Then Exit Function
      
   MensagemAoUsuario "Gravando arquivo validador", "Alerta"
      
   If Not Asssinante_GravarCRCArquivo(cNomeArquivoDados, cNomeArquivoInfo, cNomeArquivoCRC) Then Exit Function
   
   clArquivos.Add cNomeArquivoInfo
   clArquivos.Add cNomeArquivoDados
   clArquivos.Add cNomeArquivoCRC
   cNomeArquivoZIP = cLocalGravacao & "\" & Replace(cNomeArquivoDados, ".DT", ".DTZ")
   
   If Trim(Dir(cNomeArquivoZIP)) <> "" Then
       If Not Exclusao_Fisica_Arquivo(cNomeArquivoZIP) Then
          MensagemAoUsuario "Não foi possível excluir o arquivo " & cNomeArquivoZIP
       End If
   End If
             
   MensagemAoUsuario "Compactando arquivos....", "Alerta"
      
   If Not ZipArquivo(clArquivos, cNomeArquivoZIP) Then Exit Function
   
         
   For i = 1 To clArquivos.Count
       If Not Exclusao_Fisica_Arquivo(CurDir & "\" & clArquivos(i)) Then
          MensagemAoUsuario "Não foi possível excluir o arquivo " & clArquivos(i)
        End If
   Next
   MensagemAoUsuario "Pacote de transação gerado com sucesso!!!", "Alerta"
Else
   MensagemAoUsuario "Não existem transações disponíveis para o assinante!!!", "Alerta"
   Exit Function
End If


Assinante_PrepararPacote = True

Exit Function
skdjsjk:
MsgBox Err.Description
Resume Next
End Function


Private Function Assinante_GravarArquivoAssinante(rstTransacoesAssinante As ADODB.Recordset, cNomeArquivo As String) As Boolean
On Error GoTo dkfjdkj

 
Dim cConteudoDoArquivo As String

cConteudoDoArquivo = Recordset_Para_XML_Via_DOM(rstTransacoesAssinante)



If GravarArquivo_stream(cNomeArquivo, cConteudoDoArquivo) Then
   Assinante_GravarArquivoAssinante = True
Else
   Assinante_GravarArquivoAssinante = False
End If
 


Exit Function
dkfjdkj:
MsgBox Err.Description
End Function

Private Function Asssinante_GravarCRCArquivo(cNomeArquivoDados As String, cNomeArquivoInfo As String, cNomeArquivoCRC As String) As Boolean
On Error GoTo kfjdkfjk
Dim cConteudoDoArquivo As String
Dim nHandle As Integer

cConteudoDoArquivo = cNomeArquivoInfo & "=" & GetFileMD5HashCode(cNomeArquivoInfo) & vbCrLf

cConteudoDoArquivo = cConteudoDoArquivo & cNomeArquivoDados & "=" & GetFileMD5HashCode(cNomeArquivoDados)
 
nHandle = CriarArquivo(cNomeArquivoCRC)

If GravaLinhaNoArquivo(nHandle, cConteudoDoArquivo) <> 0 Then
   Asssinante_GravarCRCArquivo = True
End If

Close #nHandle

Exit Function
kfjdkfjk:
MsgBox Err.Description
End Function
Private Function Asssinante_GravarArquivoHeader(nIdAssinante As Integer, cNomeAssinante As String, cChaveAssinante As String, cNomeArquivoInfo As String, nTransacaoInicial As Long, nTransacaoFinal As Long, dData As Date, cHora As String) As Boolean
On Error GoTo kfjdkfjk
Dim cConteudoDoArquivo As String
Dim nHandle As Integer

cConteudoDoArquivo = Format(dData, "DDMMYYYY") & "|" & cHora & "|" & Base64Encode(Trim(Str(nIdAssinante)) & "|" & cNomeAssinante & "|" & cChaveAssinante & "|" & Trim(Str(nTransacaoInicial)) & "|" & Trim(Str(nTransacaoFinal)) & "|TRANSACAO" & "|")

nHandle = CriarArquivo(cNomeArquivoInfo)

If GravaLinhaNoArquivo(nHandle, cConteudoDoArquivo) <> 0 Then
   Asssinante_GravarArquivoHeader = True
End If

Close #nHandle

Exit Function
kfjdkfjk:
MsgBox Err.Description
End Function

Function Assinante_AtualizarUltimaTransacaoEnviada(nIdAssinante As Integer, nTransacaoFinal As Long) As Boolean
On Error GoTo kfjdfkj

Assinante_AtualizarUltimaTransacaoEnviada = dDao_Editor.ExecutarSQL("update Sincronismo_Assinante set UltimaTransacaoEnviada=" & nTransacaoFinal & " where id=" & nIdAssinante)

Exit Function
kfjdfkj:
MsgBox Err.Description
End Function
Function Assinante_AtualizarUltimaTransacaoConfirmada(nIdAssinante As Integer, nTransacaoFinal As Long, Optional cChaveAssinante As String) As Boolean
On Error GoTo kfjdfkj

Assinante_AtualizarUltimaTransacaoConfirmada = dDao_Editor.ExecutarSQL("update Sincronismo_Assinante set UltimaTransacaoConfirmada=" & nTransacaoFinal & IIf(Len(Trim(cChaveAssinante)) > 0, " where ChaveAssinante='" & cChaveAssinante & "'", ""))

Exit Function
kfjdfkj:
MsgBox Err.Description
End Function


Public Function Assinante_IncluirAssinante(cNomeAssinante As String, nTipo As Integer, Optional sServidorSQL As ServidorSQL, Optional cLocalGravacao As String, Optional sServidorSQLProducao As ServidorSQL, Optional cPastaBase As String, Optional ByRef nCodigoAssinanteRetorno As Integer) As Boolean
On Error GoTo dkfjdkj

'If nTipo = 0 Then
'If Not Assinante_IncluirAssinante_ValidarServidor(sServidorSQL) Then Exit Function

dDao_Editor.IniciarTransacao

If Assinante_IncluirAssinante_Acao(cNomeAssinante, nTipo, cLocalGravacao, sServidorSQL, sServidorSQL_BaseProducao, Repositorio_UltimaTransacao(), cPastaBase, nCodigoAssinanteRetorno) Then
   dDao_Editor.ConfirmarTransacao
   Assinante_IncluirAssinante = True
Else
   dDao_Editor.DesfazerTransacao
End If

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function
Private Function Assinante_IncluirAssinante_Acao(cNomeAssinante As String, nTipo As Integer, Optional cLocalGravacao As String, Optional sServidorSQL As ServidorSQL, Optional sServidorSQLProducao As ServidorSQL, Optional nUltimaTransacaoRepositorio As Long, Optional cPastaBase As String, Optional ByRef nCodigoAssinanteRetorno As Integer) As Boolean
On Error GoTo dkfjdkj
Dim nCodigoAssinante As Integer

If Not Assinante_VerificarTriggerNoBancoDeProducao(sServidorSQL_BaseProducao) Then Exit Function

nCodigoAssinante = Assinante_IncluirAssinante_IncluirRegistro(cNomeAssinante, nTipo, sServidorSQL, nUltimaTransacaoRepositorio)

If nCodigoAssinante = 0 Then Exit Function

If Not Assinante_PreparaBaseInicialAssinanteOffline(cLocalGravacao, nCodigoAssinante, sServidorSQLProducao, cNomeAssinante) Then Exit Function

nCodigoAssinanteRetorno = nCodigoAssinante

Assinante_IncluirAssinante_Acao = True

Exit Function
dkfjdkj:
MsgBox Err.Description
Resume Next
End Function
Private Function Assinante_ObterChaveIdAssinante(nCodigoAssinante As Integer) As String
On Error GoTo ksjdskjk


Assinante_ObterChaveIdAssinante = dDao_Editor.GerarResultSet("select ChaveAssinante from Sincronismo_Assinante where ID=" & nCodigoAssinante)!ChaveAssinante
MensagemAoUsuario dDao_Editor.MensagemErro
Exit Function
ksjdskjk:
MsgBox Err.Description
End Function
Private Function Assinante_PreparaBaseAssinanteOnline(sServidorSQLProducaoBackup As ServidorSQL, sServidorSQLAssinanteOnline As ServidorSQL, cPastaBase As String) As Boolean
On Error GoTo ashdjashj

MensagemAoUsuario "Iniciando geração do espelho da base de produção...Aguarde"
   
If Assinante_BackupBaseProducao(sServidorSQLProducaoBackup) Then
   MensagemAoUsuario "Base espelhada gerada com sucesso."
           
Else
   MensagemAoUsuario "Falha na geração espelho da base de produção."
   Exit Function
End If

Dim cNomeArquivoDados As String, cNomeArquivoLog As String, cLocalBackup As String

With sServidorSQLAssinanteOnline
     cLocalBackup = Assinante_BackupBaseProducao_LocalGravacaoBackup()
     cNomeArquivoDados = cPastaBase & "\" & Replace(.Banco, " ", "") & ".mdf"
     cNomeArquivoLog = cPastaBase & "\" & Replace(.Banco, " ", "") & ".ldf"
     MensagemAoUsuario "Criando da base do assinante online...Aguarde"
     If RestauraBackup(cLocalBackup, .Banco, .Host, .Usuario, .Senha, cNomeArquivoDados, cNomeArquivoLog) Then
        MensagemAoUsuario "Base online criada com sucesso "
     Else
        MensagemAoUsuario "Não foi possível criar a base online"
        Exit Function
     End If
     Dim dDaoTemp As New DAO_DinnamuS.DAO_Generico
     
     If Not dDaoTemp.InicializaConexao(sServidorSQLAssinanteOnline) Then Exit Function
     
     If Not RedefineDefinirLogin(.Banco, .Usuario, dDaoTemp) Then Exit Function
     
     Set dDaoTemp = Nothing
     
End With

Assinante_PreparaBaseAssinanteOnline = True

Exit Function
ashdjashj:
MsgBox Err.Description

End Function
Private Function Assinante_IncluirAssinante_IncluirRegistro(cNomeAssinante As String, nTipo As Integer, Optional sServidorSQL As ServidorSQL, Optional nUltimaTransacaoRepositorio As Long) As Integer
On Error GoTo dkfjdkj
Dim nIdentidade As Integer

If dDao_Editor.GerarResultSet("select 1 from Sincronismo_Assinante where nome='" & cNomeAssinante & "'").RecordCount > 0 Then
   MensagemAoUsuario "O nome informado já esta sendo utilizado por outro assinante"
   Exit Function
End If

If dDao_Editor.ExecutarSQL("insert into Sincronismo_Assinante(Nome,Tipo,UltimaTransacaoEnviada,UltimaTransacaoConfirmada) values ('" & cNomeAssinante & "'," & nTipo & "," & nUltimaTransacaoRepositorio & "," & nUltimaTransacaoRepositorio & ")") Then
   nIdentidade = dDao_Editor.GerarResultSet("select isnull(IDENT_CURRENT('Sincronismo_Assinante'),0) Id")!Id
   If nTipo = 0 Then
      If nIdentidade = 0 Then Exit Function
      With sServidorSQL
         If dDao_Editor.GerarResultSet("select 1 from Sincronismo_Assinante_Conf_Online where banco='" & sServidorSQL.Banco & "'").RecordCount > 0 Then
            MensagemAoUsuario "O nome do banco informado já esta sendo utilizado por outro assinante"
            Exit Function
          End If

          If Not dDao_Editor.ExecutarSQL("insert into Sincronismo_Assinante_Conf_Online(CodigoAssinante,Servidor,Usuario,Senha,Banco) values " & _
          "(" & nIdentidade & ",'" & .Host & "','" & .Usuario & "','" & .Senha & "','" & .Banco & "')") Then Exit Function
      End With
   End If
   Assinante_IncluirAssinante_IncluirRegistro = nIdentidade
Else
    MsgBox dDao_Editor.MensagemErro, vbInformation
End If


Exit Function
dkfjdkj:
MsgBox Err.Description
Resume Next
End Function

Private Function Assinante_IncluirAssinante_ValidarServidor(sServidorSQL As ServidorSQL) As Boolean
On Error GoTo dkfjdkj

Dim dDaoTeste As New DAO_DinnamuS.DAO_Generico
If Not dDaoTeste.InicializaConexao(sServidorSQL) Then
   MsgBox "Não foi possível validar o servidor. Verifique os parametros informados" & String(2, vbCrLf) & dDaoTeste.MensagemErro, vbExclamation
Else
   Assinante_IncluirAssinante_ValidarServidor = True
End If

Set dDaoTeste = Nothing

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function

Public Function Assinante_PreparaBaseInicialAssinanteOffline(cLocalDestino As String, nIdAssinante As Integer, sServidorSQLProducao As ServidorSQL, cNomeAssinante As String) As Boolean
On Error GoTo skdjskj
Dim clArquivo As New Collection
Dim cNomeArquivoHeader  As String, cNomeArquivoCRC  As String, cNomeArquivoZIP  As String, cLocalBackup As String
Dim cNomeArquivoBackup As String, cChaveAssinante As String



cNomeArquivoHeader = "TRDINNAMUS_INICIAL_" & Trim(CStr(nIdAssinante)) & ".DTH"
cNomeArquivoCRC = Replace(cNomeArquivoHeader, ".DTH", ".CRC")
cNomeArquivoZIP = Replace(cNomeArquivoHeader, ".DTH", ".DTZ")

MensagemAoUsuario "Obtendo o local de gravação dos dados"

cLocalBackup = Assinante_BackupBaseProducao_LocalGravacaoBackup()
MensagemAoUsuario "Device backup :" & cLocalBackup
If Len(Trim(cLocalBackup)) = 0 Then
   MensagemAoUsuario "Não foi identificado o dispositivo de backup"
   Exit Function
Else
    If Len(Trim(Dir(cLocalBackup))) > 0 Then
       If Not Exclusao_Fisica_Arquivo(cLocalBackup) Then
          MensagemAoUsuario "Não foi possível excluir o arquivo de backup antigo"
        End If
    End If
End If
MensagemAoUsuario "Iniciando backup da base de produção"

If Not Assinante_BackupBaseProducao(sServidorSQLProducao) Then Exit Function

MensagemAoUsuario "Backup da base de produção realizado com sucesso"

cNomeArquivoBackup = Dir(cLocalBackup)

FileCopy cLocalBackup, CurDir & "\" & Dir(cLocalBackup)

If Not Exclusao_Fisica_Arquivo(cLocalBackup) Then
   MensagemAoUsuario "Não foi possível excluir o arquivo de backup antigo"
End If

cChaveAssinante = Assinante_ObterChaveIdAssinante(nIdAssinante)

If Len(Trim(cChaveAssinante)) = 0 Then Exit Function

If Not Assinante_HeaderSincronismoInicial(nIdAssinante, cNomeAssinante, cNomeArquivoHeader, cChaveAssinante) Then Exit Function

clArquivo.Add cNomeArquivoBackup

clArquivo.Add cNomeArquivoHeader

MensagemAoUsuario "Gerando Arquivo de Validação"

If Assinante_CRC_Arquivos(clArquivo, cNomeArquivoCRC) Then
   MensagemAoUsuario "Arquivo de Validação gerado com sucesso"
Else
   MensagemAoUsuario "Não foi possível gerar Arquivo de Validação"
   Exit Function
End If

clArquivo.Add cNomeArquivoCRC
MensagemAoUsuario "Compactando Pacote...Aguarde"

If Not ZipArquivo(clArquivo, cLocalDestino & "\" & cNomeArquivoZIP) Then Exit Function

For i = 1 To clArquivo.Count
    If Not Exclusao_Fisica_Arquivo(Replace(CurDir & "\" & clArquivo(i), "\\", "\")) Then
       MensagemAoUsuario "Não foi possível excluir o arquivo " & clArquivo(i)
    End If
Next


MensagemAoUsuario "Compactação realizada com sucesso."

Assinante_PreparaBaseInicialAssinanteOffline = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Function Assinante_BackupBaseProducao(sServidorSQLProducao As ServidorSQL) As Boolean
On Error GoTo skdfjskjdsk
With sServidorSQLProducao
        
     If Not ExecutaBackup(.Host, "Backup_DinnamuS", .Banco, .Usuario, .Senha) Then Exit Function
     
End With

Assinante_BackupBaseProducao = True

Exit Function
skdfjskjdsk:
MsgBox Err.Description

End Function


Private Function Assinante_BackupBaseProducao_LocalGravacaoBackup() As String
On Error GoTo skdfjskjdsk
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDao_Editor.GerarResultSet("sp_helpdevice")
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
             If UCase(Trim(!device_name)) = UCase("BACKUP_DINNAMUS") Then
                 Assinante_BackupBaseProducao_LocalGravacaoBackup = !physical_name
                 Exit Function
              End If
              .MoveNext
       Wend
    End If
End With


Exit Function
skdfjskjdsk:
MsgBox Err.Description

End Function

Private Function Assinante_HeaderSincronismoInicial(nIdAssinante As Integer, cNomeAssinante As String, cNomeArquivo As String, cChaveAssinante As String) As Boolean
On Error GoTo skdfjskjdsk

Dim cConteudoArquivoHeader As String
Dim nTransacaoFinal As Long
Dim nHandle As Integer
Dim nRetorno As Integer

nTransacaoFinal = Repositorio_UltimaTransacao()


MensagemAoUsuario "Iniciando geração do arquivo de cabeçalho"

cConteudoArquivoHeader = Format(date, "DDMMYYYY") & "|" & Format(Time, "hhmmss") & "|" & Base64Encode(Trim(Str(nIdAssinante)) & "|" & cNomeAssinante & "|" & cChaveAssinante & "|" & Trim(Str(nTransacaoFinal)) & "|" & Trim(Str(nTransacaoFinal)) & "|INICIAL")

nHandle = CriarArquivo(cNomeArquivo)
If nHandle <> 0 Then
    nRetorno = GravaLinhaNoArquivo(nHandle, cConteudoArquivoHeader)
End If
Close #nHandle

If nRetorno = 1 Then
   MensagemAoUsuario "Arquivo de cabeçalho gerado com sucesso"
   
Else
    MensagemAoUsuario "Falha na geração do arquivo de cabeçalho"
    Exit Function
End If


Assinante_HeaderSincronismoInicial = True

Exit Function
skdfjskjdsk:
MsgBox Err.Description
Resume Next
End Function


Function Assinante_CRC_Arquivos(clArquivo As Collection, cNomeArquivoCRC As String) As Boolean
On Error GoTo kjskdjsk
Dim nHandle As Integer
Dim cConteudoArquivo As String
Dim nRetorno As Integer

For i = 1 To clArquivo.Count
    cConteudoArquivo = cConteudoArquivo & Dir(clArquivo(i)) & "=" & GetFileMD5HashCode(clArquivo(i)) & vbCrLf

Next

nHandle = CriarArquivo(cNomeArquivoCRC)

If nHandle <> 0 Then
   nRetorno = GravaLinhaNoArquivo(nHandle, cConteudoArquivo)
End If
Close #nHandle
If nRetorno <> 1 Then
    Exit Function
End If

Assinante_CRC_Arquivos = True

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function


Function Assinante_ConfirmarPacoteTransacao(cNomeArquivoTransacao As String, cUsuarioRecebeu As String) As Boolean
On Error GoTo kfjdkfj
Dim clDadosArquivoConfirmacao As Collection
Dim clDadosArquivoHeader As Collection

Dim cNomeArquivoConfirmacao As String

cNomeArquivoConfirmacao = CurDir & "\" & Replace(Dir(cNomeArquivoTransacao), ".DTZ", ".DCF")

If Not Assinante_ConfirmarPacoteTransacao_PrepararArquivo(cNomeArquivoTransacao, cNomeArquivoConfirmacao) Then Exit Function

Set clDadosArquivoHeader = Assinante_ObterConteudoArquivoHeader(cNomeArquivoTransacao)

If Assinante_ConfirmaPacoteTransacao_VerificarExistenciaDoPacote(clDadosArquivoHeader("CodigoAssinante"), clDadosArquivoHeader("ChaveAssinante"), clDadosArquivoHeader("PacoteCriptografado")) Then
   MensagemAoUsuario "O pacote selecionado já foi confirmado"
   Exit Function
End If

Set clDadosArquivoConfirmacao = Assinante_ConfirmarPacoteTransacao_ExtrairConteudoArquivoConfirmacao(cNomeArquivoConfirmacao)

If clDadosArquivoConfirmacao Is Nothing Then Exit Function

dDao_Editor.IniciarTransacao

If Assinante_ConfirmaPacoteTransacao_ArmazenarDadosDoPacoteConfirmado(clDadosArquivoHeader, clDadosArquivoConfirmacao, cUsuarioRecebeu) Then
   dDao_Editor.ConfirmarTransacao
   Assinante_ConfirmarPacoteTransacao = True
Else
   MensagemAoUsuario dDao_Editor.MensagemErro
End If

Kill Replace(cNomeArquivoTransacao, ".DTZ", ".*")


Exit Function
kfjdkfj:
MsgBox Err.Description

End Function
Function Assinante_ConfirmaPacoteTransacao_VerificarExistenciaDoPacote(nCodigoAssinante As Integer, cChaveAssinante As String, cPacote As String) As Boolean
On Error GoTo dksjkjdk


If dDao_Editor.GerarResultSet("Select count(*) QTRegistros from Sincronismo_Assinante_PACOTESCONFIRMADOS where CodigoAssinante=" & nCodigoAssinante & " and ChaveAssinante='" & cChaveAssinante & "' and Pacote='" & cPacote & "'")!QTRegistros > 0 Then _
   Assinante_ConfirmaPacoteTransacao_VerificarExistenciaDoPacote = True

Exit Function
dksjkjdk:
MsgBox Err.Description

End Function
Function Assinante_ConfirmaPacoteTransacao_ArmazenarDadosDoPacoteConfirmado(clDadosArquivoHeader As Collection, clDadosArquivoConfirmacao As Collection, cUsuarioConfirmou As String) As Boolean
On Error GoTo askdask

If Not Assinante_AtualizarUltimaTransacaoConfirmada(clDadosArquivoConfirmacao("CodigoAssinante"), clDadosArquivoConfirmacao("UltimaTransacaoProcessada"), clDadosArquivoConfirmacao("ChaveAssinante")) Then Exit Function

If Not Assinante_ConfirmaPacoteTransacao_GravarPacoteConfirmado(clDadosArquivoHeader, clDadosArquivoConfirmacao, cUsuarioConfirmou) Then Exit Function

Assinante_ConfirmaPacoteTransacao_ArmazenarDadosDoPacoteConfirmado = True

Exit Function
askdask:
MsgBox Err.Description
End Function
Function Assinante_ConfirmaPacoteTransacao_GravarPacoteConfirmado(clDadosArquivoHeader As Collection, clDadosArquivoConfirmacao As Collection, cUsuarioConfirmou As String) As Boolean
On Error GoTo askdask

Dim cStringSQL As String

cStringSQL = " INSERT INTO Sincronismo_Assinante_PacotesConfirmados " & _
             " (CodigoAssinante, ChaveAssinante, Pacote, Enviado, Recebido, Confirmado, UsuarioRecebedor,UsuarioConfirmador) " & _
             "  VALUES     (" & clDadosArquivoConfirmacao("CodigoAssinante") & ",'" & clDadosArquivoConfirmacao("ChaveAssinante") & _
             "','" & clDadosArquivoHeader("PacoteCriptografado") & "','" & Format(clDadosArquivoHeader("Data"), "mm/dd/yyyy") & " " & clDadosArquivoHeader("Hora") & _
             "','" & Format(clDadosArquivoConfirmacao("Data"), "mm/dd/yyyy") & " " & clDadosArquivoConfirmacao("Hora") & _
             "','" & Format(date, "mm/dd/yyyy") & " " & Time & "','" & clDadosArquivoConfirmacao("NomeUsuarioRecebeu") & "','" & cUsuarioConfirmou & "')"

If Not dDao_Editor.ExecutarSQL(cStringSQL) Then
   MensagemAoUsuario dDao_Editor.MensagemErro
   Exit Function
End If

Assinante_ConfirmaPacoteTransacao_GravarPacoteConfirmado = True


Exit Function
askdask:
MsgBox Err.Description
End Function

Function Assinante_ConfirmarPacoteTransacao_PrepararArquivo(cNomeArquivoTransacao As String, cNomeArquivoConfirmacao As String) As Boolean
On Error GoTo kfjdkfj

MensagemAoUsuario "Extraindo o arquivo de confirmação do pacote recebido..Aguarde"
If Not ExtractZipArquivo(cNomeArquivoTransacao, CurDir) Then
   MensagemAoUsuario "Não foi possível extrair os arquivo de confirmação"
   Exit Function
Else
   MensagemAoUsuario "Arquivo de confirmação extraido com sucesso."
End If


Assinante_ConfirmarPacoteTransacao_PrepararArquivo = True
Exit Function
kfjdkfj:
MsgBox Err.Description

End Function



Function Assinante_ConfirmarPacoteTransacao_ExtrairConteudoArquivoConfirmacao(cNomeArquivoConfirmacao As String) As Collection
On Error GoTo kfjdkfj
Dim vrConteudoDoArquivoConfirmacao As Variant

Dim clDadosArquivo As New Collection
Dim vrDadosEnvioPacote As Variant

MensagemAoUsuario "Obtendo o conteúdo arquivo de confirmação..Aguarde"

If Len(Trim(Dir(cNomeArquivoConfirmacao))) = 0 Then
   MensagemAoUsuario "O pacote de transação selecionado não contêm o arquivo de confirmação"
   Exit Function
End If

vrConteudoDoArquivoConfirmacao = Split(Base64Decode(LerArquivo(cNomeArquivoConfirmacao)), "<<CONFIRMACAO>>")

'Esse arquivo possui o CRC dentro dele
If IsEmpty(vrConteudoDoArquivoConfirmacao) Then
   MensagemAoUsuario "O arquivo de confirmação não passou pelo processo de validação."
   Exit Function
End If

If Trim(vrConteudoDoArquivoConfirmacao(0)) <> Trim(crc32_Validador.CalculateString(CStr(vrConteudoDoArquivoConfirmacao(1)))) Then
   Set Assinante_ConfirmarPacoteTransacao_ExtrairConteudoArquivoConfirmacao = Nothing
   MensagemAoUsuario "O arquivo de confirmação não passou pelo processo de validação."
   Exit Function
End If


vrConteudoDoArquivoConfirmacao = Split(vrConteudoDoArquivoConfirmacao(1), "|")
'vrDadosEnvioPacote = vrConteudoDoArquivoConfirmacao(6)
With clDadosArquivo

    .Add vrConteudoDoArquivoConfirmacao(0), "CodigoAssinante"
    .Add vrConteudoDoArquivoConfirmacao(1), "ChaveAssinante"
    .Add CDate(Format(vrConteudoDoArquivoConfirmacao(2), "0#/0#/####")), "Data"
    .Add Format(vrConteudoDoArquivoConfirmacao(3), "0#:0#:0#"), "Hora"
    .Add vrConteudoDoArquivoConfirmacao(4), "UltimaTransacaoProcessada"
    .Add vrConteudoDoArquivoConfirmacao(5), "NomeUsuarioRecebeu"
End With

Set Assinante_ConfirmarPacoteTransacao_ExtrairConteudoArquivoConfirmacao = clDadosArquivo

MensagemAoUsuario "Conteúdo do arquivo de transação obtido com sucesso"

Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function




Public Function Assinante_VerificarTriggerNoBancoDeProducao(sServidorProducaoTesteTrigger As ServidorSQL) As Boolean
On Error GoTo dkfjdk
Dim bRetorno As Boolean
Dim bTriggerNaoVerificadas As Boolean
Dim vrTabelaNaoIncluidas As Variant
Dim cLista As String
vrTabelaNaoIncluidas = Assinante_TabelasNaoIncluidas()
For i = 0 To UBound(vrTabelaNaoIncluidas)
    If Len(Trim(vrTabelaNaoIncluidas(i))) > 0 Then
       cLista = cLista & IIf(i > 0 And i < UBound(vrTabelaNaoIncluidas), ",", "") & "'" & vrTabelaNaoIncluidas(i) & "'"
    End If
Next

Dim dDaoTmpVerificarTrigger As New DAO_DinnamuS.DAO_Generico
With dDaoTmpVerificarTrigger
    If .InicializaConexao(sServidorProducaoTesteTrigger) Then
       Dim rstDadosTrigger As ADODB.Recordset
       Dim nTotalTabelas As Integer
       Set rstDadosTrigger = dDaoTmpVerificarTrigger.GerarResultSet("SELECT " & _
                             "case when name like 'Gatilho_Atualizacao%' then '[Atualização]' else " & _
                                "case when name like 'Gatilho_Inclusao%' then '[Inclusão]' else case when name like 'Gatilho_Exclusao%' then '[Exclusão]' else '' " & _
                                " End End end NomeGatilho, count(*) Total " & _
                            "FROM sysobjects so1 where XTYPE='TR' " & _
                            "and ( " & _
                                "name like 'Gatilho_Atualizacao%' or " & _
                                "name like 'Gatilho_Inclusao%'  or " & _
                                "name like 'Gatilho_Exclusao%' " & _
                            ") " & _
                            "group by case when name like 'Gatilho_Atualizacao%' then '[Atualização]' else " & _
                                "case when name like 'Gatilho_Inclusao%' then '[Inclusão]' else case when name like 'Gatilho_Exclusao%' then '[Exclusão]' else '' " & _
                                "End End end")
    
       nTotalTabelas = .GerarResultSet("select count(*) TotalTabelas from sysobjects where xtype='U' and not name IN (" & cLista & ")")!TotalTabelas
       With rstDadosTrigger
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                         If !total <> nTotalTabelas Then
                             MensagemAoUsuario "As operações de " & !NomeGatilho & " não estão habilitadas para serem gravadas no repositório"
                             bTriggerNaoVerificadas = True
                         End If
                         .MoveNext
               Wend
            End If
       End With
       
    End If
    .TerminaConexao
End With

Set rstDadosTrigger = Nothing

Set dDaoTmp = Nothing

bRetorno = True

Assinante_VerificarTriggerNoBancoDeProducao = IIf(bTriggerNaoVerificadas, False, bRetorno)

Exit Function
dkfjdk:
MsgBox Err.Description
Resume Next
End Function


Public Function Assinante_TabelasNaoIncluidas() As Variant
On Error GoTo dkfjdk
Dim bRetorno As Boolean

Dim clArquivo As Collection
Dim vrConteudo As Variant

Assinante_TabelasNaoIncluidas = Split(LerArquivo("Sincronismo_Tabelas_NaoIncluidas.txt"), vbCrLf)


Exit Function
dkfjdk:
MsgBox Err.Description
End Function
