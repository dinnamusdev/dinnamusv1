Attribute VB_Name = "Module1"
Private nIDSincEnvioAtual As Integer

Public clDiasSemana As New Collection
Private fBloqSpid As New FUNCOES_EXTRAS.BloquearSPID
Private dDao As New DAO_DinnamuS.Conexao

Public Function InicializarCnx() As Boolean
On Error GoTo skdjsk

InicializarCnx = dDao.AbrirConexaoUniversal(True)


Exit Function
skdjsk:
MsgBox Err.Description
End Function


Public Function getDao() As DAO_DinnamuS.Conexao
On Error GoTo sdskjdk

Set getDao = dDao


Exit Function
sdskjdk:
MsgBox Err.Description

End Function


Public Function Sincronismo_ListaAgendamento() As ADODB.Recordset
On Error GoTo fkjsdkj


Set Sincronismo_ListaAgendamento = dDao.Gerar_ResultSet_Editaval("select * from Sincronismo_Agenda", adOpenStatic, adLockOptimistic)

Exit Function
fkjsdkj:
MsgBox Err.Description

End Function


Private Function Sincronismo_ListaTabelaSincronismo(nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo fkjsdkj
Dim bMatriz As Boolean
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select isnull(codigolojamatriz,0) codigolojamatriz from lojas where codigo=" & nCodigoLoja)
With rstTmp
     If .RecordCount > 0 Then
        If .fields("codigolojamatriz").Value = 0 Then
           bMatriz = True
        End If
     End If
End With

Set Sincronismo_ListaTabelaSincronismo = dDao.GerarResultSet("select * from Sincronismo_Tabelas where " & IIf(bMatriz, "EnviarDaMatriz=1", "EnviarDaFilial=1") & "order by ordem")

Exit Function
fkjsdkj:
MsgBox Err.Description


End Function
Function Sincronismo_ProcessarSincronismo_Acao(cLocal As String, Optional dDataReenvio As Date, Optional cHora As String, Optional nCodigoLoja As Integer, Optional nIdEnvio As Long, Optional bEnvioAutomatico As Boolean, Optional bCargaTotal As Boolean) As String
On Error GoTo sdjskjdk
Dim cRetorno As String
dDao.IniciarTransaction

cRetorno = Sincronismo_ProcessarSincronismo(cLocal, dDataReenvio, cHora, nCodigoLoja, nIdEnvio, bEnvioAutomatico, bCargaTotal)

If cRetorno = "Erro" Then
   dDao.DefazerTransacao
Else
   dDao.GravarTransacao
End If

Sincronismo_ProcessarSincronismo_Acao = cRetorno
Exit Function
sdjskjdk:
MsgBox Err.Description
Sincronismo_ProcessarSincronismo_Acao = "Erro"

End Function

Function Sincronismo_ProcessarSincronismo(cLocal As String, Optional dDataReenvio As Date, Optional cHora As String, Optional nCodigoLoja As Integer, Optional nIdEnvio As Long, Optional bEnvioAutomatico As Boolean, Optional bCargaTotal As Boolean) As String
On Error GoTo sdjskjdk
Dim cNomeArquivoZip As String
Dim cNomeArquivoLista As String
Dim clArquivos As New Collection
Dim cDataUltimoSincronismo As String
Dim clRetornoDataUltimoSinc As New Collection
Dim dDataArquivo  As Date
Dim cHoraArquivo As String
If dDataReenvio <> "00:00:00" Then
   cDataUltimoSincronismo = Format(dDataReenvio, "mm/dd/yy") & " " & cHora
Else
   Set clRetornoDataUltimoSinc = Sincronismo_DataUltimoSinc()
   
   cDataUltimoSincronismo = Format(clRetornoDataUltimoSinc("data"), "mm/dd/yy") & " " & clRetornoDataUltimoSinc("Hora")
End If

Sincronismo_MensagemAoOperador_Envio "Iniciando processo de envio", True

dDataArquivo = date

cHoraArquivo = Time

cNomeArquivoZip = "SINCDINNAMUS_" & Format(dDataArquivo, "DDMMYY") & Format(cHoraArquivo, "hhmmss") & ".ZIP"
cNomeArquivoLista = Replace(cNomeArquivoZip, ".ZIP", ".LST")

Set clArquivos = GerarArquivos(cLocal, CStr(cDataUltimoSincronismo), nCodigoLoja, nIdEnvio, dDataArquivo, cHoraArquivo, bCargaTotal)


If clArquivos.Count > 0 Then

  Sincronismo_MensagemAoOperador_Envio "Compactando arquivo..."
  
  If clArquivos.Count > 0 Then
    'Arquivo Lista
    Sincronismo_MensagemAoOperador_Envio "Gerando arquivo lista"
    
    If Not Sincronismo_ArquivoLista(cNomeArquivoLista, clArquivos) Then Exit Function
    
    Sincronismo_MensagemAoOperador_Envio "Arquivo lista gerado com sucesso"
    
    clArquivos.Add cNomeArquivoLista
  
    If Not ZipArquivo(clArquivos, cNomeArquivoZip) Then
       MsgBox "Não foi possível compactar o pacote", vbExclamation
       Sincronismo_MensagemAoOperador_Envio "Falha na compactação"
       Exit Function
    Else
       If dDataReenvio = "00:00:00" Then
          'Sincronismo_RegistrarEnvio
       End If
    End If
    If nIdEnvio = 0 Then
        If Not Sincronismo_GravarPacote(Sincronismo_IdEnvioAtual, cNomeArquivoZip) Then Exit Function
    End If
    
    Sincronismo_ProcessarSincronismo = cNomeArquivoZip
    
    For i = 1 To clArquivos.Count
        Kill clArquivos(i)
    Next
    
    If Not bEnvioAutomatico Then
        FileCopy CurDir & "\" & cNomeArquivoZip, cLocal & "\" & cNomeArquivoZip
        Kill cNomeArquivoZip
    End If
    
    
  Else
     MsgBox "Não ocorreram alterações na base", vbInformation
  End If
  
    Sincronismo_MensagemAoOperador_Envio "Arquivo " & cNomeArquivoZip & " gerado com sucesso"
Else
    Sincronismo_MensagemAoOperador_Envio "Não foram encontradas mudanças na base de dados"
End If

Exit Function
sdjskjdk:
MsgBox Err.Description
Sincronismo_ProcessarSincronismo = "Erro"
End Function
Function Sincronismo_GerarArquivoRegistroTransferencia(nIdEnvio As Long, dData As Date, cHora As String) As String
On Error GoTo dkfjdkf
Dim cNomeArquivo As String
Dim cConteudo As String
cNomeArquivo = "Sincronismo_Envio" & "_" & Format(dData, "ddmmyy") & "_" & Format(cHora, "hhmmss") & ".din"
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select top 1 * from Sincronismo_Envio with (nolock) " & IIf(nIdEnvio > 0, " where id=" & nIdEnvio, "") & " order by id desc")

cConteudo = Recordset_Para_XML_Via_DOM(rstTmp)

nIDSincEnvioAtual = rstTmp.fields("id").Value

If Not GravaArquivoComConteudo(cNomeArquivo, cConteudo) Then Exit Function

Sincronismo_GerarArquivoRegistroTransferencia = cNomeArquivo
'
Exit Function
dkfjdkf:
MsgBox Err.Description
End Function
Function GerarArquivos(cLocal As String, cDataUltimoSincronismo As String, nCodigoLoja As Integer, Optional nIdEnvio As Long, Optional dData As Date, Optional cHora As String, Optional bCargaTotal As Boolean) As Collection
On Error GoTo ksdkasjk
Dim clArquivos As New Collection
Dim cConteudoArquivo As String
Dim cNomeArquivo As String
Dim rstTmp As New ADODB.Recordset

Dim cNomeTabela As String
Dim nRetorno As Integer


Set rstTmp = Sincronismo_ListaTabelaSincronismo(nCodigoLoja)
With rstTmp
     If .RecordCount > 0 Then
        While Not .EOF
                    
                    cNomeTabela = .fields("NomeTabela").Value
                    
                    Sincronismo_MensagemAoOperador_Envio "Processando Tabela " & cNomeTabela
                    
                    cNomeArquivo = Format(.fields("Ordem").Value, "0000") & "-" & cNomeTabela & "#" & .fields("ChavePrimaria").Value & "#" & Format(dData, "ddmmyy") & "#" & Format(cHora, "hhmmss") & ".din"
                    
                    nRetorno = GerarArquivoTabela(CurDir & "\" & cNomeArquivo, cNomeTabela, cDataUltimoSincronismo, bCargaTotal)
                    If nRetorno = 0 Then
                        Set GerarArquivo = New Collection
                        Exit Function
                    Else
                        If nRetorno = 1 Then
                           clArquivos.Add cNomeArquivo
                        End If
                    End If
                    Sincronismo_MensagemAoOperador_Envio "OK" & vbCrLf
                    
                   .MoveNext
        Wend
        
        If clArquivos.Count > 0 Then
            If nIdEnvio = 0 Then
                Sincronismo_RegistrarEnvio dData, cHora
            End If
            Dim cNomeArquivoRegistroTransf As String
                    
            cNomeArquivoRegistroTransf = Sincronismo_GerarArquivoRegistroTransferencia(nIdEnvio, dData, cHora)
             
            If Len(Trim(cNomeArquivoRegistroTransf)) > 0 Then
               clArquivos.Add cNomeArquivoRegistroTransf
            Else
               Set GerarArquivos = New Collection
            End If
        End If
    Else
        MsgBox "Não foram localizados os registros da tabelas a serem transmitidas. Procedimento Cancelado", vbExclamation
        Set GerarArquivo = New Collection
    End If
End With


Set GerarArquivos = clArquivos

Exit Function
ksdkasjk:
Set GerarArquivo = New Collection
MsgBox Err.Description

End Function
Function Sincronismo_ArquivoLista(cNomeArquivoLista As String, clListaArquivos As Collection) As Boolean
On Error GoTo KDJSKDJK

Dim cConteudoArquivo As String

For i = 1 To clListaArquivos.Count
    cConteudoArquivo = cConteudoArquivo & clListaArquivos(i) & vbCrLf
Next

Sincronismo_ArquivoLista = GravaArquivoComConteudo(cNomeArquivoLista, cConteudoArquivo)

Exit Function
KDJSKDJK:
MsgBox Err.Description
End Function

Function GerarArquivoTabela(cNomeArquivo As String, cNomeTabela As String, dDataUltimoSincronismo As String, Optional bCargaTotal As Boolean) As Integer
On Error GoTo ksdkasjk
'0 - error
'1 - com reg
'2 - sem reg
Dim cConteudoArquivo As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select * from " & cNomeTabela & IIf(Not bCargaTotal, " where ultimamodificacao >'" & dDataUltimoSincronismo & "'", ""))

With rstTmp
     Sincronismo_MensagemAoOperador_Envio .RecordCount & " - Registro[s]"
     If .RecordCount > 0 Then
        
        cConteudoArquivo = Recordset_Para_XML_Via_DOM(rstTmp)
        
        If Not GravaArquivoComConteudo(cNomeArquivo, cConteudoArquivo) Then
           GerarArquivoTabela = 1
           Exit Function
        End If
        
        GerarArquivoTabela = 1
        
     Else
        GerarArquivoTabela = 2
     End If
     
     
End With
Exit Function
ksdkasjk:
MsgBox Err.Description
GerarArquivoTabela = 0
End Function


Private Function Sincronismo_DataUltimoSinc() As Collection
On Error GoTo ksdkasjk
Dim clRetorno As New Collection
Dim dDataUltimoSinc As String
Dim rstTmp As New ADODB.Recordset
Dim rstTmp2 As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select top 1  data,hora  from Sincronismo_Envio order by data desc")
With rstTmp
     If .RecordCount > 0 Then
        
        clRetorno.Add .fields("Data").Value, "Data"
        clRetorno.Add .fields("Hora").Value, "Hora"
     Else
        'Set rstTmp2 = dDao.GerarResultSet("select top 1  DataRecebido,HoraRecebido  from Sincronismo_Receber order by datarecebido,horarecebido desc")
        'If rstTmp2.RecordCount > 0 Then
        '    clRetorno.Add rstTmp2.Fields("DataRecebido").Value, "Data"
        '    clRetorno.Add rstTmp2.Fields("HoraRecebido").Value, "Hora"
        'Else
            clRetorno.Add CDate("01/01/00"), "Data"
            clRetorno.Add "00:00:00", "Hora"
        'End If
        
     End If
End With

Set Sincronismo_DataUltimoSinc = clRetorno

Exit Function
ksdkasjk:
MsgBox Err.Description
End Function
Function Sincronismo_MensagemAoOperador_Receber(cMsg As String, Optional bIniciar As Boolean)

If bIniciar Then
    frmPrincipal.txtLogRec = ""
End If
DoEvents
Dim cTexto As String

cTexto = date & " " & Time & " - " & cMsg & vbCrLf

Log_GravarInfo cTexto, "Receber"

frmPrincipal.txtLogRec = frmPrincipal.txtLogRec & cTexto

End Function


Function Sincronismo_MensagemAoOperador_Envio(cMsg As String, Optional bIniciar As Boolean)
Dim cTexto As String
If bIniciar Then
    frmPrincipal.txtLog = ""
End If
DoEvents
cTexto = date & " " & Time & " - " & cMsg & vbCrLf

Log_GravarInfo cTexto, "Envio"

frmPrincipal.txtLog = frmPrincipal.txtLog & cTexto

End Function


Function Sincronismo_RegistrarEnvio(dData As Date, cHora As String) As Boolean
On Error GoTo kdjsdkjk
Dim nCodigoLojaOrigem As Integer

nCodigoLojaOrigem = Sincronismo_LojaOrigem()

Sincronismo_RegistrarEnvio = dDao.ExecutaSQL("insert into Sincronismo_Envio(Data,hora,LojaOrigem) values ('" & Format(dData, "mm/dd/yy") & "','" & cHora & "'," & nCodigoLojaOrigem & ")")


Exit Function
kdjsdkjk:
MsgBox Err.Description
End Function

Function Sincronismo_EnviosRealizados() As ADODB.Recordset
On Error GoTo kdjsdkjk

Set Sincronismo_EnviosRealizados = dDao.GerarResultSet("select * from Sincronismo_Envio order by id ")


Exit Function
kdjsdkjk:
MsgBox Err.Description
End Function

Function Sincronismo_RecebimentosRealizados(Optional bSomenteOUltimo As Boolean, Optional nLojaOrigem As Integer) As ADODB.Recordset
On Error GoTo kdjsdkjk

Set Sincronismo_RecebimentosRealizados = dDao.GerarResultSet("select " & IIf(bSomenteOUltimo, "Top 1", "") & " sr.*,lojas.nome nomeloja from Sincronismo_Receber sr inner join lojas on lojas.codigo=sr.lojaorigem " & IIf(nLojaOrigem > 0, " where sr.LojaOrigem=" & nLojaOrigem, "") & " order by sr.idEnvio desc")


Exit Function
kdjsdkjk:
MsgBox Err.Description
End Function


Function Sincronismo_LojaOrigem() As Integer
On Error GoTo sdkjskjdk
Dim rstTmp As New ADODB.Recordset
Dim clDadosFilial As New Collection
Dim nCodigoLoja As Integer


Set rstTmp = dDao.GerarResultSet("select DadosDaFilial from Sincronismo_DadosFilial")
If rstTmp.RecordCount > 0 Then
    Set clDadosFilial = Sincronismo_TratarCodigoFilial(rstTmp.fields("DadosDaFilial").Value)
    If clDadosFilial.Count > 0 Then
       nCodigoLoja = clDadosFilial("CodigoLoja")
    End If
End If

Sincronismo_LojaOrigem = nCodigoLoja

Exit Function
sdkjskjdk:
MsgBox Err.Description
End Function
Function Sincronismo_ReceberArquivo(cNomeArquivoZip As String, frmForm As Form, Optional bReceberAutomatica As Boolean, Optional nCodigoLojaAtual As Integer) As Boolean
On Error GoTo fkjdkfjk
Dim clLista As New Collection
Dim cNomeArquivoLista As String

cNomeArquivoLista = Replace(Dir(cNomeArquivoZip), ".ZIP", ".LST")

Sincronismo_MensagemAoOperador_Receber "Extraindo Arquivos..."

If ExtractZipArquivo(cNomeArquivoZip, CurDir) Then
   Sincronismo_MensagemAoOperador_Receber "Arquivos Extraidos com sucesso "
Else
   Sincronismo_MensagemAoOperador_Receber "Não foi possível extrair os Arquivos"
   Exit Function
End If



Set clLista = Sincronismo_ListaArquivos_Recebido(CurDir & "\" & Dir(cNomeArquivoLista))

If Sincronismo_Receber_VerificarArquivo(clLista) Then
   Sincronismo_MensagemAoOperador_Receber UCase("O arquivo já foi recebido anteriormente")
   If Not bReceberAutomatica Then
       MsgBox "O arquivo já foi recebido anteriormente", vbExclamation
   End If
   Copia_de_Arquivo CurDir & "\trx-recebidas\" & Dir(cNomeArquivoZip), cNomeArquivoZip, frmPrincipal.hwnd, True, True
   Kill cNomeArquivoZip
   Exit Function
End If

If clLista.Count > 0 Then
    Sincronismo_MensagemAoOperador_Receber "Processando arquivos de dados..."
    If Sincronismo_ProcessarArquivosRecebidos(clLista, frmForm, nCodigoLojaAtual) Then
       Sincronismo_MensagemAoOperador_Receber "Arquivos de dados Processados com sucesso"
       Sincronismo_ReceberArquivo = True
    Else
       Sincronismo_MensagemAoOperador_Receber "Não foi possível processar os Arquivos de dados"
    End If
End If



Exit Function
fkjdkfjk:
MsgBox Err.Description
End Function
Function Sincronismo_Receber_DadosArquivoEnvio(cNomeArquivo As String) As ADODB.Recordset
On Error GoTo sdjskdjk

Dim rstDadosEnvio As New ADODB.Recordset

Set rstDadosEnvio = XML_Para_Recordset(LerArquivo(cNomeArquivo))

Set Sincronismo_Receber_DadosArquivoEnvio = rstDadosEnvio

Exit Function
sdjskdjk:
MsgBox Err.Description

End Function

Function Sincronismo_Receber_ExtrairNomeArquivoEnvio(clLista As Collection) As String
On Error GoTo sdjskdjk
Dim rstDadosEnvio As New ADODB.Recordset
Dim cNomeArquivo As String

For i = 1 To clLista.Count
    If clLista(i) Like "Sincronismo_Envio*" Then
       cNomeArquivo = clLista(i)
    End If
Next

Sincronismo_Receber_ExtrairNomeArquivoEnvio = cNomeArquivo

Exit Function
sdjskdjk:
MsgBox Err.Description
End Function
Function Sincronismo_Receber_VerificarArquivo(clLista As Collection) As Boolean
On Error GoTo sdjskdjk
Dim rstDadosEnvio As New ADODB.Recordset
Dim cNomeArquivo As String

cNomeArquivo = Sincronismo_Receber_ExtrairNomeArquivoEnvio(clLista)
 
Set rstDadosEnvio = Sincronismo_Receber_DadosArquivoEnvio(cNomeArquivo)

If rstDadosEnvio.RecordCount > 0 Then
    If dDao.GerarResultSet("select 1 from sincronismo_receber where  LojaOrigem=" & rstDadosEnvio.fields("LojaOrigem").Value & " and  IdEnvio=" & rstDadosEnvio.fields("ID").Value).RecordCount > 0 Then
       Sincronismo_Receber_VerificarArquivo = True
    End If
End If

Exit Function
sdjskdjk:
MsgBox Err.Description

End Function
Function Sincronismo_Receber_RegistrarRecepcao(rstDadosEnvio As ADODB.Recordset) As Boolean
On Error GoTo jsdjskj

Dim cStringSQL As String

cStringSQL = "insert into sincronismo_receber(DataEnvio,HoraEnvio,DataRecebido,HoraRecebido,LojaOrigem,idEnvio) values " & _
"('" & Format(rstDadosEnvio.fields("Data").Value, "mm/dd/yyyy") & "','" & rstDadosEnvio.fields("Hora").Value & _
"'," & _
"cast(month(getdate()) as varchar(4))   + " & "'/'" & "  +    cast(day(getdate()) as varchar(4)) +" & "'/'" & "+   cast(year(getdate()) as varchar(4)) " & _
"," & "cast(datepart(hh,getdate()) as varchar(2)) + ':' + cast(datepart(mi,getdate()) as varchar(2)) + ':' + cast(datepart(ss,getdate()) as varchar(2))" & _
" ," & rstDadosEnvio.fields("LojaOrigem").Value & "," & rstDadosEnvio.fields("ID").Value & ")"

Sincronismo_Receber_RegistrarRecepcao = dDao.ExecutaSQL(cStringSQL)

Exit Function
jsdjskj:
MsgBox Err.Description
End Function

Function Sincronismo_ProcessarArquivosRecebidos(clLista As Collection, frmForm As Form, Optional nCodigoLojaAtual As Integer) As Boolean
On Error GoTo sdkjskjk
Dim bRetorno As Boolean
Dim rstUltimoPacoteRecebido As New ADODB.Recordset
Dim cNomeArquivoLista As String, cNomeArquivoEnvio As String
Dim clListaArquivosDados As New Collection
Dim rstDadosEnvio As New ADODB.Recordset
Dim nSpidAtual As Integer

cNomeArquivoEnvio = Sincronismo_Receber_ExtrairNomeArquivoEnvio(clLista)

Set rstDadosEnvio = Sincronismo_Receber_DadosArquivoEnvio(cNomeArquivoEnvio)

Set rstUltimoPacoteRecebido = Sincronismo_RecebimentosRealizados(True, rstDadosEnvio.fields("LojaOrigem").Value)

With rstUltimoPacoteRecebido
     If .RecordCount > 0 Then
        If .fields("idEnvio").Value + 1 <> rstDadosEnvio.fields("id").Value Then
            Dim cNomeLojaOrigem As String
            cNomeLojaOrigem = dDao.GerarResultSet("select nome from lojas where codigo=" & rstDadosEnvio.fields("LojaOrigem").Value).fields("nome").Value
            Sincronismo_MensagemAoOperador_Receber "Pacote fora da sequência.O ultimo pacote recebido da loja: [" & cNomeLojaOrigem & "]  foi a sequencia : " & .fields("idEnvio").Value & ". Você esta tentando receber o pacote de numero : " & rstDadosEnvio.fields("id").Value & ". O recebimento foi CANCELADO"
            Exit Function
        End If
     End If
End With

Set clListaArquivosDados = Sincronismo_PrepararListaArquivo(clLista)

If Not fBloqSpid.Iniciar() Then
    MsgBox "Não foi possível iniciar o bloqueador de spid.", vbExclamation
    Exit Function
End If

nSpidAtual = fBloqSpid.SpidAtual(dDao.GetObjetoConexao)

If Not fBloqSpid.BloquearSPID(nSpidAtual) Then
    MsgBox "Não foi possível bloquear o spid." & nSpidAtual, vbExclamation
    Exit Function
End If

cNomeArquivoLista = Sincronismo_Receber_ExtrairNomeArquivoEnvio(clLista)

dDao.IniciarTransaction

bRetorno = Sincronismo_ProcessarArquivosRecebidos_Acao(clListaArquivosDados, frmForm, cNomeArquivoLista, nCodigoLojaAtual)

fBloqSpid.LiberarSpid

fBloqSpid.Terminar

If bRetorno Then
   dDao.GravarTransacao
Else
   dDao.DefazerTransacao
End If

Sincronismo_ProcessarArquivosRecebidos = bRetorno

Sincronismo_ApagarArquivos clLista

Exit Function
sdkjskjk:
MsgBox Err.Description

 
End Function
Function Sincronismo_ApagarArquivos(clArquivos As Collection) As Boolean
On Error GoTo ksjdksjk

For i = 1 To clArquivos.Count
    If Len(Trim(clArquivos(i))) > 0 Then
       Kill clArquivos(i)
    End If
Next


Sincronismo_ApagarArquivos = True

Exit Function
ksjdksjk:
MsgBox Err.Description

End Function

Function Sincronismo_ProcessarRegistrosExcluidos(rstTmp As ADODB.Recordset) As Boolean
On Error GoTo ksjdksjk

Dim cSQL As String
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                 cSQL = "delete " & .fields("tabela").Value & " where " & .fields("chaveprimaria").Value & "=" & .fields("valor").Value
                    
                    
                  If Not dDao.ExecutaSQL(cSQL) Then Exit Function
        
                 .MoveNext
       Wend
    End If
End With


Sincronismo_ProcessarRegistrosExcluidos = True

Exit Function
ksjdksjk:
MsgBox Err.Description & " - Sincronismo_ProcessarRegistrosExcluidos"


End Function

Function Sincronismo_ProcessarArquivosRecebidos_Acao(clLista As Collection, frmForm As Form, cNomeArquivoEnvio As String, nCodigoLojaAtual As Integer) As Boolean
On Error GoTo sdkjskjk
Dim cArquivo As String
Dim clDadosArquivo As New Collection
Dim rstTmp As New ADODB.Recordset
Dim rstRegistroOrigem As New ADODB.Recordset
Dim rstRegistroExistente As New ADODB.Recordset
Dim dDataUltimaModificacao As Date
Dim cStringSQL As String
Dim bInsert As Boolean
Dim rstTmpPesquisa As New ADODB.Recordset
Dim bPulaAtualizacao As Boolean

'procurando registros excluidos
For i = 1 To clLista.Count
    cArquivo = clLista(i)
    
    Set clDadosArquivo = Sincronismo_NomeTabelaNomeChavePrimaria(clLista(i))
    
    If UCase(clDadosArquivo("NomeTabela")) = "REGISTROSEXCLUIDOS" Then
        Set rstTmp = XML_Para_Recordset(LerArquivo2(cArquivo, frmForm))
        
        Sincronismo_MensagemAoOperador_Receber "Processando Arquivo " & cArquivo & " - REGISTROS EXCLUIDOS"
        
        
        If Not Sincronismo_ProcessarRegistrosExcluidos(rstTmp) Then
           Exit Function
        End If
        
    End If
Next


For i = 1 To clLista.Count
    cArquivo = clLista(i)
    Set rstTmp = XML_Para_Recordset(LerArquivo2(cArquivo, frmForm))
    Sincronismo_MensagemAoOperador_Receber "Processando Arquivo " & cArquivo
    
    Set clDadosArquivo = Sincronismo_NomeTabelaNomeChavePrimaria(clLista(i))
    'MsgBox "Total " & rstTmp.RecordCount
    If UCase(clDadosArquivo("NomeTabela")) <> "REGISTROSEXCLUIDOS" Then
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            
            While Not .EOF
                      'Debug.Print .AbsolutePosition & " / " & .RecordCount
                      
                      'MsgBox "Registro " & rstTmp.AbsolutePosition
                      
                      Set rstRegistroExistente = dDao.GerarResultSet("select ultimamodificacao from " & clDadosArquivo("NomeTabela") & " where " & clDadosArquivo("NomeChavePrimaria") & " = " & rstTmp.fields(clDadosArquivo("NomeChavePrimaria")).Value)
                      
                      With rstRegistroExistente
                           If .RecordCount > 0 Then
                           
                             dDataUltimaModificacao = IIf(IsNull(!ultimamodificacao), date, !ultimamodificacao)
                             bPulaAtualizacao = False
                             If UCase(clDadosArquivo("NomeTabela")) = "ESTOQUEFILIAL" Then
                                Set rstTmpPesquisa = dDao.GerarResultSet("select codigoloja from " & clDadosArquivo("NomeTabela") & " where " & clDadosArquivo("NomeChavePrimaria") & " = " & rstTmp.fields(clDadosArquivo("NomeChavePrimaria")).Value)
                                If nCodigoLojaAtual = rstTmpPesquisa.fields("codigoloja").Value Then
                                   bPulaAtualizacao = True
                                End If
                                
                             End If
                             If rstTmp.fields("ultimamodificacao").Value > dDataUltimaModificacao And Not bPulaAtualizacao Then
                                'If Not dDao.ExecutaSQL("alter table " & clDadosArquivo("NomeTabela") & " DISABLE TRIGGER ALL") Then Exit Function
                                
                                cStringSQL = MontaStringUpdate(rstTmp, clDadosArquivo("NomeTabela"), clDadosArquivo("NomeChavePrimaria"), rstTmp.fields(clDadosArquivo("NomeChavePrimaria")).Value)
                                
                                'MsgBox cStringSQL
                                'If Not dDao.ExecutaSQL("alter table " & clDadosArquivo("NomeTabela") & " ENABLE TRIGGER ALL") Then Exit Function
                                
                                If Not dDao.ExecutaSQL(cStringSQL) Then Exit Function
                             End If
                           Else
                               bInsert = False
                               If dDao.GerarResultSet("select so.name,sc.name from sysobjects so inner join syscolumns sc on so.id=sc.id where sc.status=0x80 and so.name='" & clDadosArquivo("NomeTabela") & "'").RecordCount > 0 Then
                                  bInsert = True
                               End If
                               
                               If bInsert Then
                                  cStringSQL = "SET IDENTITY_INSERT " & clDadosArquivo("NomeTabela") & " ON"
                                  If Not dDao.ExecutaSQL(cStringSQL) Then Exit Function
                               End If
                               
                               'If Not dDao.ExecutaSQL("alter table " & clDadosArquivo("NomeTabela") & " DISABLE TRIGGER ALL") Then Exit Function
                               
                               cStringSQL = MontaStringInsert(rstTmp, clDadosArquivo("NomeTabela"))
                               If Not dDao.ExecutaSQL(cStringSQL) Then Exit Function
                               
                               'MsgBox cStringSQL
                               'If Not dDao.ExecutaSQL("alter table " & clDadosArquivo("NomeTabela") & " ENABLE TRIGGER ALL") Then Exit Function
                               
                               If bInsert Then
                                  cStringSQL = "SET IDENTITY_INSERT " & clDadosArquivo("NomeTabela") & " Off"
                                  If Not dDao.ExecutaSQL(cStringSQL) Then Exit Function
                               End If
                           End If
                      End With
                      rstTmp.MoveNext
            Wend
         End If
    End With
    End If

    
Next
If Sincronismo_Receber_RegistrarRecepcao(Sincronismo_Receber_DadosArquivoEnvio(cNomeArquivoEnvio)) Then
   Sincronismo_MensagemAoOperador_Receber "Registro de recepção realizado com sucesso"
Else
   Sincronismo_MensagemAoOperador_Receber "Falha no registro de recepção"
   Exit Function
End If



Sincronismo_ProcessarArquivosRecebidos_Acao = True
Exit Function
sdkjskjk:
MsgBox Err.Description & " - Sincronismo_ProcessarArquivosRecebidos_Acao"

End Function
Function Sincronismo_RegistrarRecepcao(cNomeArquivoEnvio As String) As Boolean

End Function
Function Sincronismo_NomeTabelaNomeChavePrimaria(cNomeArquivo As String) As Collection
On Error GoTo sdkjskjk
Dim clRetorno  As New Collection

Dim cNomeChavePrimaria As String
Dim vrDados As Variant
Dim nPosUnderline As Integer
vrDados = Split(cNomeArquivo, "#")
If UBound(vrDados) > 0 Then
    cNomeArquivo = Mid(vrDados(0), 6, Len(vrDados(0)) - 5)
    cNomeChavePrimaria = vrDados(1)
    clRetorno.Add cNomeArquivo, "NomeTabela"
    clRetorno.Add cNomeChavePrimaria, "NomeChavePrimaria"
End If

Set Sincronismo_NomeTabelaNomeChavePrimaria = clRetorno

Exit Function
sdkjskjk:
MsgBox Err.Description

End Function


Function Sincronismo_PrepararListaArquivo(clLista As Collection) As Collection
Dim clListaArquivosDados As New Collection
Dim vrNomeArquivo As Variant

For i = 1 To clLista.Count
    If InStr(clLista(i), "-") > 0 Then
        clListaArquivosDados.Add clLista(i)
    End If
Next

CollectionSort clListaArquivosDados, True

Set Sincronismo_PrepararListaArquivo = clListaArquivosDados

Exit Function
sdkjskjk:
MsgBox Err.Description

End Function
Function Sincronismo_ListaArquivos_Recebido(cNomeArquivoLista As String) As Collection
On Error GoTo sdkjskjk
Dim clRetorno As New Collection
Dim cConteudoArquivo As String
Dim vrDadosArquivoLista As Variant

cConteudoArquivo = LerArquivo(cNomeArquivoLista)

vrDadosArquivoLista = Split(Replace(cConteudoArquivo, vbLf, ""), vbCr)
For i = 0 To UBound(vrDadosArquivoLista)
    clRetorno.Add vrDadosArquivoLista(i)
Next

Set Sincronismo_ListaArquivos_Recebido = clRetorno

Exit Function
sdkjskjk:
MsgBox Err.Description
End Function


Function Sincronismo_TratarCodigoFilial(cStringCodificada As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrDadosFilial  As Variant
Dim vrDadosCampo  As Variant
Dim cString As String
cString = Replace(Replace(cStringCodificada, vbCr, ""), vbLf, "")
vrDadosFilial = Split(Base64Decode(cString), ";")

vrDadosCampo = Split(vrDadosFilial(0), ":")

nCodigoLoja = CInt(vrDadosCampo(1))
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoLoja"

vrDadosCampo = Split(vrDadosFilial(1), ":")
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoFilial"

Set Sincronismo_TratarCodigoFilial = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function Sincronismo_EnvioAutomatico(dData As Date, cHora As String, nTipo As Integer, clSituacaoOK As Collection) As Boolean
On Erro GoTo skdjskj
Dim cSituacao As String
Dim cArquivos As String
Dim nNumeroFalhas As Integer
If clSituacaoOK.Count > 0 Then
    For i = 1 To clSituacaoOK.Count
        If clSituacaoOK(i) Like "*FALHA" Then
           nNumeroFalhas = nNumeroFalhas + 1
        End If
        cArquivos = cArquivos & clSituacaoOK(i) & vbCrLf
    Next
    cSituacao = IIf(nNumeroFalhas = 0, "OK", IIf(nNumeroFalhas < clSituacaoOK.Count, "ENVIO PARCIAL", "FALHA TOTAL"))
Else
    cSituacao = "NADA MODIFICADO"
End If
Sincronismo_EnvioAutomatico = dDao.ExecutaSQL("insert into Sincronismo_Historico(Tipo, DataAgenda, HoraAgenda, MsgOcorrencias, SITUACAO, DataInicio, HoraInicio) " & _
"VALUES     (" & nTipo & ",'" & Format(dData, "mm/dd/yy") & "','" & cHora & "','" & cArquivos & "','" & cSituacao & "','" & Format(date, "mm/dd/yy") & "','" & Format(Time, "hh:mm:ss") & "')")


Exit Function
skdjskj:
MsgBox Err.Description
 

End Function
Function GerarArquivoAutomatico(nIdAgenda As Long, cHora As String, dData As Date, nCodigoLoja As Integer) As Collection
On Error GoTo sdkjskj
Dim clRetorno As New Collection
Dim rstTmpLocais As ADODB.Recordset

Set rstTmpLocais = Sincronismo_Agenda_LocaisDeGravacao(nIdAgenda)

With rstTmpLocais
      If .AbsolutePosition > 0 Then
         .MoveFirst
         Dim cNomeArquivo As String
         Log_GravarInfo "==========================================================================================" & vbCrLf, "Envio"
         Log_GravarInfo "LOG DE ATIVIDADES DE ENVIO - AGENDAMENTO DAS : " & cHora & " - DATA " & dData & "(" & clDiasSemana(Weekday(dData)) & ")" & vbCrLf, "Envio"
         Log_GravarInfo "==========================================================================================" & vbCrLf, "Envio"
         
         
         cNomeArquivo = Sincronismo_ProcessarSincronismo(CurDir, , , nCodigoLoja, , True)
         If Len(Trim(cNomeArquivo)) > 0 Then
            Dim cNomeArquivoOrigem As String
            Dim cNomeArquivoDestino As String
            
            While Not .EOF
                        
                      If VerSeDiretorioExiste(.fields("LocalGravacaoArq").Value) Then
                         cNomeArquivoOrigem = Replace(CurDir & "\" & cNomeArquivo, "\\", "\")
                         
                         cNomeArquivoDestino = Replace(.fields("LocalGravacaoArq").Value & "\" & Replace(UCase(cNomeArquivo), ".ZIP", ".DZIP"), "\\", "\")
                         
                         If Copia_de_Arquivo(cNomeArquivoDestino, cNomeArquivoOrigem, frmPrincipal.hwnd, True, True) Then
                            If Renomear_Arquivo(cNomeArquivoDestino, Replace(cNomeArquivoDestino, ".DZIP", ".ZIP")) Then
                               Sincronismo_MensagemAoOperador_Envio "O Arquivo : " & CurDir & "\" & cNomeArquivo & " foi enviado para " & .fields("LocalGravacaoArq").Value & " - COM SUCESSO"
                               clRetorno.Add .fields("LocalGravacaoArq").Value & " - OK"
                            Else
                               clRetorno.Add .fields("LocalGravacaoArq").Value & " - FALHA"
                            End If
                         Else
                            Sincronismo_MensagemAoOperador_Envio "Falha no envio do Arquivo : " & CurDir & "\" & cNomeArquivo & " foi enviado para " & .fields("LocalGravacaoArq").Value
                            clRetorno.Add .fields("LocalGravacaoArq").Value & " - FALHA"
                         End If
                      Else
                          Sincronismo_MensagemAoOperador_Envio "O local especificado " & .fields("LocalGravacaoArq").Value & " Não foi localizado"
                          clRetorno.Add .fields("LocalGravacaoArq").Value & " - FALHA"
                      End If
                      .MoveNext
            Wend
         End If
      End If
End With
Set GerarArquivoAutomatico = clRetorno

Exit Function
sdkjskj:
MsgBox Err.Description

End Function

Function Sincronismo_Agenda_VerificarEnvio(nIdAgenda As Long, dData As Date, cHora As String, nCodigoLoja As Integer) As Boolean
On Error GoTo skdjskj
Dim bEnvioOk As Boolean
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String
'cStringSQL = "SELECT 1 from Sincronismo_historico sh where DataAgenda='" & Format(dData, "mm/dd/yy") & "' and hora='" & cHora & "'"
cStringSQL = "SELECT 1 fROM Sincronismo_historico sh " & _
            " where sh.HoraAgenda ='" & cHora & "' and sh.DataAgenda='" & Format(dData, "mm/dd/yy") & "'"

Set rstTmp = dDao.GerarResultSet(cStringSQL)
Dim clRetornoGeracaoAutomatica As New Collection
With rstTmp
     If .RecordCount = 0 Then
          Set clRetornoGeracaoAutomatica = GerarArquivoAutomatico(nIdAgenda, cHora, dData, nCodigoLoja)
          
          If Not Sincronismo_EnvioAutomatico(dData, cHora, 1, clRetornoGeracaoAutomatica) Then Exit Function
          
          Set frmPrincipal.dbgHistoricoEnvio.DataSource = Sincronismo_Agenda_VerificarHistoricoEnvio(date)
                       
          Set frmPrincipal.dbgEnvio.DataSource = Sincronismo_EnviosRealizados()
          
          frmPrincipal.UI_ListarLogEnvios frmPrincipal.dtHistorico
        
     End If
End With
    
Sincronismo_Agenda_VerificarEnvio = True
        
Exit Function
skdjskj:
MsgBox Err.Description
     
End Function

Function Sincronismo_Agenda_VerificarHistoricoEnvio(dData As Date) As ADODB.Recordset
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select * from Sincronismo_Historico where DataAgenda='" & Format(dData, "mm/dd/yy") & "'")

Set Sincronismo_Agenda_VerificarHistoricoEnvio = rstTmp
       
Exit Function
skdjskj:
MsgBox Err.Description

    
End Function


Function Sincronismo_DiasDaSemana() As Collection
clDiasSemana.Add "Dom"
clDiasSemana.Add "Seg"
clDiasSemana.Add "Ter"
clDiasSemana.Add "Qua"
clDiasSemana.Add "Qui"
clDiasSemana.Add "Sex"
clDiasSemana.Add "Sab"
End Function


Function Sincronismo_ConfBasicas_GravarPastaPadraoEnvio(cCaminho As String) As Boolean
On Error GoTo skdjskj
If dDao.GerarResultSet("Select 1 from Sincronismo_ConfigBasicas").RecordCount = 0 Then
    dDao.ExecutaSQL "Insert into Sincronismo_ConfigBasicas(LocalPadraoEnvio) values ('" & cCaminho & "')"
Else
    dDao.ExecutaSQL "update Sincronismo_ConfigBasicas set LocalPadraoEnvio ='" & cCaminho & "'"
End If

Sincronismo_ConfBasicas_GravarPastaPadraoEnvio = True

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function
Function Sincronismo_ConfBasicas_GravarPastaPadraoReceber(cCaminho As String) As Boolean
On Error GoTo skdjskj
If dDao.GerarResultSet("Select 1 from Sincronismo_ConfigBasicas").RecordCount = 0 Then
    dDao.ExecutaSQL "Insert into Sincronismo_ConfigBasicas(LocalPadraoReceber) values ('" & cCaminho & "')"
Else
    dDao.ExecutaSQL "update Sincronismo_ConfigBasicas set LocalPadraoReceber ='" & cCaminho & "'"
End If

Sincronismo_ConfBasicas_GravarPastaPadraoReceber = True

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function

Function Sincronismo_ConfBasicas() As ADODB.Recordset
On Error GoTo skdjskj

Set Sincronismo_ConfBasicas = dDao.GerarResultSet("select * from Sincronismo_ConfigBasicas")

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Sincronismo_Agenda_LocaisDeGravacao(idAgenda As Long) As ADODB.Recordset
On Error GoTo skdjskj

Set Sincronismo_Agenda_LocaisDeGravacao = dDao.GerarResultSet("Select * from Sincronismo_Agenda_LocaisGravacao where idAgenda=" & idAgenda)

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function

Function Sincronismo_Agenda_IncluirLocalDeGravacao(idAgenda As Long, cLocal As String) As Boolean
On Error GoTo skdjskj

Sincronismo_Agenda_IncluirLocalDeGravacao = dDao.ExecutaSQL("insert Sincronismo_Agenda_LocaisGravacao(LocalGravacaoArq,idAgenda) values ('" & cLocal & "'," & idAgenda & ")")

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function


Function Sincronismo_Agenda_ExcluirLocalDeGravacao(idLocal As Long) As Boolean
On Error GoTo skdjskj

Sincronismo_Agenda_ExcluirLocalDeGravacao = dDao.ExecutaSQL("delete Sincronismo_Agenda_LocaisGravacao where id=" & idLocal)

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function

Function Sincronismo_ConfBasicas_GravarReceberAuto(bStatus As Boolean) As Boolean
On Error GoTo skdjskj
If dDao.GerarResultSet("Select 1 from Sincronismo_ConfigBasicas").RecordCount = 0 Then
    dDao.ExecutaSQL "Insert into Sincronismo_ConfigBasicas(ReceberAutomatico) values ('" & IIf(bStatus, "1", "0") & "')"
Else
    dDao.ExecutaSQL "update Sincronismo_ConfigBasicas set ReceberAutomatico ='" & IIf(bStatus, "1", "0") & "'"
End If

Sincronismo_ConfBasicas_GravarReceberAuto = True

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function


Function Sincronismo_ConfBasicas_GravarEnviarAuto(bStatus As Boolean) As Boolean
On Error GoTo skdjskj
If dDao.GerarResultSet("Select 1 from Sincronismo_ConfigBasicas").RecordCount = 0 Then
    dDao.ExecutaSQL "Insert into Sincronismo_ConfigBasicas(EnviarAutomatico) values ('" & IIf(bStatus, "1", "0") & "')"
Else
    dDao.ExecutaSQL "update Sincronismo_ConfigBasicas set EnviarAutomatico ='" & IIf(bStatus, "1", "0") & "'"
End If

Sincronismo_ConfBasicas_GravarEnviarAuto = True

Exit Function
skdjskj:
MsgBox Err.Description
 

End Function

Function Sincronismo_ReceberArquivosAutomaticamente(clArquivo As Collection, Optional nCodigoLojaAtual As Integer) As Collection
On Error GoTo skdjskj
Dim bRetorno As Boolean
Dim clArquivosRecebidos As New Collection

For i = 1 To clArquivo.Count
    Sincronismo_MensagemAoOperador_Receber "=============================================================================="
    Sincronismo_MensagemAoOperador_Receber "Iniciando a recepção automática - Arquivo: " & clArquivo(i)
    Sincronismo_MensagemAoOperador_Receber "=============================================================================="
    bRetorno = Sincronismo_ReceberArquivo(clArquivo(i), frmPrincipal, True, nCodigoLojaAtual)
    
    clArquivosRecebidos.Add clArquivo(i) & " - " & IIf(bRetorno, "OK", "FALHA")
    
    Sincronismo_MensagemAoOperador_Receber "Arquivo " & clArquivo(i) & IIf(bRetorno, "RECEBIDO COM SUCESSO", "###  NÃO RECEBIDO ###")
    Sincronismo_MensagemAoOperador_Receber "###############################################################################"
    
    
    If bRetorno Then

       Copia_de_Arquivo CurDir & "\trx-recebidas\" & Dir(clArquivo(i)), clArquivo(i), frmPrincipal.hwnd, True, True
       Kill clArquivo(i)
    End If
Next

Set Sincronismo_ReceberArquivosAutomaticamente = clArquivosRecebidos

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function Sincronismo_GravarPacote(nIdEnvio As Long, cNomeArquivoTRX As String) As Boolean
On Error GoTo dkfjdkj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.Gerar_ResultSet_Editaval("select * from sincronismo_envio where id=" & nIdEnvio, adOpenStatic, adLockBatchOptimistic)

If Not FileToBlob(rstTmp.fields("pacote"), cNomeArquivoTRX) Then Exit Function

rstTmp.UpdateBatch adAffectAllChapters

rstTmp.MoveNext


Sincronismo_GravarPacote = True

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function
Public Function Sincronismo_IdEnvioAtual() As Long
        Sincronismo_IdEnvioAtual = nIDSincEnvioAtual
End Function

Function Sincronismo_ReenviarPacote(cLocalArquivo As String, nIdEnvio As Long) As Boolean
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDao.GerarResultSet("select * from sincronismo_envio where id=" & nIdEnvio)
With rstTmp
    If .RecordCount > 0 Then
        If Not BlobToFile(rstTmp.fields("pacote"), cLocalArquivo & "\" & "SINCDINNAMUS_" & Format(rstTmp.fields("DATA"), "DDMMYY") & Format(rstTmp.fields("HORA"), "hhmmss") & ".ZIP") Then Exit Function
    End If
End With

Sincronismo_ReenviarPacote = True



Exit Function
skdjskj:
MsgBox Err.Description

End Function
