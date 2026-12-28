Attribute VB_Name = "AssinanteModulo_FrmListaAssinante"
Public sServidorAssinantes As New ServidorSQL

Public Function Assinante_VerificarParametrosDoServidor_PastaBase() As String
On Error GoTo skjsdkjs

Assinante_VerificarParametrosDoServidor_PastaBase = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "PASTA_BASE")

Exit Function
skjsdkjs:
MsgBox Err.Description
End Function
Public Function Assinante_VerificarParametrosDoServidor() As Boolean
On Error GoTo skjsdkjs
Dim cPastaBase As String
With sServidorAssinantes
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "HOST")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "BANCO")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "USUARIO")
    .Senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "SENHA")
    cPastaBase = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "PASTA_BASE")
    If Len(Trim(.Host)) = 0 Or Len(Trim(.Banco)) = 0 Or Len(Trim(.Usuario)) = 0 Or Len(Trim(.Senha)) = 0 Or Len(Trim(cPastaBase)) = 0 Then
        Exit Function
    End If
End With

Assinante_VerificarParametrosDoServidor = True


Exit Function
skjsdkjs:
MsgBox Err.Description
End Function


Public Function Assinante_ConfigurarServidor(sServidorSQL As ServidorSQL, cPastaBase As String) As Boolean
On Error GoTo skjsdkjs

Dim dDaoTMP As New DAO_DinnamuS.DAO_Generico
Dim cNomeBancoOriginal As String
cNomeBancoOriginal = sServidorSQL.Banco

sServidorSQL.Banco = "master"

If Not dDaoTMP.InicializaConexao(sServidorSQL) Then
   MsgBox dDaoTMP.MensagemErro
   Exit Function
End If

If Not Atachar_Banco("Sincronismo_Assinante", "Sincronismo_Assinante_Data.mdf", "Sincronismo_Assinante_Log.LDF", cPastaBase, dDaoTMP) Then
   MsgBox "Não foi possível conectar o banco do editor" & vbCrLf & dDaoTMP.MensagemErro, vbExclamation
   Exit Function
End If


sServidorSQL.Banco = cNomeBancoOriginal

With sServidorSQL
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM"
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE"
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "HOST", .Host) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "BANCO", .Banco) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "USUARIO", .Usuario) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "SENHA", .Senha) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "PASTA_BASE", cPastaBase) Then Exit Function
End With

Assinante_ConfigurarServidor = True


Exit Function
skjsdkjs:
MsgBox Err.Description
End Function



Public Function Assinante_IniciarConexaoServidorAssinantes(sServidorSQLAssinante As ServidorSQL) As Boolean
On Error GoTo mkfjdkfjk

If dDao_ServidorAssinantes Is Nothing Then Set dDao_ServidorAssinantes = New DAO_DinnamuS.DAO_Generico
   
If Not dDao_ServidorAssinantes.InicializaConexao(sServidorSQLAssinante) Then
   MsgBox dDao_ServidorAssinantes.MensagemErro, vbExclamation
   Exit Function
End If

Assinante_IniciarConexaoServidorAssinantes = True

Exit Function
mkfjdkfjk:
MsgBox Err.Description
End Function



Public Function Assinante_IniciarRepositorio(cLocalPacoteInicial As String, sServidorSQLAssinante As ServidorSQL, cPastaBase As String, cUsuario As String, cPastaAtual As String) As Boolean
On Error GoTo jdfdkfjk

' 1 Preparar Arquivos
' 2 Iniciar transacao
' 3 iniciar repositorio

If Not Assinante_IniciarRepositorio_PrepararArquivos(cLocalPacoteInicial) Then Exit Function

Dim cMensagemProcedenciaPacote As String

cMensagemProcedenciaPacote = Assinante_IniciarRepositorio_VerificarProcedenciaPacote(cLocalPacoteInicial)
If Len(Trim(cMensagemProcedenciaPacote)) > 0 Then
   MensagemAoUsuario cMensagemProcedenciaPacote
   Exit Function
End If
 

If Not dDao_ServidorAssinantes.IniciarTransacao() Then Exit Function

If Assinante_IniciarRepositorio_IniciarAssinante(cLocalPacoteInicial, sServidorSQLAssinante, cPastaBase, cUsuario) Then
   If Not dDao_ServidorAssinantes.ConfirmarTransacao Then Exit Function
Else
   If Not dDao_ServidorAssinantes.DesfazerTransacao Then Exit Function
   
   Exit Function
End If

If Not Assinante_IniciarRepositorio_ExcluirArquivos(cLocalPacoteInicial, cPastaAtual) Then Exit Function

Assinante_IniciarRepositorio = True

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function
Public Function Assinante_IniciarRepositorio_ExcluirArquivos(cNomePacoteInicial As String, cPastaAtual As String) As Boolean
On Error GoTo dsjskjk

Kill "Dinnamus.bak"

Kill Replace(UCase(Dir(cNomePacoteInicial)), ".DTZ", ".DTH")

Kill Replace(UCase(Dir(cNomePacoteInicial)), ".DTZ", ".CRC")

Kill Dir(cNomePacoteInicial)

Assinante_IniciarRepositorio_ExcluirArquivos = True

Exit Function
dsjskjk:
MsgBox Err.Description
Resume Next
End Function


Public Function Assinante_IniciarRepositorio_IniciarAssinante(cLocalPacoteInicial As String, sServidorSQLAssinante As ServidorSQL, cPastaBase As String, cUsuario As String) As Boolean
On Error GoTo jdfdkfjk

Dim clDados As New Collection
Dim bRetorno As Boolean
Dim nRetornoPergunta As Integer
Set clDados = Assinante_IniciarRepositorio_IniciarAssinante_ConteudoArquivoHeader(cLocalPacoteInicial)

bRetorno = Assinante_VerificarPacote(clDados("CodigoAssinante"), clDados("ChaveAssinante"), Base64Encode("PACOTE_INICIAL"))

If Not bRetorno Then ' O pacote inicial ainda não foi recebido
   If Not Assinante_IniciarRepositorio_IniciarAssinante_CadastrarAssinante(clDados, sServidorAssinantes) Then Exit Function

   If Not Assinante_GravarDadosDoPacoteRecebido(clDados("CodigoAssinante"), clDados("ChaveAssinante"), clDados(7), cUsuario, clDados("Data"), clDados("Hora")) Then Exit Function
End If
If bRetorno Then
    
   MensagemAoUsuario "Pacote inicial já recebido pelo assinante" & vbCrLf
    
   nRetornoPergunta = MsgBox("O PACOTE INICIAL JÁ FOI RECEBIDO" & vbCrLf & vbCrLf & "Caso você prossiga, a base atual será REINICIADA com as informações do banco de origem" & vbCrLf & vbCrLf & "Confirma esta operação?", vbInformation + vbYesNo, clDados("NomeAssinante"))
   
   If nRetornoPergunta = vbNo Then Exit Function
   
End If
If Not bRetorno Or nRetornoPergunta = vbYes Then
   If Not Assinante_IniciarRepositorio_IniciarAssinante_PreparaRepositorioAssinante(cLocalPacoteInicial, sServidorSQLAssinante, cPastaBase, clDados(4)) Then Exit Function
End If
MensagemAoUsuario "Repositório do assinante [" & clDados("NomeAssinante") & "] iniciado e operante" & vbCrLf

Assinante_IniciarRepositorio_IniciarAssinante = True

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function
Public Function Assinante_IniciarRepositorio_IniciarAssinante_CadastrarAssinante(clDadosArquiovoHeader As Collection, sServidorSQL As ServidorSQL) As Boolean
On Error GoTo jdfdkfjk

If dDao_ServidorAssinantes.ExecutarSQL("INSERT INTO Sincronismo_Assinante(CodigoAssinante,ChaveAssinante,nome,host,banco,usuario,senha) values (" & clDadosArquiovoHeader("CodigoAssinante") & ",'" & clDadosArquiovoHeader("ChaveAssinante") & "','" & clDadosArquiovoHeader("NomeAssinante") & "','" & sServidorSQL.Host & "','" & Replace(clDadosArquiovoHeader("NomeAssinante"), " ", "") & "','" & sServidorSQL.Usuario & "','" & sServidorSQL.Senha & "')") Then
   Assinante_IniciarRepositorio_IniciarAssinante_CadastrarAssinante = True
Else
   MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro
End If

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function

Public Function Assinante_IniciarRepositorio_IniciarAssinante_PreparaRepositorioAssinante(cLocalPacoteInicial As String, sServidorSQLAssinante As ServidorSQL, cPastaBase As String, cNomeAssinante As String) As Boolean
On Error GoTo jdfdkfjk

MensagemAoUsuario "Iniciando processo de preparação do repositório do assinante" & vbCrLf
Dim cNomeBanco As String
Dim cNomeArquivoBackup As String
Dim cNomeArquivoDados As String
Dim cNomeArquivoLog As String

cNomeBanco = Replace(cNomeAssinante, " ", "")
cNomeArquivoBackup = CurDir & "\" & "DinnamuS.bak"
cNomeArquivoDados = cPastaBase & "\" & cNomeBanco & ".mdf"
cNomeArquivoLog = cPastaBase & "\" & cNomeBanco & ".ldf"

 

Dim sServidorAssinanteTeste As New ServidorSQL
With sServidorAssinanteTeste
    .Host = sServidorSQLAssinante.Host
    .Banco = "Master" 'cNomeBanco
    .Usuario = sServidorSQLAssinante.Usuario
    .Senha = sServidorSQLAssinante.Senha
End With

MensagemAoUsuario "Conectando o servidor de assinantes"

Dim dDaoBancoAssinanteTeste As New DAO_DinnamuS.DAO_Generico
Dim bRetorno As Boolean
Dim cRetornoRestore As String

If Not dDaoBancoAssinanteTeste.InicializaConexao(sServidorAssinanteTeste, 10000) Then
   MensagemAoUsuario dDaoBancoAssinanteTeste.MensagemErro
   Exit Function
End If


MensagemAoUsuario "Servidor conectado com SUCESSO"

MensagemAoUsuario "Iniciando restauração da base...Aguarde"
cRetornoRestore = RestauraBackup_2(dDaoBancoAssinanteTeste, cNomeArquivoBackup, cNomeBanco, cNomeArquivoDados, cNomeArquivoLog)

If Len(Trim(cRetornoRestore)) = 0 Then
   
   sServidorAssinanteTeste.Banco = cNomeBanco
   dDaoBancoAssinanteTeste.TerminaConexao
   MensagemAoUsuario "Conectando pela primeira vez o banco assinante"
   
   If Not dDaoBancoAssinanteTeste.InicializaConexao(sServidorAssinanteTeste, 10000) Then
       MensagemAoUsuario dDaoBancoAssinanteTeste.MensagemErro
       Exit Function
   End If
   
   MensagemAoUsuario "Definindo permissões"
   bRetorno = RedefineDefinirLogin(cNomeBanco, sServidorSQLAssinante.Usuario, dDaoBancoAssinanteTeste)
   If Not bRetorno Then
      MensagemAoUsuario dDaoBancoAssinanteTeste.MensagemErro
   Else
      MensagemAoUsuario "Pacote inicial recebido" & vbCrLf
   End If
Else
  
   MensagemAoUsuario cRetornoRestore
   
   bRetorno = False
   
   MensagemAoUsuario "Não foi possível iniciar o Repositório" & vbCrLf
End If

Set dDaoBancoAssinanteTeste = Nothing

Assinante_IniciarRepositorio_IniciarAssinante_PreparaRepositorioAssinante = bRetorno

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function
Public Function Assinante_IniciarRepositorio_IniciarAssinante_ConteudoArquivoHeader(cLocalPacoteInicial As String) As Collection
On Error GoTo jdfdkfjk

Set Assinante_IniciarRepositorio_IniciarAssinante_ConteudoArquivoHeader = Assinante_ObterConteudoArquivoHeader(cLocalPacoteInicial)

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function

Function Assinante_IniciarRepositorio_VerificarProcedenciaPacote(cNomePacote As String)
On Error GoTo kjdfkjkd
Dim vrConteudoArquivoPacote  As Variant
Dim vrDadosPacote As Variant
Dim cMensagemAoOperador As String

vrConteudoArquivoPacote = Split(Assinante_ReceberPacote_ObterInformacaoDoPacote(cNomePacote), "|")
vrDadosPacote = Split(Base64Decode(vrConteudoArquivoPacote(2)), "|")

If UCase(Trim(vrDadosPacote(5))) <> "INICIAL" Then
   cMensagemAoOperador = "Este arquivo não possui a identificação dos arquivo de inicialização"
End If

Assinante_IniciarRepositorio_VerificarProcedenciaPacote = cMensagemAoOperador

Exit Function
kjdfkjkd:
MsgBox Err.Description
Resume Next
End Function



Public Function Assinante_IniciarRepositorio_PrepararArquivos(cLocalPacoteInicial As String) As Boolean
On Error GoTo jdfdkfjk
'1 copiar arquivo p/ pasta local
'2 descompactar pacote
'3 validar  crc arquivos
MensagemAoUsuario "Obtendo arquivo da fonte informada...aguarde" & vbCrLf

FileCopy cLocalPacoteInicial, CurDir & "\" & Dir(cLocalPacoteInicial)

MensagemAoUsuario "Extraindo pacote de inicialização...aguarde" & vbCrLf

If ExtractZipArquivo(CurDir & "\" & Dir(cLocalPacoteInicial), CurDir) Then
   MensagemAoUsuario "Pacote de inicialização extraido com sucesso !!!" & vbCrLf

Else
   MensagemAoUsuario "Falha na extração do pacote de inicialização !!!" & vbCrLf
   Exit Function
End If
MensagemAoUsuario "Validando arquivo...Aguarde" & vbCrLf

Dim cRetornoValidacaoCRC As String
cRetornoValidacaoCRC = ValidarCRCArquivos(Replace(UCase(Dir(cLocalPacoteInicial)), ".DTZ", ".CRC"))
If Len(Trim(cRetornoValidacaoCRC)) = 0 Then
   MensagemAoUsuario "Arquivos validados com sucesso." & vbCrLf
Else
   MensagemAoUsuario "O arquivo " & cRetornoValidacaoCRC & " não passou pelo processo de validação" & vbCrLf
   Exit Function
End If

Assinante_IniciarRepositorio_PrepararArquivos = True

Exit Function
jdfdkfjk:
MsgBox Err.Description

End Function



Public Sub MensagemAoUsuario(cMensagem As String, Optional cTipo As String)
On Error GoTo skdjskj

If Len(Trim(cMensagem)) > 0 Then
   frmListaAssinantes.rtLog.Text = frmListaAssinantes.rtLog.Text & date & ":" & Time & " " & cMensagem & vbCrLf
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Function Assinantes_Listar() As ADODB.Recordset
On Error GoTo skdjskj


Set Assinantes_Listar = dDao_ServidorAssinantes.GerarResultSet("select * from Sincronismo_Assinante")

MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro
   

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function Assinante_GravarDadosDoPacoteRecebido(nIdAssinante As Integer, cChaveAssinante As String, cIDPacote As String, cUsuario As String, dData As Date, cHora As String) As Boolean
On Error GoTo sdskjk
Dim cStringSQL As String
cStringSQL = "insert into Sincronismo_Assinante_PacotesRecebidos (CodigoAssinante,ChaveAssinante,Pacote,Enviado,Recebido,Usuario) values(" & nIdAssinante & ",'" & cChaveAssinante & "','" & cIDPacote & "','" & Format(dData, "mm/dd/yyyy") & " " & cHora & "','" & Format(date, "mm/dd/yyyy") & " " & Time & "','" & Left(cUsuario, 100) & "')"

If dDao_ServidorAssinantes.ExecutarSQL(cStringSQL) Then
   Assinante_GravarDadosDoPacoteRecebido = True
Else
   MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro, "Alerta"
End If

Exit Function
sdskjk:
MsgBox Err.Description
End Function


Function Assinante_VerificarPacote(nCodigoAssinante As Integer, cChaveAssinante As String, cIDPacote As String) As Boolean
On Error GoTo sdskjk
Dim cStringSQL As String
cStringSQL = "select 1 from Sincronismo_Assinante_PacotesRecebidos where ChaveAssinante='" & cChaveAssinante & "' and Pacote='" & cIDPacote & "' and CodigoAssinante=" & nCodigoAssinante

If dDao_ServidorAssinantes.GerarResultSet(cStringSQL).RecordCount > 0 Then
   Assinante_VerificarPacote = True
Else
   MensagemAoUsuario dDao_ServidorAssinantes.MensagemErro, "Alerta"
End If

Exit Function
sdskjk:
MsgBox Err.Description
End Function


