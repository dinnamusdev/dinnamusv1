Attribute VB_Name = "OFFLINE"
Public cnConexaoMaster As New ADODB.Connection
Public cnConexaoPrincipal As New ADODB.Connection
Public cScriptBancoOFF As String

Function ListaServidoresSQLServer() As Collection
On Error GoTo kdjskdsjk

    
    Dim RetornoBusca As String
    Dim oApplication As SQLDMO.Application
    DoEvents
    Set oApplication = New SQLDMO.Application
    If oApplication Is Nothing Then Exit Function
    
    Dim clListaServidores As New Collection
    Dim i, ii As Integer
    
    DoEvents
    ii = oApplication.ListAvailableSQLServers.Count
     
    For i = 1 To ii
        DoEvents
        clListaServidores.Add oApplication.ListAvailableSQLServers.Item(i)
    Next
    
    Set oApplication = Nothing
    
    Set ListaServidoresSQLServer = clListaServidores


Exit Function
kdjskdsjk:
MsgBox Err.Description & "-LocalizaServidor"

End Function

Function PreparaPastaBancoDados(cCaminho As String) As Boolean
 
On Error Resume Next
Dim Attr As Byte
Dim cNomeArquivo As String

Attr = GetAttr(cCaminho)

If Err > 0 Then
   MkDir cCaminho
End If


PreparaPastaBancoDados = True

  
End Function
Function SincronizaEstacao(clEstacao As Computador, cpServidor As Computador) As Boolean

On Error GoTo skdjskjdks

MensagemStatus "Lendo Estrutura do Banco [PRINCIPAL]...Aguarde", True
DoEvents

If Not EstruturaVaziaBanco(cpServidor, "PRINCIPAL", clEstacao.LocalFisicoBanco) Then Exit Function

MensagemStatus "Estrutura do banco lida com sucesso. Iniciando repositório Local, Aguarde...." & vbCrLf, True

DoEvents

If Not PreparaPastaBancoDados(clEstacao.LocalFisicoBanco & "\BD_DINNAMUS") Then Exit Function

MensagemStatus clEstacao.nome & " - Criando Banco Vazio - Aguarde..."

If CriaBancoVazioNaEstacaoOffLine(clEstacao) Then
      MensagemStatus " - OK" & vbCrLf
      
      If RealizaSincronismoInicialNaEstacaoOffLine(cpServidor, clEstacao, "PRINCIPAL", "PRINCIPAL") Then
          MensagemStatus clEstacao.nome & " - Repositório Local Montado COM SUCESSO" & vbCrLf, True
      Else
          MensagemStatus clEstacao.nome & " - Falha no Repositório Local" & vbCrLf
          Exit Function
      End If
Else
      MensagemStatus "- Falha na Criacao" & vbCrLf
      Exit Function
End If
    
 

SincronizaEstacao = True


Exit Function
skdjskjdks:
MsgBox Err.Description & "-SincronizaEstacao"
 
End Function
 
Function CriaBancoVazioNaEstacaoOffLine(cpEstacao As Computador) As Boolean
On Error GoTo sdjskdjsk

Dim sqlEstacao As New SQLDMO.SQLServer
Dim bBancoJaExiste As Boolean
sqlEstacao.Connect cpEstacao.nome, cpEstacao.Usuario, cpEstacao.senha

For i = 1 To sqlEstacao.Databases.Count
    If sqlEstacao.Databases(i).Name = "PRINCIPAL" Then
       bBancoJaExiste = True
       Exit For
    End If
Next

If bBancoJaExiste Then
   sqlEstacao.KillDatabase "PRINCIPAL"
End If

sqlEstacao.ExecuteImmediate cScriptBancoOFF
 
sqlEstacao.Close

Set sqlEstacao = Nothing

CriaBancoVazioNaEstacaoOffLine = True

Exit Function
sdjskdjsk:
MsgBox Err.Description & "-CriaBancoVazioNaEstacaoOffLine"
 

End Function
Function ListaTabelaBaseSincronismo(cpServidor As Computador) As Collection
On Error GoTo dsjdksk
Dim cNomeTabela As String
Dim clListaTabelas As New Collection
Dim rstListaTabelas As New ADODB.Recordset

Dim cnxServidor As New ADODB.Connection

InicializaConexaoMaster_Principal cpServidor.nome, cpServidor.Usuario, cpServidor.senha, "principal"

Set rstListaTabelas = cnConexaoPrincipal.Execute("select nometabela from DinnamuS_OFF_TabelaBaseSincronismo order by id")

With rstListaTabelas
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 cNomeTabela = !nometabela
                 clListaTabelas.Add cNomeTabela
                 .MoveNext
        Wend
     End If
End With

FinalizaConexaoMasterPrincipal "principal"

Set ListaTabelaBaseSincronismo = clListaTabelas

Exit Function
dsjdksk:
MsgBox Err.Description & " - ListaTabelaBaseSincronismo"
Resume Next
End Function
Function RealizaSincronismoInicialNaEstacaoOffLine(cpServidor As Computador, cpEstacao As Computador, cNomeBancoServidor As String, cNomeBancoEstacao As String) As Boolean
  On Error GoTo kdsdjksj
  
 Dim sqlServidor As New SQLDMO.SQLServer
 Dim sqlEstacao As New SQLDMO.SQLServer
 
 Dim dbPrincipal As SQLDMO.Database2
 Dim dbDinnamuS_OFF As SQLDMO.Database2
 Dim i As Long
 Dim cScriptTabelas As String
 Dim bcpTabelaServidor As New SQLDMO.BulkCopy
 
 Dim clListaTabelaSincronismo As New Collection
 
 Set clListaTabelaSincronismo = ListaTabelaBaseSincronismo(cpServidor)
 
 If clListaTabelaSincronismo.Count = 0 Then Exit Function
 'Conecta servidor
 sqlServidor.Connect cpServidor.nome, cpServidor.Usuario, cpServidor.senha
 Set dbPrincipal = sqlServidor.Databases.Item(cNomeBancoServidor)
 
 'Conecta Estacao
 sqlEstacao.Connect cpEstacao.nome, cpEstacao.Usuario, cpEstacao.senha
 Set dbDinnamuS_OFF = sqlEstacao.Databases.Item(cNomeBancoEstacao)
 
 
 With bcpTabelaServidor
     .DataFilePath = "cadproduto.din"
     .DataFileType = SQLDMODataFile_NativeFormat
     .IncludeIdentityValues = True
 End With
 
 IniciarProgressBar clListaTabelaSincronismo.Count
 
 For i = 1 To clListaTabelaSincronismo.Count
        
        MensagemStatus "Copiando Tabela " & clListaTabelaSincronismo(i) & "...Aguarde "
        
        DoEvents
        
        dbPrincipal.Tables(clListaTabelaSincronismo(i)).ExportData bcpTabelaServidor
        
        dbDinnamuS_OFF.Tables(clListaTabelaSincronismo(i)).ImportData bcpTabelaServidor
        
        MensagemStatus "- OK" & vbCrLf
        DoEvents
        
        AtualizaProgressBar i
 Next
 
  RealizaSincronismoInicialNaEstacaoOffLine = True
  
  
  Exit Function
kdsdjksj:
  MsgBox Err.Description & " - RealizaSincronismoInicialNaEstacaoOffLine"
  
 
End Function
 
 
Function EstruturaVaziaBanco(cpServidor As Computador, cNomeBanco As String, cCaminhoBanco As String) As Boolean
On Error GoTo sdnskjdk

 Dim sqlServidor As New SQLDMO.SQLServer
 Dim dbPrincipal As SQLDMO.Database2
 Dim cScriptTabelas As String
 Dim cScriptView As String
 Dim cScriptStoredProcedure As String
 Dim cScriptUserDefinedFunction As String
 Dim i As Long
 Dim cScriptBanco As String
  
 Dim cScriptForeingKey As String
 Dim cScriptIndexes As String
 
 Dim cScriptBanco_Copia As String
 Dim nPos_GO  As Integer
 Dim cTextoTmp As String
 MensagemStatus "Obtendo informações do banco " & cNomeBanco & "...Aguarde", True
 
 sqlServidor.Connect cpServidor.nome, cpServidor.Usuario, cpServidor.senha
 
 Set dbPrincipal = sqlServidor.Databases.Item(cNomeBanco)
 MensagemStatus "-OK" & vbCrLf
 MensagemStatus "Gerando Script banco " & cNomeBanco & "...Aguarde"
 
 cScriptBanco = dbPrincipal.Script(SQLDMOScript_Default)
                                    
                                    
 nPos_GO = InStr(cScriptBanco, "GO")
 
 cScriptBanco_Copia = Mid(cScriptBanco, nPos_GO + 3, Len(cScriptBanco) - nPos_GO + 3)
 
 cScriptBanco = TopoScriptBanco("PRINCIPAL", "PRINCIPAL_DATA", cCaminhoBanco & "\BD_DINNAMUS\PRINCIPAL_DATA.MDF", _
                               "PRINCIPAL_LOG", cCaminhoBanco & "\BD_DINNAMUS\PRINCIPAL_LOG.LDF") & vbCrLf & _
                               "GO" & vbCrLf & _
                               "USE PRINCIPAL" & vbCrLf & _
                               cScriptBanco_Copia
 
 'cScriptBanco = Replace(cScriptBanco, "PRINCIPAL", "DINNAMUS_OFF")
                                
 MensagemStatus "- OK" & vbCrLf

 IniciarProgressBar dbPrincipal.Tables.Count
 
 For i = 1 To dbPrincipal.Tables.Count
    If Not dbPrincipal.Tables(i).SystemObject Then
       MensagemStatus "Gerando script tabela " & dbPrincipal.Tables(i).Name & "...Aguarde"
       
       cTextoTmp = dbPrincipal.Tables(i).Script(SQLDMOScript_Default Or SQLDMOScript_DRI_PrimaryKey)
           cTextoTmp = Replace(cTextoTmp, "TEXTIMAGE_ON [PRIMARY]", "")
       cScriptTabelas = cScriptTabelas & IIf(Len(Trim(cTextoTmp)) > 0, cTextoTmp & vbCrLf, "")
    
       cTextoTmp = ""
       cTextoTmp = Trim(dbPrincipal.Tables(i).Script(SQLDMOScript_DRI_ForeignKeys))
       If Len(Trim(cTextoTmp)) > 2 Then cScriptForeingKey = cScriptForeingKey & cTextoTmp & vbCrLf
       cTextoTmp = ""
       cTextoTmp = dbPrincipal.Tables(i).Script(SQLDMOScript_Indexes)
       If Len(Trim(cTextoTmp)) > 2 Then cScriptIndexes = cScriptIndexes & cTextoTmp & vbCrLf
       
       DoEvents
       MensagemStatus "- OK" & vbCrLf
    End If
    
    AtualizaProgressBar i
    
 Next
 Dim qryResult As QueryResults
 
 AtualizaProgressBar dbPrincipal.Views.Count
 
 For i = 1 To dbPrincipal.Views.Count
    If Not dbPrincipal.Views(i).SystemObject Then
       
       MensagemStatus "Gerando script View " & dbPrincipal.Views(i).Name & "...Aguarde"
        
       cScriptView = cScriptView & dbPrincipal.Views(i).Script() & vbCrLf
       MensagemStatus "- OK" & vbCrLf
    End If
    AtualizaProgressBar i
 Next
 
 AtualizaProgressBar dbPrincipal.StoredProcedures.Count
 
 For i = 1 To dbPrincipal.StoredProcedures.Count
    If Not dbPrincipal.StoredProcedures(i).SystemObject Then
       MensagemStatus "Gerando script Stored procedures " & dbPrincipal.StoredProcedures(i).Name & "...Aguarde"
       cScriptStoredProcedure = cScriptStoredProcedure & dbPrincipal.StoredProcedures(i).Script() & vbCrLf
       MensagemStatus "- OK" & vbCrLf
    End If
    AtualizaProgressBar i
 Next
 
 
 AtualizaProgressBar dbPrincipal.UserDefinedFunctions.Count
 
 For i = 1 To dbPrincipal.UserDefinedFunctions.Count
    If Not dbPrincipal.UserDefinedFunctions(i).SystemObject Then
       MensagemStatus "Gerando script UserDefinedFuncion " & dbPrincipal.UserDefinedFunctions(i).Name & "...Aguarde"
       cScriptUserDefinedFunction = cScriptUserDefinedFunction & dbPrincipal.UserDefinedFunctions(i).Script() & vbCrLf
       MensagemStatus "- OK" & vbCrLf
    End If
    AtualizaProgressBar i
 Next
    
 cScriptBanco = cScriptBanco & vbCrLf & _
                cScriptTabelas & vbCrLf & _
                cScriptIndexes & vbCrLf & _
                cScriptForeingKey & vbCrLf & _
                cScriptUserDefinedFunction & vbCrLf & _
                cScriptView & vbCrLf & _
                cScriptStoredProcedure
                
 cScriptBancoOFF = cScriptBanco
 
 sqlServidor.Close
 
 Set sqlServidor = Nothing
 MensagemStatus "Script do banco " & cNomeBanco & " Gerado com sucesso !!!"
 EstruturaVaziaBanco = True
 
 Exit Function
 
sdnskjdk:

 MsgBox Err.Description & "-" & "EstruturaVaziaBanco"
Resume Next
End Function
Function AtualizaNomeBancoScript(cScript As String, cNomeLogicoMDF As String, cCaminhoMDF As String) As String
On Error GoTo dkdjfkjdk

Dim nPos1 As Integer

nPos1 = InStr(cScript, "CREATE DATABASE [PRINCIPAL]  ON (NAME = N")





Exit Function
dkdjfkjdk:
MsgBox Err.Description & " - AtualizaNomeBancoScript"

End Function

Private Sub Command2_Click()
On Error GoTo sdjhsdjhs


Dim cpServidor As New Computador
Dim cpEstacao As New Computador
With cpServidor
    .nome = "Matriz"
    .Usuario = "sa"
    .senha = "sa"
End With

With cpEstacao
    .nome = "Matriz\central"
    .Usuario = "sa"
    .senha = "sa"
End With

RealizaSincronismoInicialNaEstacaoOffLine cpServidor, cpEstacao, "principal", "dinnamus_off"

sdjhsdjhs:
MsgBox Err.Description
Resume Next

End Sub
Function TopoScriptBanco(cNomeBanco As String, cNomeLogicoDados As String, cArquivoMDF As String, cNomeLogicoLOG As String, cArquivoLDF As String) As String
On Error GoTo skjskd

Dim cString As String

cString = "CREATE DATABASE [" & cNomeBanco & "]  ON (NAME = N'" & cNomeLogicoDados & "'," & _
"FileName = N'" & cArquivoMDF & "' ," & _
"SIZE = 5, FILEGROWTH = 10%)" & _
"LOG ON (NAME = N'" & cNomeLogicoLOG & "'," & _
"FileName = N'" & cArquivoLDF & "' , " & _
"SIZE = 5, FILEGROWTH = 10%)" & _
"Collate Latin1_General_CI_AS "

TopoScriptBanco = cString

Exit Function
skjskd:
MsgBox Err.Description

End Function


Function OFFLine_VerificarServidorCentral(cpComputador As Computador) As Boolean
On Error GoTo skdjsk

Dim srvServidor As New SQLDMO.SQLServer
 
DoEvents
srvServidor.Connect cpComputador.nome, cpComputador.Usuario, cpComputador.senha

OFFLine_VerificarServidorCentral = True

srvServidor.Close

Set srvServidor = Nothing

Exit Function
skdjsk:
 

End Function
Function OFFLine_SalvarConfiguracaoDBA(cUsuarioDBA As String, cSenhaDBA As String, cUsuarioDinnamuS As String, cSenhaDinnamus As String) As Boolean
On Error GoTo skdjsdkjs

CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1"
SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "LoginDBA", Trim(cUsuarioDBA)
SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "SenhaDBA", Trim(cSenhaDBA)
SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco", Trim("PRINCIPAL")


SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login", Trim(cUsuarioDinnamuS)
SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha", Trim(cSenhaDinnamus)
 


OFFLine_SalvarConfiguracaoDBA = True

Exit Function
skdjsdkjs:
MsgBox Err.Description & "-OFFLine_SalvarConfiguracaoDBA"
End Function

Function InicializaConexaoMaster_Principal(cNomeServidor As String, cUsuario As String, cSenha As String, cBanco As String) As Boolean
On Error GoTo dksjdsjk

Dim cStringConexaoPrincipal  As String
Dim cStringConexaoMaster  As String

If cBanco = "master" Then
    cStringConexaoMaster = "Provider=SQLOLEDB.1;Password=" & cSenha & ";Initial Catalog=master;Persist Security Info=True;User ID=" & cUsuario & ";Data Source=" & cNomeServidor
    cnConexaoMaster.CursorLocation = adUseClient
    cnConexaoMaster.Open cStringConexaoMaster
Else
    cStringConexaoPrincipal = "Provider=SQLOLEDB.1;Password=" & cSenha & ";Initial Catalog=principal;Persist Security Info=True;User ID=" & cUsuario & ";Data Source=" & cNomeServidor
    cnConexaoPrincipal.CursorLocation = adUseClient
    cnConexaoPrincipal.Open cStringConexaoPrincipal
End If

InicializaConexaoMaster_Principal = True

Exit Function
dksjdsjk:
MsgBox Err.Description & "-InicializaConexaoMaster_Principal"
Resume Next
End Function
Function FinalizaConexaoMasterPrincipal(Optional cBanco As String)
On Error GoTo sjdhsjh

If cBanco = "" Or cBanco = "principal" Then
   cnConexaoPrincipal.Close
   Set cnConexaoPrincipal = Nothing
End If

If cBanco = "" Or cBanco = "master" Then
   cnConexaoMaster.Close
   Set cnConexaoMaster = Nothing
End If

Exit Function
sjdhsjh:
MsgBox Err.Description & "-FinalizaConexaoMasterPrincipal"
End Function
Function ConfiguraServidorOFFLine(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, tsBanco As String, cUsuarioDBA As String, cSenhaDBA As String, bReconfigurar As Boolean) As Boolean
On Error GoTo dksjkdjsk

If Not InicializaConexaoMaster_Principal(tsNomeDoServidor, cUsuarioDBA, cSenhaDBA, "master") Then Exit Function

If Not InicializaConexaoMaster_Principal(tsNomeDoServidor, cUsuarioDBA, cSenhaDBA, "principal") Then
   cnConexaoMaster.Close
   Exit Function
End If

If bReconfigurar Then
   cnConexaoPrincipal.Execute "exec sp_revokedbaccess '" & tsLogim & "'"
   cnConexaoPrincipal.Execute "exec sp_droplogin  '" & tsLogim & "'"
End If
 
bRetorno = RegistraUSuarioOffline(tsLogim, tsSenha, "MASTER")

If bRetorno Then
   bRetorno = RegistraAcessoUsuarioOffline(tsNomeDoServidor, tsLogim, tsSenha, tsBanco, cUsuarioDBA, cSenhaDBA)
End If
   
FinalizaConexaoMasterPrincipal


ConfiguraServidorOFFLine = bRetorno
    
Exit Function
dksjkdjsk:
MsgBox Err.Description & "-ConfiguraServidorOFFLine"
 
End Function
 

Function RegistraUSuarioOffline(tsLogim As String, tsSenha As String, tsBanco As String) As Boolean
On Error GoTo kfjdkfjdk
Dim cStringConexaoMaster As String
cStringConexaoMaster = "Provider=SQLOLEDB.1;Password=" & cSenhaDBA & ";Initial Catalog=PRINCIPAL;Persist Security Info=True;User ID=" & cUsuarioDBA & ";Data Source=" & tsNomeDoServidor
DoEvents
If cnConexaoMaster.Execute("SELECT * FROM sysxlogins WHERE name = '" & tsLogim & "'").RecordCount = 0 Then
    
    MensagemStatus "- Usuário " & tsLogim & " não localizado.................................." & vbCrLf, True
    MensagemStatus "- Cadastrando Usuário " & tsLogim & "....................................." & vbCrLf
     
        cnConexaoMaster.Execute "sp_addlogin '" & tsLogim & "', '" & tsSenha & "', '" & tsBanco & "'"
    
Else
    DoEvents
    MensagemStatus "- Usuário " & tsLogim & " localizado....................................." & vbCrLf
End If

RegistraUSuarioOffline = True

Exit Function
kfjdkfjdk:
MsgBox Err.Description & "-RegistraUSuarioOffline"
 
End Function

Public Function RegistraAcessoUsuarioOffline(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, tsBanco As String, cUsuarioDBA As String, cSenhaDBA As String) As Boolean
On Error GoTo ErroConect
    
    Dim vLocal, vLocalBanco, vNomeCPU As String
    Dim vConsulta As Variant
    
    DoEvents
    MensagemStatus "- Localizando usuários do banco de Dados....................." & vbCrLf
    MensagemStatus "- Criando acessos ao usuário............................" & vbCrLf
    
    'VERIFICA SE O USUÁRIO DO SERVIDOR ESTA REGISTRADO NO PRINCIPAL
    If cnConexaoPrincipal.Execute("SELECT * FROM sysusers WHERE name = '" & tsLogim & "'").RecordCount = 0 Then
    
        'REGISTRA O USUÁRIO
        cnConexaoPrincipal.Execute "sp_grantdbaccess '" & tsLogim & "'"
            
    End If
    '-----
    If Not VerificaRegraDinnamuS() Then
       cnConexaoPrincipal.Execute "EXEC sp_addrole 'Usuario_DinnamuS'"
    End If
    DoEvents
    MensagemStatus "- Criando permissões do usuário..........................." & vbCrLf
    'ADCIONAS OS ACESSO DO USUÁRIO
    cnConexaoPrincipal.Execute "sp_addrolemember  'Usuario_DinnamuS', '" & tsLogim & "'"
    
    cnConexaoPrincipal.Execute "sp_addrolemember  'db_owner', '" & tsLogim & "'"
    
    'cnConexaoPrincipal.Execute "sp_addrolemember  'db_datareader', '" & tsLogim & "'"
    
    'cnConexaoPrincipal.Execute "sp_addrolemember  'db_datawriter', '" & tsLogim & "'"
    
    'cnConexaoPrincipal.Execute "sp_addrolemember  'db_backupoperator', '" & tsLogim & "'"
    
    'cnConexaoPrincipal.Execute "GRANT  EXECUTE  ON SP_AtualizaPreco TO " & tsLogim
    
    RegistraAcessoUsuarioOffline = True

Exit Function
ErroConect:
MsgBox Err.Description & " - RegistraUsuarioOFFLine", vbInformation
 
End Function
Function VerificaRegraDinnamuS() As Boolean
On Error GoTo skdjsdksjk

Dim cStringSQL As String

cStringSQL = "sp_helprolemember 'Usuario_DinnamuS'"

cnConexaoPrincipal.Execute cStringSQL

VerificaRegraDinnamuS = True
Exit Function
skdjsdksjk:
 

End Function


Function MensagemStatus(cMensagem As String, Optional bLimpaStatus As Boolean)
On Error GoTo sdkjsk

If bLimpaStatus Then
   SincInicial.txAndamento = ""
End If
DoEvents
SincInicial.txAndamento = SincInicial.txAndamento & cMensagem
SincInicial.txAndamento.SetFocus
SendKeys "^{end}"
Exit Function
sdkjsk:
MsgBox Err.Description
Resume Next

End Function

Function IniciarProgressBar(nValorMaximo As Long)
On Error Resume Next

SincInicial.pbProgresso.Max = nValorMaximo
SincInicial.pbProgresso.Value = 0

End Function
Function AtualizaProgressBar(nValor As Long)
On Error Resume Next

SincInicial.pbProgresso.Value = nValor

End Function

Function VerificaUsuarioDinnamus_OFFline() As String

On Error GoTo skdjsdksjk

Dim cStringSQL As String
Dim rstTMP As New ADODB.Recordset

cStringSQL = "sp_helprolemember 'Usuario_DinnamuS'"

Set rstTMP = cnConexaoPrincipal.Execute(cStringSQL)

VerificaUsuarioDinnamus_OFFline = rstTMP!membername

Exit Function
skdjsdksjk:

End Function
Function VerificarPastaServArquivo(cPastaServArq As String, cpComputador As Computador) As String
On Error GoTo skdjskdjsk
Dim cArquivoFaltando As String
Dim rstArquivosOFF As New ADODB.Recordset

Set rstArquivosOFF = cnConexaoPrincipal.Execute("select arquivo from DinnamuS_OFF_ArquivosComuns")
cPastaServArq = IIf(Right(cPastaServArq, 1) = "\", Left(cPastaServArq, Len(cPastaServArq) - 1), cPastaServArq)
With rstArquivosOFF
     If .RecordCount > 0 Then
        While Not .EOF
                
                  If UCase(Dir(cPastaServArq & "\" & !Arquivo)) <> UCase(!Arquivo) Then
                     cArquivoFaltando = cArquivoFaltando & !Arquivo & vbCrLf
                  End If
                  .MoveNext
        Wend
     End If
End With


VerificarPastaServArquivo = IIf(Len(Trim(cArquivoFaltando)) = 0, "OK", cArquivoFaltando)

Exit Function
skdjskdjsk:
MsgBox Err.Description & "-VerificarPastaServArquivo"

End Function

Function CopiaDeArquivosDoServArquivoDinnamus_a_RLD(cpServidor As Computador, cPastaServArquivo As String, cPastaRLD As String, vHwnd As String) As String
On Error GoTo ashdjhdj

Dim rstArquivosOFF As New ADODB.Recordset
Dim cArquivoFaltando As String
Set rstArquivosOFF = cnConexaoPrincipal.Execute("select arquivo from DinnamuS_OFF_ArquivosComuns")
cPastaRLD = IIf(Right(cPastaRLD, 1) = "\", Left(cPastaRLD, Len(cPastaRLD) - 1), cPastaRLD)
MensagemStatus "Iniciado copia de Arquivos do Modulo OFFLine" & vbCrLf, True

With rstArquivosOFF
     If .RecordCount > 0 Then
        IniciarProgressBar .RecordCount
        While Not .EOF
                
                  If UCase(Dir(cPastaServArquivo & "\" & !Arquivo)) = UCase(!Arquivo) Then
                     FileCopy cPastaServArquivo & "\" & !Arquivo, cPastaRLD & "\" & !Arquivo
                     MensagemStatus "Copiando " & !Arquivo & " ---> " & cPastaRLD & vbCrLf
                  Else
                     cArquivoFaltando = cArquivoFaltando & !Arquivo & vbCrLf
                  End If
                  AtualizaProgressBar .AbsolutePosition
                  .MoveNext
        Wend
     End If
End With
IniciarProgressBar 1

MensagemStatus "Copia dos arquivos finalizada com sucesso !!!", True

CopiaDeArquivosDoServArquivoDinnamus_a_RLD = cArquivoFaltando

Exit Function

ashdjhdj:
MsgBox Err.Description & "-CopiaDeArquivosDoServArquivoDinnamus_a_RLD"

 
End Function
Function InserirRelatorios()

InicializaConexaoMaster_Principal "matriz", "sa", "sa", "principal"

cArquivo = Dir("*.rpt")

 
While Len(Trim(cArquivo)) > 0
      cnConexaoPrincipal.Execute "insert into DinnamuS_OFF_ArquivosComuns (arquivo) values ('" & cArquivo & "')"
      cArquivo = Dir
Wend

cnConexaoPrincipal.Close
MsgBox "fim"
End Function

Function RDP_Atualizacao_RLD(cpServidor As Computador, cpEstacao As Computador, nLoja As Integer) As Boolean
On Error GoTo sdsdsjhdjsh
Dim cStringConexaoEstacao As String
Dim bRetorno As Boolean

cStringConexaoEstacao = "Provider=SQLOLEDB.1;Password=" & cpEstacao.senha & ";Initial Catalog=principal;Persist Security Info=True;User ID=" & cpEstacao.Usuario & ";Data Source=" & cpEstacao.nome

InicializaConexao cStringConexaoEstacao

InicializaConexaoMaster_Principal cpServidor.nome, cpServidor.Usuario, cpServidor.senha, "principal"

bRetorno = RDP_Processar_RLD(nLoja)

TerminaConexao Not bRetorno

FinalizaConexaoMasterPrincipal "principal"

RDP_Atualizacao_RLD = bRetorno

Exit Function
sdsdsjhdjsh:
MsgBox Err.Description & "-AtualizaRLD"

End Function
Function RDP_Processar_RLD(nLoja As Integer) As Boolean
On Error GoTo skdjskj


RDP_Processar_RLD = RDP_Percorre(RDP_Lista(), nLoja)


Exit Function
skdjskj:
MsgBox Err.Description & "-RDP_Processar_RLD"
End Function
Function RDP_Lista() As ADODB.Recordset
 On Error GoTo skdjsdks
 
 Set RDP_Lista = cnConexaoPrincipal.Execute("select rdp_detail.id_rdp_header,rdp_header.evento,rdp_header.data  , " & _
                            "rdp_detail.tabela,rdp_detail.id_registro from rdp_header " & _
                            "inner join rdp_detail on rdp_detail.id_rdp_header=rdp_header.id order by rdp_header.id")

 Exit Function
skdjsdks:
 MsgBox Err.Description & "-ListaRDP"
 
End Function
Function RDP_Percorre(rstRDP As ADODB.Recordset, nLoja As Integer) As Boolean
On Error GoTo DKFJDKJ

Dim cStringSQL As String
 
 With rstRDP
     If .RecordCount > 0 Then
        IniciarProgressBar .RecordCount
        MensagemStatus "Iniciando atualização do RLD...Aguarde" & vbCrLf, True
        .MoveFirst
        While Not .EOF
                  If !evento = 1 Then 'inclusao
                      cStringSQL = RDP_MontaStringInsert(RDP_MontaRecordSetOrigem(!id_registro, !tabela), !tabela, nLoja)
                  ElseIf !evento = 2 Then 'update
                         cStringSQL = RDP_MontaStringUpdate(RDP_MontaRecordSetOrigem(!id_registro, !tabela), !tabela, nLoja, RDP_NomeCampo_ChaveUnica(!tabela), !id_registro)
                  ElseIf !evento = 3 Then 'delete
                         cStringSQL = RDP_MontaStringDelete(!tabela, RDP_NomeCampo_ChaveUnica(!tabela), !id_registro)
                  End If
                  If Len(Trim(cStringSQL)) > 0 Then
                     If !evento = 1 Then
                        If Not RDP_CampoIdentity_Ativado(!tabela, True) Then Exit Function
                     End If
                     
                     If Not RDP_ExecutaSQL_RLD(cStringSQL) Then Exit Function
                     
                     If !evento = 1 Then
                        If Not RDP_CampoIdentity_Ativado(!tabela, False) Then Exit Function
                     End If
                  End If
                  
                  AtualizaProgressBar .AbsolutePosition
                  .MoveNext
        Wend
        MensagemStatus "Atualização do RLD finalizado." & vbCrLf
     End If
End With

RDP_Percorre = True

Exit Function
DKFJDKJ:
MsgBox Err.Description & "-RDP_Percorre"

End Function
Function RDP_CampoIdentity_Ativado(cTabela As String, bSituacao As Boolean) As Boolean
On Error GoTo skdjskdjsk


cnConexaoUniversal.Execute "SET IDENTITY_INSERT " & cTabela & IIf(bSituacao, " On", " off")

RDP_CampoIdentity_Ativado = True

Exit Function
skdjskdjsk:
MsgBox Err.Description & "-RDP_CampoIdentity_Ativado"

End Function
Function RDP_ExecutaSQL_RLD(cStringSQL As String) As Boolean
On Error GoTo dmsdksj

cnConexaoUniversal.Execute cStringSQL

RDP_ExecutaSQL_RLD = True

Exit Function
dmsdksj:
MsgBox Err.Description & "-RPD_ExecutaSQL_RLD"


End Function
Function RDP_MontaRecordSetOrigem(nIdRegistro As Long, cNomeTabela As String) As ADODB.Recordset
On Error GoTo skdjskdjsk

Dim cNomeChaveUnica As String

cNomeChaveUnica = RDP_NomeCampo_ChaveUnica(cNomeTabela)

Set RDP_MontaRecordSetOrigem = cnConexaoPrincipal.Execute("select * from " & cNomeTabela & " where " & cNomeChaveUnica & "=" & nIdRegistro)

Exit Function
skdjskdjsk:
MsgBox Err.Description & "-RPD_MontaRecordSetOrigem"

End Function
Function RDP_NomeCampo_ChaveUnica(cNomeTabela As String) As String
On Error GoTo kdsjdhsj

Dim rstListaCampo As New ADODB.Recordset
 
Set rstListaCampo = RDP_ListaCamposTabela(cNomeTabela)

With rstListaCampo
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "campoid=1"
        If Not .EOF Then
           RDP_NomeCampo_ChaveUnica = !campo
        End If
     End If
End With


Exit Function
kdsjdhsj:
MsgBox Err.Description & "-RDP_NomeCampo_ChaveUnica"
 
End Function
Function RDP_MontaStringDelete(cNomeTabelaDelete As String, cCampoChave As String, nIdRegistro As Long) As String
On Error GoTo kjdfdjkk

Dim cStringDelete As String

cStringDelete = "delete from " & cNomeTabelaDelete & " where " & cCampoChave & "=" & nIdRegistro

RDP_MontaStringDelete = cStringDelete

Exit Function
kjdfdjkk:
MsgBox Err.Description & "-RPD_MontaStringDelete"
End Function
Function RDP_MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLojaRecepcao As Integer) As String
On Error GoTo dsdskds
If rstOrigemDosDados.RecordCount > 0 Then
    Dim cStringInsert1 As String
    Dim cStringInsert2 As String
    Dim cStringInsert3 As String
    
     
    
    cStringInsert1 = "insert into " & cNomeTabelaInsert
    Dim cCampo As String
    
    For i = 0 To rstOrigemDosDados.Fields.Count - 1
          
          If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert) Then
                cStringInsert2 = cStringInsert2 & rstOrigemDosDados.Fields(i).Name
               
                If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
                   rstOrigemDosDados.Fields(i).Type = adChar Or _
                   rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
                   rstOrigemDosDados.Fields(i).Type = adDate Or _
                   rstOrigemDosDados.Fields(i).Type = adDBDate Or _
                   rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                   rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
                   rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                   rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
                   If rstOrigemDosDados.Fields(i).Type = 135 Then
                      cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
                   Else
                      cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
                   End If
                Else
                   If UCase(rstOrigemDosDados.Fields(i).Name) = "LOJA" Then
                      cCampo = nLojaRecepcao
                   Else
                      If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                         cCampo = "Null"
                      Else
                         If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                            cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                         Else
                            If rstOrigemDosDados.Fields(i).Type = adCurrency Then 'troca a (,) pelo (.)
                               cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                            Else
                               cCampo = rstOrigemDosDados.Fields(i).Value
                            End If
                         End If
                      End If
                   End If
                End If
                cStringInsert3 = cStringInsert3 & cCampo
                If i < rstOrigemDosDados.Fields.Count - 1 Then ' colocar o separadores
                    cStringInsert2 = cStringInsert2 & ","
                    cStringInsert3 = cStringInsert3 & ","
                End If
          End If
                          
                
    
    Next
    
    If Right(Trim(cStringInsert2), 1) = "," Then
       cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
    End If
    If Right(Trim(cStringInsert3), 1) = "," Then
       cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
    End If
    
    
    RDP_MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

End If


Exit Function

dsdskds:
MsgBox Err.Description & "-RPD_MontaStringInsert"
 

End Function
Function RDP_MontaStringUpdate(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLoja As Integer, cNomeChaveUnica As String, nValorChaveUnica As Long) As String
On Error GoTo dsdskds
If rstOrigemDosDados.RecordCount > 0 Then
    Dim cStringInsert1 As String
    Dim cStringInsert2 As String
    Dim cStringInsert3 As String
    Dim cCampo As String
     
    
    
    
    For i = 0 To rstOrigemDosDados.Fields.Count - 1
        If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert) Then
             cStringInsert2 = rstOrigemDosDados.Fields(i).Name
             If rstOrigemDosDados.Fields(i).Name <> cNomeChaveUnica Then    ' Campo auto-incrementavel
               If UCase(rstOrigemDosDados.Fields(i).Name) <> "LOJA" Then
                    If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
                       rstOrigemDosDados.Fields(i).Type = adChar Or _
                       rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
                       rstOrigemDosDados.Fields(i).Type = adDate Or _
                       rstOrigemDosDados.Fields(i).Type = adDBDate Or _
                       rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                       rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
                       rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                       rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
                       If rstOrigemDosDados.Fields(i).Type = 135 Then
                          cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
                       Else
                          cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
                       End If
                    Else
                      
                            If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                               cCampo = "Null"
                            Else
                               If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                                  cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                               ElseIf rstOrigemDosDados.Fields(i).Type = adCurrency Then
                                     cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                               Else
                                   cCampo = rstOrigemDosDados.Fields(i).Value
                               End If
                            End If
                     
                    End If
                                
                    'cStringInsert3 = cStringInsert3 & cCampo
                     cStringInsert1 = cStringInsert1 & cStringInsert2 & "=" & cCampo & IIf(i <> rstOrigemDosDados.Fields.Count - 1, ",", "") ' colocar o separadores
              End If
            End If
        End If
                
    
    Next
    
    If Right(Trim(cStringInsert1), 1) = "," Then
       cStringInsert1 = Left(cStringInsert1, Len(cStringInsert1) - 1)
    End If
    
    
    RDP_MontaStringUpdate = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "=" & nValorChaveUnica
 
End If


Exit Function

dsdskds:
MsgBox Err.Description & "-RDP_MontaStringUpdate"
 

End Function


Function TrataExcessaoCampo(fldCampo As ADODB.Field, cNomeTabelaCampo As String) As Boolean
On Error GoTo sdhsj


If fldCampo.Type = adGUID Or _
   fldCampo.Type = 205 Or _
   UCase(fldCampo.Properties(1).Value) <> UCase(cNomeTabelaCampo) Then
   TrataExcessaoCampo = False
   Exit Function
End If
 

TrataExcessaoCampo = True
Exit Function
sdhsj:
MsgBox Err.Description

End Function



Function RDP_ListaCamposTabela(cNomeTabelas As String) As ADODB.Recordset
On Error GoTo sdjskj

Dim cStringSQL As String
cStringSQL = "select sysobjects.name Tabela, syscolumns.name  Campo, systypes.name Tipo," & _
             " Case when " & _
             " systypes.status =2 then " & _
             " case when syscolumns.xusertype=231 then syscolumns.length/2 " & _
             "Else  syscolumns.length End " & _
             "else 0 " & _
             "End " & _
             "tamanho, syscolumns.colstat CampoID " & _
             "From sysobjects " & _
             "inner join syscolumns on syscolumns.id=sysobjects.id " & _
             "inner join systypes  on systypes.xusertype = syscolumns.xusertype " & _
             "where sysobjects.xtype='U' and sysobjects.name='" & cNomeTabelas & "'" & _
             "order by colorder "

Set RDP_ListaCamposTabela = cnConexaoPrincipal.Execute(cStringSQL)

Exit Function
sdjskj:
MsgBox Err.Description & "-RDP_ListaCamposTabela"


End Function


