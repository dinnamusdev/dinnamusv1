Attribute VB_Name = "Editor_VB"
Public sServidorSQL_BaseProducao As New DAO_DinnamuS.ServidorSQL
Public sServidorSQL_Editor As New DAO_DinnamuS.ServidorSQL
Private rstEditores As ADODB.Recordset
Function InicializarConexaoEditor() As Boolean
On Error GoTo kfjdkj

With sServidorSQL_Editor
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "HOST")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "USUARIO")
    .Senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "SENHA")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "BANCO")
End With
With sServidorSQL_BaseProducao
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG\", "Serv1")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1\", "Banco")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")
    .Senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha")
   
End With

If Not dDao_Editor.InicializaConexao(sServidorSQL_Editor) Then
   MsgBox dDao_Editor.MensagemErro, vbExclamation
Else
   InicializarConexaoEditor = True
End If

Exit Function
kfjdkj:
MensagemAoUsuario Err.Description, "Erro"
End Function

Public Function Editores() As ADODB.Recordset
On Error GoTo kjdkfjk

Set rstEditores = dDao_Editor.GerarResultSet("select * from Sincronismo_Editor")

Set Editores = rstEditores

Exit Function

kjdkfjk:
MensagemAoUsuario Err.Description, "Erro"
End Function

Public Function Editor_PastaBase() As String
On Error GoTo skjsdkjs


Editor_PastaBase = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "PASTA_BASE")


Exit Function
skjsdkjs:
MsgBox Err.Description

End Function

Public Function Editor_VerificarParametrosDoEditor() As Boolean
On Error GoTo skjsdkjs

Dim cPastaBase As String
With sServidorSQL_Editor
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "HOST")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "BANCO")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "USUARIO")
    .Senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "SENHA")
    cPastaBase = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "PASTA_BASE")
    If Len(Trim(.Host)) = 0 Or Len(Trim(.Banco)) = 0 Or Len(Trim(.Usuario)) = 0 Or Len(Trim(.Senha)) = 0 Or Len(Trim(cPastaBase)) = 0 Then
        Exit Function
    End If
End With

Editor_VerificarParametrosDoEditor = True


Exit Function
skjsdkjs:
MsgBox Err.Description

End Function


Public Function Editor_Configurar(sServidorSQL As ServidorSQL, cPastaBase As String) As Boolean
On Error GoTo skjsdkjs

Dim dDaoTmp As New DAO_DinnamuS.DAO_Generico
Dim cNomeBancoPadrao  As String
cNomeBancoPadrao = sServidorSQL.Banco

sServidorSQL.Banco = "master"
If Not dDaoTmp.InicializaConexao(sServidorSQL) Then
   MsgBox dDaoTmp.MensagemErro
   Exit Function
End If
sServidorSQL.Banco = cNomeBancoPadrao

If Not Editor_Configurar_AtacharBancoEditor(dDaoTmp, cPastaBase) Then
   MsgBox "Não foi possível conectar o banco do editor", vbExclamation
   Exit Function
End If

With sServidorSQL
    
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM"
    
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR"
    
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "HOST", .Host) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "BANCO", .Banco) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "USUARIO", .Usuario) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "SENHA", .Senha) Then Exit Function
    If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\EDITOR", "PASTA_BASE", cPastaBase) Then Exit Function
End With

Editor_Configurar = True


Exit Function
skjsdkjs:
MsgBox Err.Description
End Function



Public Function Editor_Configurar_AtacharBancoEditor(dDaoServidorEditorConfigurar As DAO_DinnamuS.DAO_Generico, cPastaBase As String) As Boolean
On Error GoTo skjsdkjs
Dim cString As String
Dim bRetorno As Boolean
If dDaoServidorEditorConfigurar.GerarResultSet("select 1 from master.dbo.sysdatabases where name='Sincronismo_Editor'").RecordCount = 0 Then
    If Not Atachar_Banco("Sincronismo_Editor", "Sincronismo_Editor.mdf", "Sincronismo_Editor_Log.ldf", cPastaBase, dDaoServidorEditorConfigurar) Then
       MensagemAoUsuario dDaoServidorEditorConfigurar.MensagemErro
    Else
       bRetorno = True
    End If
Else
    bRetorno = True
End If

Editor_Configurar_AtacharBancoEditor = bRetorno

Exit Function
skjsdkjs:
MsgBox Err.Description
End Function


Function Editor_InicializarArquivoConfiguracao() As Boolean
On Error GoTo sdkjskj


cNomeBancoEditor = LerArquivoConfiguracaoEditor("Config.Repositorio.Banco")

If Len(Trim(cNomeBancoEditor)) = 0 Then Exit Function

Editor_InicializarArquivoConfiguracao = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Function Editor_CriarArquivoConfiguracao(cNomeBanco As String) As Boolean
On Error GoTo sdkjskj

Dim nIdArquivo As Integer
nIdArquivo = CriarArquivo("Editor.Config.txt")
If GravaLinhaNoArquivo(nIdArquivo, "Config.Repositorio.Banco=" & cNomeBanco & vbCrLf) Then
   Editor_CriarArquivoConfiguracao = True
End If
Close #nIdArquivo

Exit Function
sdkjskj:
MsgBox Err.Description
End Function


Public Function Editor_ManutencaoBase() As Boolean
On Error GoTo dkfjdk

Dim bRetorno As Boolean
bRetorno = Editor_ManutencaoBase_VerificarSituacaoAssinantes()
If Not bRetorno Then
   MensagemAoUsuario "Foi identificado que pelo menos um assinante possui transações não sincronizadas"
   Exit Function
End If
MensagemAoUsuario "Iniciando manutenção na base de produção...Aguarde"
bRetorno = Editor_ManutencaoBase_ExcluirRegistros(sServidorSQL_BaseProducao)
If Not bRetorno Then
   MensagemAoUsuario "Falha manutenção na base da produção"
   Exit Function
End If

Editor_ManutencaoBase = bRetorno

Exit Function
dkfjdk:
MsgBox Err.Description
End Function



Public Function Editor_ManutencaoBase_VerificarSituacaoAssinantes() As Boolean
On Error GoTo dkfjdk

Dim rstAssinanteManutencao As ADODB.Recordset
Dim rAssinante As ADODB.Record
Dim nUltimaTransacaoRepositorio As Long

nUltimaTransacaoRepositorio = Repositorio_UltimaTransacao()
Set rstAssinanteManutencao = Assinantes
With rstAssinanteManutencao
     While Not .EOF
         If !UltimaTransacaoConfirmada <> !UltimaTransacaoEnviada Then
           Exit Function
         End If
         .MoveNext
     Wend
End With

Set rstAssinanteManutencao = Nothing

Editor_ManutencaoBase_VerificarSituacaoAssinantes = True

Exit Function
dkfjdk:
MsgBox Err.Description
End Function


Public Function Editor_ManutencaoBase_ExcluirRegistros(sServidorProducaoManutencao As ServidorSQL) As Boolean
On Error GoTo dkfjdk

Dim bRetorno As Boolean
Dim dDaoProducao_ExcluirRegistros As New DAO_DinnamuS.DAO_Generico
Dim rstTabelaEmManutencao As ADODB.Recordset
Set rstTabelaEmManutencao = Editor_ManutencaoBase_ListaTabelasParaManutencao()


With dDaoProducao_ExcluirRegistros
     If .InicializaConexao(sServidorProducaoManutencao, 9999) Then
        'Desativando os gatilhos
        MensagemAoUsuario sServidorProducaoManutencao.Host & " - " & sServidorProducaoManutencao.Banco
        MensagemAoUsuario "Desativando gatilhos...Aguarde"
        With rstTabelaEmManutencao
             If .RecordCount > 0 Then
                .MoveFirst
                
                While Not .EOF
                          If Not Editor_ManutencaoBase_Ativa_DesativarTrigger(dDaoProducao_ExcluirRegistros, !nometabela, False) Then Exit Function
                          .MoveNext
                Wend
             Else
                Exit Function
             End If
        End With
        MensagemAoUsuario "Gatilhos desativados com sucesso"
        
        ' Processar manutenção
        .IniciarTransacao
        bRetorno = Editor_ManutencaoBase_ExcluirRegistros_Acao(dDaoProducao_ExcluirRegistros, IIf(IsNull(rstEditores!DiasManutencao), 0, rstEditores!DiasManutencao))
        If bRetorno Then
           .ConfirmarTransacao
        Else
           .DesfazerTransacao
        End If
        
        'Reativando os gatilhos
        With rstTabelaEmManutencao
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          If Not Editor_ManutencaoBase_Ativa_DesativarTrigger(dDaoProducao_ExcluirRegistros, !nometabela, True) Then Exit Function
                          .MoveNext
                Wend
             Else
                Exit Function
             End If
        End With
        MensagemAoUsuario "Gatilhos reativados com sucesso"
        
        
        MensagemAoUsuario "Iniciando compactação da base...aguarde"
        
        
        If Editor_ManutencaoBase_CompactarBase(dDaoProducao_ExcluirRegistros, sServidorProducaoManutencao.Banco) Then
           MensagemAoUsuario "Compactação realizada com sucesso"
        Else
            MensagemAoUsuario "Não foi possível realizar a Compactação"
        End If
        
     End If
End With

dDaoProducao_ExcluirRegistros.TerminaConexao

Set dDaoProducao_ExcluirRegistros = Nothing

Editor_ManutencaoBase_ExcluirRegistros = bRetorno

Exit Function
dkfjdk:
MsgBox Err.Description
Resume Next
End Function
Public Function Editor_ManutencaoBase_ExcluirRegistros_Acao(dDaoServidorExclusao As DAO_DinnamuS.DAO_Generico, nDiasManutencao As Integer) As Boolean
On Error GoTo dkfjdk

Dim bRetorno As Boolean

MensagemAoUsuario "Iniciando procedimento de manutenção...Aguarde"

bRetorno = Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas(dDaoServidorExclusao, nDiasManutencao)
If bRetorno Then
   MensagemAoUsuario "Manutenção realizada com sucesso"
Else
   MensagemAoUsuario "Não foi possível realizada Manutenção"
End If

MensagemAoUsuario "Reativando gatilhos...Aguarde"


Editor_ManutencaoBase_ExcluirRegistros_Acao = bRetorno

Exit Function
dkfjdk:
MsgBox Err.Description
End Function
Public Function Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas(dDaoServidorExclusao As DAO_DinnamuS.DAO_Generico, nDiasManutencao As Integer) As Boolean
On Error GoTo sdkjsjdsk

Dim cStringSQL As String

If Not Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas_Venda(dDaoServidorExclusao, nDiasManutencao) Then Exit Function

Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas = True

Exit Function
sdkjsjdsk:
MsgBox Err.Description

End Function
Public Function Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas_Venda(dDaoServidorExclusao As DAO_DinnamuS.DAO_Generico, nDiasManutencao As Integer) As Boolean
On Error GoTo sdkjsjdsk

Dim cStringSQL As String
Dim rstTmp_Aberturas As ADODB.Recordset
cStringSQL = "SELECT CONTROLECX FROM ABRIRCAIXA WHERE datediff(d,data,getdate()) >=" & nDiasManutencao & " GROUP BY CONTROLECX"

Set rstTmp_Aberturas = dDaoServidorExclusao.GerarResultSet(cStringSQL)
With rstTmp_Aberturas
     If .RecordCount > 0 Then
        .MoveFirst
        InicializaBarra .RecordCount
        While Not .EOF
                    DoEvents
                    AtualizaBarra .AbsolutePosition
                                                                        
                   '/ MensagemAoUsuario "Processando Movimento " & .AbsolutePosition & "/" & .RecordCount
                   MensagemAoUsuario "Dadosmoviestoque"
                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM DADOSMOVIESTOQUE WHERE CODIGOVENDA IN (SELECT CODIGO FROM DADOSORC WHERE CONTROLECX='" & !Controlecx & "')") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    

                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM ARECEBER WHERE TITULO IN (SELECT '' + CAST(CODIGO AS VARCHAR(20)) + '' FROM DADOSORC WHERE CONTROLECX='" & !Controlecx & "')") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    
                    
                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM CHEQUES WHERE NUMERO IN (SELECT '' + CAST(CODIGO AS VARCHAR(20)) + '' FROM DADOSORC WHERE CONTROLECX='" & !Controlecx & "')") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    
                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM VENDASCARTAO WHERE  DOC IN (SELECT '' + CAST(CODIGO AS VARCHAR(20)) + '' FROM DADOSORC WHERE CONTROLECX='" & !Controlecx & "')") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    
                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM SALDOCAIXA WHERE CONTROLECX='" & !Controlecx & "'") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    
                    If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM DADOSORC WHERE CONTROLECX='" & !Controlecx & "'") Then
                       MensagemAoUsuario dDaoServidorExclusao.MensagemErro
                       Exit Function
                    End If
                    
                    
                    
                   .MoveNext
        Wend
        ResetaBarra
     End If
     
     MensagemAoUsuario "Realizando manutenção das tabelas bases...aguarde"
     InicializaBarra 3
    
     If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM ABRIRCAIXA WHERE datediff(d,data,getdate()) >=" & nDiasManutencao) Then Exit Function
     AtualizaBarra 1
    
     If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM DADOSORC WHERE ISNULL(RECEBIDO,'N')='N' AND datediff(d,data,getdate()) >=" & nDiasManutencao) Then Exit Function
     AtualizaBarra 2
    
     If Not dDaoServidorExclusao.ExecutarSQL("DELETE FROM DADOSMOVIESTOQUE WHERE datediff(d,data,getdate()) >=" & nDiasManutencao) Then Exit Function
     AtualizaBarra 3
    
     MensagemAoUsuario "Manutenção das tabelas bases realizada com sucesso"
    
     ResetaBarra
End With

Set rstTmp_Aberturas = Nothing


Editor_ManutencaoBase_ExcluirRegistros_LimparTabelas_Venda = True

Exit Function
sdkjsjdsk:
MsgBox Err.Description

End Function

Public Function Editor_ManutencaoBase_ListaTabelasParaManutencao() As ADODB.Recordset
On Error GoTo dkfjdk

Set Editor_ManutencaoBase_ListaTabelasParaManutencao = dDao_Editor.GerarResultSet("select * from Sincronismo_ManutencaoBaseProducao")

Exit Function
dkfjdk:
MsgBox Err.Description
End Function

Public Function Editor_ManutencaoBase_Ativa_DesativarTrigger(dDaoBaseProducaoManutencao As DAO_DinnamuS.DAO_Generico, cNomeTabela As String, bStatus As Boolean) As Boolean
On Error GoTo dkfjdk
Dim cStringSQL As String

cStringSQL = "ALTER TABLE " & cNomeTabela & IIf(bStatus, " ENABLE ", " DISABLE ") & " TRIGGER Gatilho_Exclusao_" & cNomeTabela

If Not dDaoBaseProducaoManutencao.ExecutarSQL(cStringSQL) Then
   MensagemAoUsuario dDaoBaseProducaoManutencao.MensagemErro
   Exit Function
End If

Editor_ManutencaoBase_Ativa_DesativarTrigger = True

Exit Function
dkfjdk:
MsgBox Err.Description

End Function



Public Function Editor_ManutencaoBase_CompactarBase(dDaoServidorExclusao As DAO_DinnamuS.DAO_Generico, cNomeBanco As String) As Boolean
On Error GoTo dkfjdk


Editor_ManutencaoBase_CompactarBase = dDaoServidorExclusao.ExecutarSQL("DBCC SHRINKDATABASE (" & cNomeBanco & ", 10)")


Exit Function
dkfjdk:
MsgBox Err.Description
End Function


