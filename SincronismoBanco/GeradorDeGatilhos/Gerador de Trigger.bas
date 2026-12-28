Attribute VB_Name = "Module2"
Dim sServidorSQL_BaseProducao As New DAO_DinnamuS.ServidorSQL
Public Const cNomeRepositorio  As String = "Sincronismo_Editor"
Public cMensagemErro As String
Public Function GerarTrigger(cNomeBanco As String, clListaTabelas As Collection, bGerarInsert As Boolean, bGerarUpdate As Boolean, bGerarDelete As Boolean, bCriarGatilho As Boolean, cNomeBancoRepositorio As String) As Boolean
On Error GoTo kdjskj

Dim bRetorno As Boolean
Dim cNomeChavePrimaria As String
Dim cNomeTabela As String
Dim i As Integer
bRetorno = True ' ja tem o sim vai atras do não

frmPrincipal.InicializaProgressBar clListaTabelas.Count

For i = 1 To clListaTabelas.Count
    frmPrincipal.AtualizaProgressBarra CInt(i)
    cNomeTabela = CStr(clListaTabelas(i))
    If bCriarGatilho Then
       
       cNomeChavePrimaria = ObterChavePrimariaTabela(cNomeTabela)
       If Len(Trim(cNomeChavePrimaria)) = 0 Then
          cMensagemErro = "A tabela " & cNomeTabela & " não possui uma chaveprimaria"
          Exit Function
       End If
       If Not IncluirTabelaNaListaDeTabelasDoSincronismo(cNomeTabela, cNomeChavePrimaria, cNomeBancoRepositorio) Then
          cMensagemErro = "Não foi possível incluir a tabela " & cNomeTabela & " na lista de tabelas do sincronismo"
          Exit Function
       End If
       
       If bGerarInsert Then
          If Not GerarTrigger_Insert(cNomeBanco, cNomeTabela, cNomeChavePrimaria, cNomeBancoRepositorio) Then
             cMensagemErro = "Não foi possível gerar o Gatilho de inclusão " & cNomeTabela
             Exit Function
           End If
       End If
       
       If bGerarDelete Then
          If Not GerarTrigger_Delete(cNomeBanco, cNomeTabela, cNomeChavePrimaria, cNomeBancoRepositorio) Then
             cMensagemErro = "Não foi possível gerar o Gatilho de Exclusão " & cNomeTabela
             Exit Function
           End If
       End If
       
       If bGerarUpdate Then
          If Not GerarTrigger_Update(cNomeBanco, cNomeTabela, cNomeChavePrimaria, cNomeBancoRepositorio) Then
             cMensagemErro = "Não foi possível gerar o Gatilho de Exclusão " & cNomeTabela
             Exit Function
           End If
       End If
       
       
    Else
        If bGerarInsert Then
           If ExisteTrigger(cNomeBanco, cNomeTabela, "Inclusao") Then
              If Not ExcluirTrigger(cNomeTabela, "Inclusao") Then
                 cMensagemErro = "Não foi possível excluir a trigger de Inclusao da tabela" & cNomeTabela
                 Exit Function
              End If
           End If
         End If
         
         If bGerarUpdate Then
           If ExisteTrigger(cNomeBanco, cNomeTabela, "Atualizacao") Then
              If Not ExcluirTrigger(cNomeTabela, "Atualizacao") Then
                 cMensagemErro = "Não foi possível excluir a trigger de Atualização da tabela" & cNomeTabela
                 Exit Function
              End If
           End If
         End If
         
         If bGerarDelete Then
           If ExisteTrigger(cNomeBanco, cNomeTabela, "Exclusao") Then
              If Not ExcluirTrigger(cNomeTabela, "Exclusao") Then
                 cMensagemErro = "Não foi possível excluir a trigger de exclusão da tabela" & cNomeTabela
                 Exit Function
               End If
           End If
         End If
         
    End If

Next

GerarTrigger = bRetorno

Exit Function
kdjskj:
MsgBox Err.Description


End Function
Private Function GerarTrigger_Update(cNomeBanco As String, cNomeTabela As String, cNomeChavePrimaria As String, cNomeBancoRepositorio As String) As Boolean
On Error GoTo skdjkdjk

Dim cTriggerAtual As String

cTriggerAtual = Replace(Replace(Replace(LerArquivo("gatilho_atualizacao.gid"), "?Tabela?", cNomeTabela), "?ChavePrimaria?", cNomeChavePrimaria), "?Repositorio?", cNomeBancoRepositorio)

If ExisteTrigger(cNomeBanco, cNomeTabela, "Atualizacao") Then
   cTriggerAtual = Replace(cTriggerAtual, "CREATE TRIGGER", "ALTER TRIGGER")
End If

GerarTrigger_Update = dDaoDinnamus.ExecutarSQL(cTriggerAtual)

Exit Function
skdjkdjk:
MsgBox Err.Description
End Function

Private Function GerarTrigger_Insert(cNomeBanco As String, cNomeTabela As String, cNomeChavePrimaria As String, cNomeBancoRepositorio As String) As Boolean
On Error GoTo skdjkdjk

Dim cTriggerInc As String

cTriggerInc = Replace(Replace(Replace(LerArquivo("gatilho_inclusao.gid"), "?Tabela?", cNomeTabela), "?ChavePrimaria?", cNomeChavePrimaria), "?Repositorio?", cNomeBancoRepositorio)

If ExisteTrigger(cNomeBanco, cNomeTabela, "Inclusao") Then
   cTriggerInc = Replace(cTriggerInc, "CREATE TRIGGER", "ALTER TRIGGER")
End If

GerarTrigger_Insert = dDaoDinnamus.ExecutarSQL(cTriggerInc)

Exit Function
skdjkdjk:
MsgBox Err.Description
End Function
Private Function GerarTrigger_Delete(cNomeBanco As String, cNomeTabela As String, cNomeChavePrimaria As String, cNomeBancoRepositorio As String) As Boolean
On Error GoTo skdjkdjk

Dim cTriggerDel As String

cTriggerDel = Replace(Replace(Replace(LerArquivo("gatilho_delete.gid"), "?Tabela?", cNomeTabela), "?ChavePrimaria?", cNomeChavePrimaria), "?Repositorio?", cNomeBancoRepositorio)

If ExisteTrigger(cNomeBanco, cNomeTabela, "Exclusao") Then
   cTriggerDel = Replace(cTriggerDel, "CREATE TRIGGER", "ALTER TRIGGER")
End If

GerarTrigger_Delete = dDaoDinnamus.ExecutarSQL(cTriggerDel)

Exit Function
skdjkdjk:
MsgBox Err.Description
End Function


Private Function ObterChavePrimariaTabela(cNomeTabela As String) As String
On Error GoTo skjskds
Dim rstTmp As ADODB.Recordset
Dim cNomeChavePrimaria As String
Dim cStringSQL As String

cStringSQL = " select   syscol.name " & _
            " from sysindexes sysind " & _
            " inner join sysobjects sysob " & _
            " on sysob.id=sysind.id " & _
            " inner join sysindexkeys sysindkey " & _
            " on sysindkey.id = sysob.id and sysindkey.indid=sysind.indid " & _
            " inner join syscolumns syscol " & _
            " on syscol.colid=sysindkey.colid  and syscol.id=sysob.id " & _
            " where sysob.name='" & cNomeTabela & "' and sysind.indid=1"

Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)

If rstTmp.RecordCount > 0 Then
   ObterChavePrimariaTabela = rstTmp!Name
End If

Exit Function
skjskds:
MsgBox Err.Description
End Function

Public Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form, Optional bNaoIncluirQuebraDeLinha As Boolean) As String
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
              frmForm.status_leitura = aNomeArquivoSemCaminho(UBound(aNomeArquivoSemCaminho)) & " -Aguarde..." & Trim(CStr(Round((100 * nTotalLido) / nTamanhoArquivo, 0))) & "%"
            End If
     
            cConteudoDoArquivo = cConteudoDoArquivo & cLetra & IIf(Not bNaoIncluirQuebraDeLinha, Chr(10) & Chr(13), "")
            
            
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


Private Function ExisteTrigger(cNomeBanco As String, cNomeTabela As String, cTipoTrigger As String) As Boolean
On Error GoTo kfjdkfdjk
Dim bRetorno As Boolean
Dim rstTmp As ADODB.Recordset
Dim cNomeTrigger As String

cNomeTrigger = GerarNomeTrigger(cNomeTabela, cTipoTrigger)

Set rstTmp = dDaoDinnamus.GerarResultSet("select 1 from " & cNomeBanco & "..sysobjects where xtype='TR' and name='" & cNomeTrigger & "'")

If rstTmp.RecordCount > 0 Then bRetorno = True

ExisteTrigger = bRetorno

Exit Function
kfjdkfdjk:
MsgBox Err.Description
End Function


Function ExcluirTrigger(cNomeTabela As String, cTipoTrigger As String) As Boolean
On erroro GoTo ksdjsjkk

ExcluirTrigger = dDaoDinnamus.ExecutarSQL("drop trigger " & GerarNomeTrigger(cNomeTabela, cTipoTrigger))

Exit Function
ksdjsjkk:
MsgBox Err.Description
End Function

Private Function GerarNomeTrigger(cNomeTabela As String, cTipoTrigger As String) As String
On Error GoTo skskdjk


GerarNomeTrigger = "Gatilho_" & cTipoTrigger & "_" & cNomeTabela


Exit Function
skskdjk:
MsgBox Err.Description
End Function

 
Private Function MontaListaCamposTrigger(cNomeTabela As String) As String
On Error GoTo kjdskdjks

Dim cListaCampos As String
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("SELECT column_name , data_type, ordinal_position from INFORMATION_SCHEMA.columns where table_name='" & cNomeTabela & "' and not data_type in ('text','ntext','image','uniqueidentifier')")
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If Len(Trim(cListaCampos)) > 0 Then cListaCampos = cListaCampos & ","
                  
                  cListaCampos = cListaCampos & !column_name
                  .MoveNext
                  
        Wend
     End If
End With

MontaListaCamposTrigger = cListaCampos


Exit Function
kjdskdjks:
MsgBox Err.Description
End Function


Function IncluirTabelaNaListaDeTabelasDoSincronismo(cNomeTabela As String, cNomeChavePrimaria As String, cNomeBancoRepositorio As String) As Boolean

On Error GoTo kdjkfjdk

If dDaoDinnamus.GerarResultSet("select 1 from " & cNomeBancoRepositorio & "..Sincronismo_Tabelas where NomeTabela='" & cNomeTabela & "'").RecordCount = 0 Then
   dDaoDinnamus.ExecutarSQL ("insert into " & cNomeBancoRepositorio & "..Sincronismo_Tabelas(NomeTabela,ChavePrimaria) values ('" & cNomeTabela & "','" & cNomeChavePrimaria & "')")
End If

IncluirTabelaNaListaDeTabelasDoSincronismo = True

Exit Function
kdjkfjdk:
MsgBox Err.Description
End Function


Function InicializarConexao() As Boolean
On Error GoTo kfjdkj

With sServidorSQL_BaseProducao
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG\", "Serv1")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1\", "Banco")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")
    .Senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha")
   
End With

If Not dDaoDinnamus.InicializaConexao(sServidorSQL_BaseProducao) Then
   MsgBox dDaoDinnamus.MensagemErro, vbExclamation
Else
   InicializarConexao = True
End If

Exit Function
kfjdkj:
MsgBox Err.Description, vbExclamation
End Function

