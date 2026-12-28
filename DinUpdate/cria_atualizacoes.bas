Attribute VB_Name = "modulo_criarpacote"
Function Atualizacoes_Excluir(ID As Long) As Boolean
On Error GoTo skjskdjs

Conexao.Execute "delete dinnamus_update_dados where id=" & ID

Atualizacoes_Excluir = True

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Excluir"

End Function

Function Atualizacao_Listar(ID As Long) As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select * from dinnamus_update_dados where id = " & ID)

Set Atualizacao_Listar = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacao_Listar"

End Function
Function Atualizacao_Listar_Descritivo(ID As Long) As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select descritivo from dinnamus_update_dados where id = " & ID)

Set Atualizacao_Listar_Descritivo = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacao_Listar"

End Function


Function Atualizacoes_Listar() As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select * from dinnamus_update_dados")

Set Atualizacoes_Listar = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Listar"

End Function
Function Atualizacoes_Pasta_Excluir(IDPasta As Long) As Boolean
On Error GoTo skjskdjs


Conexao.Execute "delete from dinnamus_update_pastas where id=" & IDPasta

Atualizacoes_Pasta_Excluir = True

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Pasta_Excluir"

End Function

Function Atualizacoes_Pasta_Listar(IDAtualizacao As Long, IDPasta As Long) As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select * from dinnamus_update_pastas where id_du=" & IDAtualizacao & IIf(IDPasta > 0, " and id=" & IDPasta, ""))

Set Atualizacoes_Pasta_Listar = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Pasta_Listar"

End Function
Function Atualizacoes_Arquivo_Listar(IDAtualizacao As Long, NomeArquivo As String) As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select arquivo,id, id_du, nomearquivo, crc, proc_atualizar, proc_atualizar_pasta, acao_pos_proc, status,  servidor, estacao from dinnamus_update_itens where id_du=" & IDAtualizacao & IIf(Arquivo <> "", " and nomearquivo='" & Arquivo & "'", "") & " ORDER BY ID")

Set Atualizacoes_Arquivo_Listar = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Arquivo_Listar"

End Function

Function Atualizacoes_Arquivo_Listar_2(IDAtualizacao As Long, NomeArquivo As String) As ADODB.Recordset
On Error GoTo skjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select id, id_du, nomearquivo, crc, proc_atualizar, proc_atualizar_pasta, acao_pos_proc, status,  servidor, estacao from dinnamus_update_itens where id_du=" & IDAtualizacao & IIf(Arquivo <> "", " and nomearquivo='" & Arquivo & "'", "") & " order by id")

Set Atualizacoes_Arquivo_Listar_2 = rstTmp

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Arquivo_Listar_2"

End Function
Function Atualizacoes_Arquivo_Excluir(idArquivo As Long) As Boolean
On Error GoTo skjskdjs

Conexao.Execute "DELETE FROM dinnamus_update_itens WHERE ID =" & idArquivo

Atualizacoes_Arquivo_Excluir = True

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacoes_Arquivo_Excluir"

End Function


Function Atualizacao_Arquivo_Lote(IDAtualizacao As Long, Colecao As Collection, PastaPadrao As String) As Boolean
On Error GoTo kdjkjks

Conexao.BeginTrans

If Atualizacao_Arquivo_Lote_Acao(IDAtualizacao, Colecao, PastaPadrao) Then
   Conexao.CommitTrans
   Atualizacao_Arquivo_Lote = True
Else
   Conexao.RollbackTrans
End If
   
Exit Function
kdjkjks:
MsgBox Err.Description, vbExclamation, "Atualizacao_Arquivo_Lote"
End Function
Function Atualizacao_Arquivo_Lote_Acao(IDAtualizacao As Long, Colecao As Collection, PastaPadrao As String) As Boolean
On Error GoTo skjskdjs
Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
Dim Extensao As String
Dim ProcAtualizacao As String
Dim ProcAtualizacaoPasta As String
Dim AcaoPosProc As String
rstTmp.Open "select * from dinnamus_update_itens where id=0", Conexao, adOpenStatic, adLockOptimistic
'ATUALIZA %PASTA_DINNAMUS%
'ATUALIZA REGISTRA_NET %PASTA_DINNAMUS%
'ATUALIZA REGISTRA_VB6  %PASTA_SISTEMA_SO%
Dim clArquivo As New Collection
Dim cNomeArquizoZIP As String
Dim bServ As Boolean
Dim bEst As Boolean
For i = 1 To Colecao.count
    bServ = True
    bEst = True
    Set clArquivo = New Collection
    
    clArquivo.Add Colecao(i)

    cNomeArquizoZIP = Left(Colecao(i), Len(Trim(Colecao(i))) - 3) & "zip"

    If Not ZipArquivo(clArquivo, cNomeArquizoZIP) Then Exit Function


    rstTmp.AddNew
    rstTmp.Fields("id_du").Value = IDAtualizacao
    rstTmp.Fields("nomearquivo").Value = Colecao(i)
    rstTmp.Fields("crc").Value = CalcularCRC(Colecao(i))
    Extensao = UCase(Right(Colecao(i), 3))
    
    If Extensao = "RPT" Or Extensao = "EXE" Then
       ProcAtualizacao = "COPIAR"
       ProcAtualizacaoPasta = "%PASTA_DINNAMUS%"
        AcaoPosProc = "<<NENHUM>>"
       
    ElseIf Extensao = "DLL" Then
        ProcAtualizacao = "COPIAR"
        ProcAtualizacaoPasta = "%PASTA_SISTEMA_SO%"
        AcaoPosProc = "REGISTRA_VB6"
        
    ElseIf Extensao = "SQL" Then
        ProcAtualizacao = "COPIAR"
        AcaoPosProc = "EXECUTAR_SQL"
        bEst = False
        
    Else
        ProcAtualizacao = "COPIAR"
        ProcAtualizacaoPasta = "%PASTA_DINNAMUS%"
        AcaoPosProc = "<<NENHUM>>"
    End If
    
    If Len(Trim(PastaPadrao)) > 0 Then
         ProcAtualizacaoPasta = PastaPadrao
    End If
    If Len(Trim(PastaPadrao)) > 0 Then
        rstTmp.Fields("PROC_ATUALIZAR").Value = ProcAtualizacao
        rstTmp.Fields("PROC_ATUALIZAR_PASTA").Value = ProcAtualizacaoPasta
    Else
        rstTmp.Fields("PROC_ATUALIZAR").Value = "<<NENHUM>>"
        rstTmp.Fields("PROC_ATUALIZAR_PASTA").Value = "<<NENHUM>>"
    End If
    rstTmp.Fields("acao_pos_proc").Value = AcaoPosProc
    rstTmp.Fields("STATUS").Value = 1
    rstTmp.Fields("servidor").Value = bServ
    rstTmp.Fields("estacao").Value = bEst
    
    
    FileToBlob rstTmp.Fields("ARQUIVO"), cNomeArquizoZIP
    
    rstTmp.UpdateBatch adAffectAllChapters
    
    Kill cNomeArquizoZIP

Next

Atualizacao_Arquivo_Lote_Acao = True

Exit Function
skjskdjs:
MsgBox Err.Description, vbExclamation, "Atualizacao_Arquivo_Lote_Acao"


End Function
