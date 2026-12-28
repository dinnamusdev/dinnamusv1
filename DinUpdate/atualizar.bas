Attribute VB_Name = "modulo_atualizar"
Private Versao_APP As String

Function Atualizar() As Boolean
On Error GoTo dsjdksjk

Dim nRetVerificacaoObrigatorio As Integer
Dim bRetVerificacaoINI As Boolean

nRetVerificacaoObrigatorio = Verificar_INI_OBRIGATORIO()

If nRetVerificacaoObrigatorio = -1 Then Exit Function

If Not Verificar_INI Then Exit Function

Conexao.BeginTrans

If Atualizar_Acao(nRetVerificacaoObrigatorio, Versao_APP) Then
    Conexao.CommitTrans
    Atualizar = True
Else
    Conexao.RollbackTrans
    Atualizar = False
End If



Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Atualizar"
End Function
Function Atualizar_Acao(nRetVerificacaoObrigatorio As Integer, cVersao_APP As String) As Boolean
On Error GoTo dsjdksjk
If nRetVerificacaoObrigatorio = 1 Then
   Dim Arquivo_Obrigatorio As Variant
   
   Arquivo_Obrigatorio = LerArquivoOBRIGATORIO()
       
   If Not Processar_OBRIGATORIO_INI(Arquivo_Obrigatorio, cVersao_APP) Then Exit Function
   
End If

Dim ARQUIVO_INI As Variant

ARQUIVO_INI = LerArquivoINI()

If Not Processar_INI(ARQUIVO_INI, cVersao_APP) Then Exit Function

Atualizar_Acao = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Atualizar_Acao"

End Function
Function LerArquivoOBRIGATORIO() As Variant
On Error GoTo skdjsjk
Dim vrRet As Variant

vrRet = LerArquivo_FSO(CFG_PastaDeTrabalho & "\obrigatorio.ini")

LerArquivoOBRIGATORIO = Split(vrRet, vbCrLf)

Exit Function
skdjsjk:
MsgBox Err.Description, vbExclamation, "LerArquivoOBRIGATORIO"
End Function


Function LerArquivoINI() As Variant
On Error GoTo skdjsjk
Dim vrRet As Variant

vrRet = LerArquivo_FSO(CFG_PastaDeTrabalho & "\atualizacao.ini")

LerArquivoINI = Split(vrRet, vbCrLf)

Exit Function
skdjsjk:
MsgBox Err.Description, vbExclamation, "LerArquivoINI"
End Function
Function Verificar_INI() As Boolean
On Error GoTo skjdskj

If Trim(Dir(CFG_PastaDeTrabalho & "\ATUALIZACAO.INI", vbArchive)) = "" Then
    MsgBox "ARQUIVO INI DA ATUALIZAÇÃO NAO LOCALIZADO", vbExclamation
    Exit Function
End If

Dim ConteudoINI As String

ConteudoINI = LerArquivo_FSO(CFG_PastaDeTrabalho & "\atualizacao.ini")
If Len(Trim(ConteudoINI)) > 0 Then
    Dim vrLinhas As Variant
    vrLinhas = Split(ConteudoINI, vbCrLf)
    If UBound(vrLinhas) > 0 Then
        Dim UltimaLinha As String
        Dim TotLinhas As Integer
        Dim PrimeiraLinha As String
        Dim SegundaLinha As String
        TotLinhas = UBound(vrLinhas) + 1
        UltimaLinha = vrLinhas(TotLinhas - 1)
        If Len(Trim(UltimaLinha)) > 0 Then
            If InStr(UltimaLinha, "TOTAL |=|") > 0 Then
                Dim cTotal As String
                cTotal = Trim(Replace(UCase(UltimaLinha), "TOTAL |=|", ""))
                If IsNumeric(cTotal) Then
                    If TotLinhas = CInt(cTotal) Then
                        PrimeiraLinha = vrLinhas(0)
                        If InStr(PrimeiraLinha, "ID |=|") > 0 Then
                        
                           SegundaLinha = vrLinhas(1)
                           
                           Versao_APP = Trim(Replace(UCase(SegundaLinha), "VERSAO |=|", ""))
                           
                           If Trim(Versao_APP) = "" Then
                              MsgBox "O ARQUIVO NÃO POSSUI O CAMPO VERSÃO", vbExclamation
                              Exit Function
                           End If
                           
                        
                           Dim IDAtualizacao As String
                           IDAtualizacao = Trim(Replace(UCase(PrimeiraLinha), "ID |=|", ""))
                           If Len(Trim(IDAtualizacao)) > 0 Then
                              If Not Verificar_ID_No_BLV(IDAtualizacao) Then
                                 Dim cIDAnterior As String
                                 cIDAnterior = Verificar_Sequencia_Id(IDAtualizacao)
                                 If Len(Trim(cIDAnterior)) = 0 Then
                                    Verificar_INI = True
                                 Else
                                    MsgBox "O SCRIPT ANTERIOR [ " & cIDAnterior & " ] AINDA NÃO FOI EXECUTADO.", vbExclamation
                                 End If
                                 
                              Else
                                 If MsgBox("DESEJA RODAR NOVAMENTE ESTA ATUALIZAÇÃO ?", vbQuestion + vbYesNo, "ATUALIZAÇÃO JA FOI REALIZADA NESTE BANCO") = vbYes Then
                                    Conexao.Execute "DELETE FROM BLV_DTI  WHERE  IDSCRIPTATUALIZACAO='" & IDAtualizacao & "'"
                                    Verificar_INI = True
                                 End If
                              End If
                           Else
                              MsgBox "A PRIMEIRA LINHA DO ARQUIVO NÃO POSSUE A IDENTIFICAÇÃO DA ATUALIZACAO", vbExclamation
                           End If
                        Else
                            MsgBox "A PRIMEIRA LINHA DO ARQUIVO NÃO POSSUE O CAMPO ID DA ATUALIZACAO", vbExclamation
                        End If
                    Else
                        MsgBox "ARQUIVO INI NÃO POSSUI O TODOS OS PROCEDIMENTO INFORMADOS NO CAMPO TOTAL", vbExclamation
                    End If
                Else
                   MsgBox "ARQUIVO INI COM CAMPO TOTAL INVALIDO", vbExclamation
                End If
            Else
                MsgBox "ARQUIVO INI SEM O CAMPO TOTAL", vbExclamation
            End If
        Else
            MsgBox "A ULTIMA LINHA DO ARQUIVO PRECISA SER O TOTALIZADOR", vbExclamation
        End If
    Else
        MsgBox "ARQUIVO INI SEM LINHAS RELEVANTES", vbExclamation
    End If
Else
    MsgBox "ARQUIVO INI VAZIO", vbExclamation
End If


Exit Function
skjdskj:
MsgBox Err.Description, vbExclamation, "Verificar_INI"
End Function

Function Verificar_INI_OBRIGATORIO() As Integer
On Error GoTo skjdskj

If Trim(Dir(CFG_PastaDeTrabalho & "\OBRIGATORIO.INI", vbArchive)) <> "" Then

    Dim ConteudoINI As String
    
    ConteudoINI = LerArquivo_FSO(CFG_PastaDeTrabalho & "\OBRIGATORIO.INI")
    If Len(Trim(ConteudoINI)) > 0 Then
        Dim vrLinhas As Variant
        vrLinhas = Split(ConteudoINI, vbCrLf)
        If UBound(vrLinhas) > 0 Then
            Dim UltimaLinha As String
            Dim TotLinhas As Integer
            Dim PrimeiraLinha As String
            Dim SegundaLinha As String
            TotLinhas = UBound(vrLinhas) + 1
            UltimaLinha = vrLinhas(TotLinhas - 1)
            If Len(Trim(UltimaLinha)) > 0 Then
                If InStr(UltimaLinha, "TOTAL |=|") > 0 Then
                    Dim cTotal As String
                    cTotal = Trim(Replace(UCase(UltimaLinha), "TOTAL |=|", ""))
                    If IsNumeric(cTotal) Then
                        If TotLinhas = CInt(cTotal) Then
                            Verificar_INI_OBRIGATORIO = 1
                        Else
                            MsgBox "ARQUIVO [OBRIGATORIO.INI] NÃO POSSUI O TODOS OS PROCEDIMENTO INFORMADOS NO CAMPO TOTAL", vbExclamation
                        End If
                    Else
                       MsgBox "ARQUIVO [OBRIGATORIO.INI] COM CAMPO TOTAL INVALIDO", vbExclamation
                    End If
                Else
                    MsgBox "ARQUIVO [OBRIGATORIO.INI] SEM O CAMPO TOTAL", vbExclamation
                End If
            Else
                MsgBox "A ULTIMA LINHA DO [OBRIGATORIO.INI] PRECISA SER O TOTALIZADOR", vbExclamation
            End If
        Else
            MsgBox "[OBRIGATORIO.INI] SEM LINHAS RELEVANTES", vbExclamation
        End If
    Else
        MsgBox "ARQUIVO [OBRIGATORIO.INI] VAZIO", vbExclamation
    End If
Else
    Verificar_INI_OBRIGATORIO = 0
End If

Exit Function
skjdskj:
MsgBox Err.Description, vbExclamation, "Verificar_INI_OBRIGATORIO"
Verificar_INI_OBRIGATORIO = -1
End Function


Function Processar_INI(ArquivoIni As Variant, cVersao_APP As String) As Boolean
On Error GoTo kdjsk

'MsgBox "Processar_INI()"

'Conexao.BeginTrans

If Processar_INI_Acao(ArquivoIni, cVersao_APP) Then
   'Conexao.CommitTrans
   Processar_INI = True
'Else
'   Conexao.RollbackTrans
End If


Exit Function
kdjsk:
MsgBox Err.Description, vbExclamation, "Processar_INI"
End Function

Function Processar_INI_Acao(ArquivoIni As Variant, cVersao_APP As String) As Boolean
On Error GoTo dsjdksjk
Dim Linha As String

frmCarregando.Barra.Min = 1
frmCarregando.Barra.Max = UBound(ArquivoIni)

For i = 0 To UBound(ArquivoIni) - 1
    
    Linha = ArquivoIni(i)
    frmCarregando.Barra.Value = i + 1
    DoEvents
    
    If Len(Trim(Linha)) > 0 Then
        If Left(Linha, 6) = "VERSAO" Then
            If Not Processar_INI_Versao(Linha) Then
                MsgBox "PROBLEMA PROCESSANDO LINHA : " & Linha
                Exit Function
            End If
        ElseIf InStr(UCase(Linha), "EXECUTAR_SQL") > 0 And Left(Linha, 1) = "A" Then
            If Not Processar_INI_Script(Linha) Then
                MsgBox "PROBLEMA PROCESSANDO LINHA : " & Linha
                Exit Function
            End If
        ElseIf Left(Linha, 1) = "P" Then
            If Not Processar_INI_Pastas(Linha, cVersao_APP) Then
                MsgBox "PROBLEMA PROCESSANDO LINHA : " & Linha
                Exit Function
            End If
        ElseIf Left(Linha, 1) = "A" Then
                        
            If Not Processar_INI_Arquivos(Linha, cVersao_APP) Then
                MsgBox "PROBLEMA PROCESSANDO LINHA : " & Linha
                Exit Function
            End If
        ElseIf Left(Linha, 2) = "ID" Then
              If Not Processar_INI_ID(Linha) Then
                MsgBox "PROBLEMA PROCESSANDO LINHA : " & Linha
                Exit Function
              End If
        End If
    End If
Next

Processar_INI_Acao = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_INI_Acao"
End Function

Function Processar_OBRIGATORIO_INI(ArquivoIni As Variant, cVersao_APP As String) As Boolean
On Error GoTo dsjdksjk
Dim Linha As String

For i = 0 To UBound(ArquivoIni) - 1
    
    Linha = ArquivoIni(i)
    
    If Len(Trim(Linha)) > 0 Then
        
        If InStr(UCase(Linha), "EXECUTAR_SQL") > 0 And Left(Linha, 1) = "A" Then
            If Not Processar_INI_Script(Linha) Then Exit Function
        ElseIf Left(Linha, 1) = "P" Then
            If Not Processar_INI_Pastas(Linha, cVersao_APP) Then Exit Function
        ElseIf Left(Linha, 1) = "A" Then
            If Not Processar_INI_Arquivos(Linha, cVersao_APP) Then Exit Function
        End If
        
    End If
Next

Processar_OBRIGATORIO_INI = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_OBRIGATORIO_INI"
End Function


Function Processar_INI_ID(cLinha As String) As Boolean
On Error GoTo dkdkjfkd
Dim vrDados As Variant
Dim cIDVersao As String

vrDados = Split(cLinha, "|=|")

If UBound(vrDados) > 0 Then
   cIDVersao = Trim(vrDados(1))
  '  MsgBox cIDVersao
    If Conexao.Execute("select 1 from blv_dti where IDScriptAtualizacao='" & cIDVersao & "'").RecordCount = 0 Then
       Conexao.Execute "insert into blv_dti(IDScriptAtualizacao,DataExecucao,RespExecucao) values ('" & cIDVersao & "',getdate(),'DINNAMUS UPDATE')"
    End If
End If

Processar_INI_ID = True

Exit Function
dkdkjfkd:
MsgBox Err.Description
End Function
Function Processar_INI_Versao(cLinha As String) As Boolean
On Error GoTo dsjdksjk

Dim vrDados As Variant
'Dim cVersao As String
Dim cIDVersao As String
vrDados = Split(cLinha, "|=|")


If UBound(vrDados) > 0 Then
   Dim rstTmp As New ADODB.Recordset
   
   cIDVersao = Trim(vrDados(1))
   
   If Conexao.Execute("select 1 from dinnamus_versao where id<>'" & cIDVersao & "' and ativada =1").RecordCount > 0 Then
      Conexao.Execute "update dinnamus_versao set ativada=0 where id<>'" & cIDVersao & "' and ativada =1"
   End If
   
   rstTmp.Open "select * from dinnamus_versao where id='" & cIDVersao & "'", Conexao, adOpenStatic, adLockOptimistic
   If rstTmp.RecordCount = 0 Then
      rstTmp.AddNew
   
   
   End If
   rstTmp.Fields("ID").Value = cIDVersao
   rstTmp.Fields("ativada").Value = True
   rstTmp.UpdateBatch adAffectCurrent
   cVersaoAtualizacao = cIDVersao
End If

Processar_INI_Versao = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_INI_Versao"

End Function
Function Processar_INI_Script(cLinha As String) As Boolean
On Error GoTo dsjdksjk

Dim NomeScript As String
Dim Arquivo As String
Dim vrDados As Variant
Dim Caminho As String
vrDados = Split(cLinha, "|=|")
If UBound(vrDados) > 0 Then
    
    NomeScript = vrDados(1)
    
    Arquivo = CFG_PastaDeTrabalho & Trim(NomeScript)

    If Trim(Dir(Arquivo, vbArchive)) <> 0 Then
       Dim ConteudoScript As String
       ConteudoScript = LerArquivo_FSO(Arquivo)
       Caminho = Left(Arquivo, InStrRev(Arquivo, "\"))
       ConteudoScript = Replace(ConteudoScript, "%BANCO%", CFG_Banco)
       ConteudoScript = Replace(ConteudoScript, "%banco%", CFG_Banco)
       ConteudoScript = Replace(ConteudoScript, "%CAMINHO-TXT%", Caminho)
       ConteudoScript = Replace(ConteudoScript, "%caminho-txt%", Caminho)
       ConteudoScript = Replace(ConteudoScript, "BEGIN TRANSACTION", "")
       ConteudoScript = Replace(ConteudoScript, LCase("BEGIN TRANSACTION"), "")
       
       ConteudoScript = Replace(ConteudoScript, "COMMIT TRAN", "")
       ConteudoScript = Replace(ConteudoScript, LCase("COMMIT TRAN"), "")
       
       Conexao.Execute ConteudoScript
       
             
       'SQLDinnamus.Databases.Item(CFG_Banco).ExecuteImmediate ConteudoScript, SQLDMOExec_QI_ON
       
    Else
        MsgBox "NÃO FOI POSSIVEL LOCALIZAR O ARQUIVO [" & Arquivo & "]", vbInformation
    End If
End If

Processar_INI_Script = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_INI_Script"
If Conexao.Errors.count > 0 Then
    For i = 1 To Conexao.Errors.count
       MsgBox Conexao.Errors(i).Description
    Next
End If
End Function
Function Processar_INI_Pastas(cLinha As String, cVersao As String) As Boolean
    On Error GoTo dsjdksjk

Dim NomePasta As String
Dim NomeRaiz As String
Dim Arquivo As String
Dim vrDados As Variant
Dim Caminho As String
vrDados = Split(cLinha, "|=|")
If UBound(vrDados) > 0 Then
    
    NomePasta = Trim(vrDados(1))
   
    If Conexao.Execute("select 1 from dinnamus_pastas where pasta='" & NomePasta & "' and versao='" & cVersao & "'").RecordCount = 0 Then
       Conexao.Execute "insert into dinnamus_pastas(pasta,versao) values ('" & NomePasta & "','" & cVersao & "')"
    End If
    
    
End If

Processar_INI_Pastas = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_INI_Pastas"
End Function


Function Processar_INI_Arquivos(cLinha As String, cVersao_APP As String) As Boolean
On Error GoTo dsjdksjk

Dim vrDados As Variant
Dim Caminho As String
Dim cSQL As String
Dim cNomeArquivo As String
Dim cCRC As String
Dim cProcAtualizar As String
Dim cProcAtualizarPasta As String
Dim cAcao_Pos_Proc As String
Dim cServidor As String
Dim cEstacao As String
Dim NomeArquivoCompleto As String
Dim cNomeArquivoZip As String
Dim clArquivo As New Collection
Dim rstTmp As New ADODB.Recordset

vrDados = Split(cLinha, "|=|")

If UBound(vrDados) > 0 Then
    
    cNomeArquivo = Mid(Trim(vrDados(1)), InStrRev(Trim(vrDados(1)), "\") + 1)
    
    NomeArquivoCompleto = CFG_PastaDeTrabalho & Trim(vrDados(1))
    cCRC = Trim(vrDados(2))
    cProcAtualizar = Trim(vrDados(3))
    cProcAtualizarPasta = Trim(vrDados(4))
    cAcao_Pos_Proc = Trim(vrDados(5))
    cServidor = Trim(vrDados(6))
    cEstacao = Trim(vrDados(7))
    
    If cProcAtualizar <> "<<NENHUM>>" Then
        rstTmp.Open "select * from dinnamus_arquivos where nomearquivo='" & cNomeArquivo & "'", Conexao, adOpenStatic, adLockBatchOptimistic
        
        If rstTmp.RecordCount = 0 Then
            rstTmp.AddNew
            rstTmp.Fields("status").Value = True
        Else
            If Not IIf(IsNull(rstTmp.Fields("status").Value), False, rstTmp.Fields("status").Value) Then
               Processar_INI_Arquivos = True
               Exit Function
            End If
        End If
        
        rstTmp.Fields("nomearquivo").Value = cNomeArquivo
        rstTmp.Fields("crc").Value = cCRC
        rstTmp.Fields("proc_atualizar").Value = cProcAtualizar
        rstTmp.Fields("proc_atualizar_pasta").Value = cProcAtualizarPasta
        rstTmp.Fields("acao_pos_proc").Value = cAcao_Pos_Proc
        
        rstTmp.Fields("servidor").Value = IIf(cServidor = UCase("Servidor"), 1, 0)
        rstTmp.Fields("Estacao").Value = IIf(cEstacao = UCase("Estacao"), 1, 0)
        rstTmp.Fields("sincronizar").Value = 1
        rstTmp.Fields("data").Value = date & " " & Time
        rstTmp.Fields("versao").Value = cVersao_APP
        Set clArquivo = New Collection
        clArquivo.Add NomeArquivoCompleto
        
        cNomeArquivoZip = Left(NomeArquivoCompleto, Len(NomeArquivoCompleto) - 3) & "ZIP"
        
        If Not ZipArquivo(clArquivo, cNomeArquivoZip) Then Exit Function
        
        If Not FileToBlob(rstTmp.Fields("ARQUIVO"), cNomeArquivoZip) Then Exit Function
                  
        rstTmp.UpdateBatch adAffectAllChapters
            
        Kill cNomeArquivoZip
    End If
End If
Processar_INI_Arquivos = True

Exit Function
dsjdksjk:
MsgBox Err.Description, vbExclamation, "Processar_INI_Arquivos"

End Function

Function Verificar_Sequencia_Id(ID As String) As String
On Error GoTo skdjsk

Dim cSEQ As String
Dim vrDados As Variant

vrDados = Split(ID, "-")

cSEQ = CInt(vrDados(2)) - 1
If CInt(cSEQ) <> 155 Then 'O SCRIPT DE INICIALIZACAO DO DINUPDATE
    If Conexao.Execute("select 1 from blv_dti where IDScriptAtualizacao LIKE '1.1-DTI-" & cSEQ & "%'").RecordCount = 0 Then
       Verificar_Sequencia_Id = cSEQ
    End If
End If

Exit Function
skdjsk:
MsgBox Err.Description, vbExclamation, "Verificar_Sequencia_Id"

End Function
Function Verificar_ID_No_BLV(ID As String) As Boolean

On Error GoTo skdjsk

'MsgBox ID

If Conexao.Execute("select 1 from blv_dti where IDScriptAtualizacao = '" & ID & "'").RecordCount > 0 Then
    Verificar_ID_No_BLV = True
End If


Exit Function
skdjsk:
MsgBox Err.Description, vbExclamation, "Verificar_ID_No_BLV"
End Function





