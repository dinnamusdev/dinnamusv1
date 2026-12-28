Attribute VB_Name = "modulo_sincronizar"
Public bSincronizouArquivos As Boolean
'declare LONG DLLRegisterServer in [DAO.DLL]
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Const SW_SHOWNORMAL = 1

Function Sincronizar() As Boolean
On Error GoTo skdjskj

If Not Sincronizar_VerificarAmbiente() Then
    Exit Function
End If

Dim cVersaoAtual As String

cVersaoAtual = Sincronizar_VersaoAtual()

Conexao.BeginTrans

If Sincronizar_Acao(cVersaoAtual) Then
    Conexao.CommitTrans
    Sincronizar = True
Else
    Conexao.RollbackTrans
End If

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar"

End Function


Function Sincronizar_Acao(cVersaoAtual As String) As Boolean
On Error GoTo skdjskj

bSincronizouArquivos = False
If Not Sincronizar_Acao_Pastas(cVersaoAtual) Then Exit Function

If Not Sincronizar_Acao_Procedimento(cVersaoAtual) Then Exit Function

'If Not Sincronizar_Acao_Pos_Proc(cVersaoAtual) Then Exit Function
Sincronizar_Acao = True

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Acao"

End Function
Function Sincronizar_Acao_Pos_Proc(cArquivo As String, cAcao_Pos_Proc As String, cProcAtualizar_Pasta As String) As Boolean
On Error GoTo sdkjskj
Dim cCaminhoArquivo As String
Dim cConteudoArquivoBat As String
Dim txArquivoBat As TextStream
Dim cNomeArquivoBat As String

'MsgBox cArquivo

If Len(Trim(cAcao_Pos_Proc)) > 0 And Trim(cAcao_Pos_Proc) <> "<<NENHUM>>" Then
   If cAcao_Pos_Proc = "REGISTRA_NET" Then
      cConteudoArquivoBat = cConteudoArquivoBat & Sincronizar_RegistrarNET(cArquivo) & vbCrLf
   ElseIf cAcao_Pos_Proc = "REGISTRA_VB6" Then
      cConteudoArquivoBat = cConteudoArquivoBat & Sincronizar_RegistrarVB6(cArquivo) & vbCrLf
   End If
End If
'MsgBox cConteudoArquivoBat

cNomeArquivoBat = CFG_PastaDeTrabalhoDinnamuS & "\dinupdate.bat"

'MsgBox cNomeArquivoBat

If Trim(Dir(cNomeArquivoBat)) <> "" Then
   Kill cNomeArquivoBat
End If

Set txArquivoBat = CriarArquivo_FSO(cNomeArquivoBat)
txArquivoBat.Write cConteudoArquivoBat
txArquivoBat.Close

If Trim(Dir(cNomeArquivoBat, vbArchive)) <> "" Then
    'Dim cCmd  As String
    Dim Ret As Long
        
    Ret = Shell(cNomeArquivoBat, vbMinimizedNoFocus)

    WaitForAppTerminate Ret
    
    Kill cNomeArquivoBat

End If

Sincronizar_Acao_Pos_Proc = True


Exit Function
sdkjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Acao_Pos_Proc"

End Function


Function Sincronizar_Acao_Procedimento_CriarArquivo(idArquivo As Long, cCaminhoArquivoZIP As String, cPastaLocalArquivo As String) As Boolean
On Error GoTo skdjskj

Dim rstTmpArquivo As New ADODB.Recordset

Set rstTmpArquivo = Conexao.Execute("select arquivo from dinnamus_arquivos where id=" & idArquivo)


If Not BlobToFile(rstTmpArquivo.Fields("arquivo"), cCaminhoArquivoZIP) Then Exit Function

If Not ExtractZipArquivo(cCaminhoArquivoZIP, cPastaLocalArquivo) Then Exit Function

Kill cCaminhoArquivoZIP

Sincronizar_Acao_Procedimento_CriarArquivo = True

Exit Function

skdjskj:

MsgBox Err.Description, vbExclamation, "Sincronizar_Acao_Procedimento_CriarArquivo"
End Function
Function Sincronizar_Acao_Procedimento(cVersaoAPP As String) As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Dim cPasta As String
Set rstTmp = Sincronizar_Arquivos(cVersaoAPP, , True)
Dim cArquivo As String
Dim cCRC As String
Dim cProcAtualizar As String
Dim cProcAtualizar_Pasta As String
Dim cAcao_Pos_Proc As String
Dim cCaminhoArquivo As String
Dim cCaminhoArquivoZIP As String
Dim cCRCArquivoProducao As String
Dim bAtualizar As Boolean
Dim cPastaLocalArquivo As String
frmCarregando.Barra.Min = 1
frmCarregando.Barra.Max = IIf(rstTmp.RecordCount = 1, 2, rstTmp.RecordCount)

While Not rstTmp.EOF
    bAtualizar = True
    frmCarregando.Barra.Value = rstTmp.AbsolutePosition
    DoEvents
    cProcAtualizar = rstTmp.Fields("proc_atualizar").Value
    
    If cProcAtualizar = "COPIAR" Then
        cCRC = rstTmp.Fields("crc").Value
        cArquivo = rstTmp.Fields("nomearquivo").Value
        cProcAtualizar_Pasta = rstTmp.Fields("proc_atualizar_pasta").Value
        cAcao_Pos_Proc = rstTmp.Fields("acao_pos_proc").Value
        If InStr(cProcAtualizar_Pasta, "%PASTA_DINNAMUS%") > 0 Then
           cCaminhoArquivo = Replace(cProcAtualizar_Pasta, "%PASTA_DINNAMUS%", CFG_PastaDeTrabalhoDinnamuS) & "\" & cArquivo
        ElseIf InStr(cProcAtualizar_Pasta, "%PASTA_SISTEMA_SO%") > 0 Then
              cCaminhoArquivo = Replace(cProcAtualizar_Pasta, "%PASTA_SISTEMA_SO%", CFG_PastaDeTrabalhoSistema) & "\" & cArquivo
        End If
        
        cCaminhoArquivoZIP = Left(cCaminhoArquivo, Len(cCaminhoArquivo) - 3) & "zip"
        
        If Trim(Dir(cCaminhoArquivo, vbArchive)) <> "" Then
           cCRCArquivoProducao = CalcularCRC(cCaminhoArquivo)
           If cCRCArquivoProducao = cCRC Then
              bAtualizar = False
           End If
        End If
        
        If bAtualizar Then
           'MsgBox "CRC dinnamus_Arquivo : " & cCaminhoArquivo & " - " & cCRC
           
           bSincronizouArquivos = True
            
           cPastaLocalArquivo = Left(cCaminhoArquivoZIP, InStrRev(cCaminhoArquivoZIP, "\"))
                                   
           If InStr(UCase(cArquivo), ".DLL") > 0 Or InStr(UCase(cArquivo), ".INI") > 0 Then
              If Trim(Dir(CFG_PastaDeTrabalhoSistema & "\" & cArquivo, vbArchive)) <> "" Then
                 Kill CFG_PastaDeTrabalhoSistema & "\" & cArquivo
              End If
           End If
                                   
           If Not Sincronizar_Acao_Procedimento_CriarArquivo(rstTmp.Fields("ID").Value, cCaminhoArquivoZIP, cPastaLocalArquivo) Then Exit Function
        
           If Len(Trim(cAcao_Pos_Proc)) > 0 And Trim(cAcao_Pos_Proc) <> "<<NENHUM>>" Then
               
              If Not Sincronizar_Acao_Pos_Proc(cCaminhoArquivo, cAcao_Pos_Proc, cProcAtualizar_Pasta) Then Exit Function
               
           End If
        End If
        
    End If
    
    rstTmp.MoveNext
Wend

Sincronizar_Acao_Procedimento = True

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Acao_Procedimento"

End Function
Function Sincronizar_AcaoPosProc(cArquivo As String, AcaoPosProcedimento As String) As Boolean
On Error GoTo skdjskj


If Not Sincronizar_RegistrarNET(cArquivo) Then Exit Function


Sincronizar_Acao_AcaoPosProc = True

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Acao_AcaoPosProc"

End Function



Function Sincronizar_Acao_Pastas(cVersaoAPP As String) As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Dim cPasta As String
Set rstTmp = Sincronizar_Pastas(cVersaoAPP)
'Dim PastaBase As String
While Not rstTmp.EOF
    
    cPasta = rstTmp.Fields("pasta").Value
    
    If InStr(cPasta, "%PASTA_DINNAMUS%") > 0 Then
        cPasta = Trim(Replace(cPasta, "%PASTA_DINNAMUS%", CFG_PastaDeTrabalhoDinnamuS))
    ElseIf InStr(cPasta, "%PASTA_SISTEMA_SO%") > 0 Then
        cPasta = Trim(Replace(cPasta, "%PASTA_SISTEMA_SO%", CFG_PastaDeTrabalhoSistema))
    End If
    
    
    If Trim(Dir(cPasta, vbDirectory)) = "" Then
       
       bSincronizouArquivos = True
       
       If Not CriarDiretorios(cPasta) Then Exit Function
       
    End If
    
    rstTmp.MoveNext
Wend


Sincronizar_Acao_Pastas = True

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Acao_Pastas"

End Function

Function Sincronizar_Pastas(cVersaoAPP As String) As ADODB.Recordset
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select * from dinnamus_pastas where versao='" & cVersaoAPP & "'")

Set Sincronizar_Pastas = rstTmp

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Pastas"

End Function
Function Sincronizar_Arquivos(cVersaoAPP As String, Optional AcaoPosProc As Boolean, Optional bSincronizar As Boolean) As ADODB.Recordset
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select id, nomearquivo, crc, proc_atualizar, proc_atualizar_pasta, acao_pos_proc, servidor, estacao, sincronizar, data, status, versao from dinnamus_arquivos where " & IIf(bSincronizar, "status=1 and ", "") & " versao='" & cVersaoAPP & "'" & IIf(AcaoPosProc, " and acao_pos_proc <> '<<NENHUM>>'", ""))

Set Sincronizar_Arquivos = rstTmp

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Arquivos"

End Function



Function Sincronizar_VersaoAtual() As String
On Error GoTo skdjskj
Dim cRetorno As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = Conexao.Execute("select isnull(ID,'') versao from dinnamus_versao where ativada=1")

If rstTmp.RecordCount > 0 Then
   cRetorno = rstTmp.Fields("versao").Value
End If

Sincronizar_VersaoAtual = cRetorno

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_VersaoAtual"

End Function
Function Sincronizar_RegistrarVB6(cArquivo As String) As String
On Error GoTo skdjskj
Dim cRet As String

cRet = CFG_PastaDeTrabalhoSistema & "\regsvr32.exe " & cArquivo & " /s"


Sincronizar_RegistrarVB6 = cRet

Exit Function

skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_RegistrarVB6"

End Function
 
Function Sincronizar_RegistrarNET(cArquivo As String) As String
On Error GoTo skdjskj
Dim cRet As String
If Trim(Dir(CFG_PastaDeTrabalhoFramework, vbDirectory)) <> "" And Len(Trim(CFG_PastaDeTrabalhoFramework)) > 0 Then

    Dim Ret As Long

    
    Dim cNomeArquivoTLB As String
    Dim nPos As Integer
    
    nPos = InStrB(UCase(cArquivo), ".DLL")
    
    cNomeArquivoTLB = Left(cArquivo, nPos)
        
    
    'Dim cCmd As String
    
    'cCmd = CFG_PastaDeTrabalhoFramework & "\regasm.exe " & cArquivo & " /codebase /tlb"
    
    'cCmd = "runas /savescred /user:127.0.0.1\" & CFG_UsuarioPadraoWindows_Login & " """ & CFG_PastaDeTrabalhoFramework & "\regasm.exe " & cArquivo & " /codebase /tlb"""
    
    cRet = CFG_PastaDeTrabalhoFramework & "\regasm.exe " & cArquivo & " /codebase /tlb"
    
    'Ret = Shell(cCmd, vbMaximizedFocus)

    'WaitForAppTerminate Ret
    
End If

Sincronizar_RegistrarNET = cRet

Exit Function

skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_RegistrarNET"

End Function



Function Sincronizar_LocalizarUsuario(Usuario As String) As Boolean
On Error GoTo skdjsk

Dim clUsuarios As New Collection
' Verificar a existencia do usuario padrao do DinUpdate

Set clUsuarios = GetUserEnumInfo("" & Chr(0))

If Colecao_LocalizarItemCodigo(clUsuarios, Usuario) > 0 Then
    Sincronizar_LocalizarUsuario = True
End If

Exit Function
skdjsk:
MsgBox Err.Description, vbExclamation, "Sincronizar_LocalizarUsuario"

End Function
Function Sincronizar_Localizar_GrupoADM_Do_Usuario(Usuario As String) As Boolean
On Error GoTo skdjskj

    Dim cNomeGrupoADM As String
    Dim clGruposDoUsuario As New Collection
        
    cNomeGrupoADM = Sincronizar_GrupoAdm()
    
    Set clGruposDoUsuario = GetUserGroups("127.0.0.1", Usuario, True)
        
    If Colecao_LocalizarItemCodigo(clGruposDoUsuario, cNomeGrupoADM) > 0 Then
       Sincronizar_Localizar_GrupoADM_Do_Usuario = True
    End If


Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_Localizar_GrupoADM_Do_Usuario"
End Function
Function Sincronizar_VerificarUsuarioPadrao() As Boolean
On Error GoTo skdjskj

If Sincronizar_LocalizarUsuario(CFG_UsuarioPadraoWindows_Login) Then
    If Sincronizar_Localizar_GrupoADM_Do_Usuario(CFG_UsuarioPadraoWindows_Login) Then
       Sincronizar_VerificarUsuarioPadrao = True
    End If
End If

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_VerificarUsuarioPadrao"

End Function

Function Sincronizar_CriarUsuarioPadrao() As Boolean
On Error GoTo skdjskj

If Not Sincronizar_LocalizarUsuario(CFG_UsuarioPadraoWindows_Login) Then
    If Not AddUser(".", CFG_UsuarioPadraoWindows_Login, CFG_UsuarioPadraoWindows_Senha) Then Exit Function
End If

If Not Sincronizar_Localizar_GrupoADM_Do_Usuario(CFG_UsuarioPadraoWindows_Login) Then
    Dim NomeGrupoAdm As String
    
    NomeGrupoAdm = Sincronizar_GrupoAdm()
    
    If Len(Trim(NomeGrupoAdm)) > 0 Then
       Dim Usuario(0) As String
       Usuario(0) = CFG_UsuarioPadraoWindows_Login
       
       If AddUsersToGroup(".", NomeGrupoAdm, Usuario, True) <> 0 Then Exit Function
       
    End If
End If

Sincronizar_CriarUsuarioPadrao = True

Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_CriarUsuarioPadrao"

End Function


Function Sincronizar_GrupoAdm() As String
On Error GoTo skjdskdjk

Dim NomeGrupoAdm As String

Dim clGrupos As New Collection
'Dim NomeGrupoAdm As String
Set clGrupos = ListarGrupos(".")

If clGrupos.count > 0 Then
   NomeGrupoAdm = Replace(clGrupos(1), Chr(0), "")
End If

Sincronizar_GrupoAdm = NomeGrupoAdm

Exit Function
skjdskdjk:
MsgBox Err.Description, vbExclamation, "Sincronizar_GrupoAdm"
End Function
Function Colecao_LocalizarItemCodigo(clColecao As Collection, cValor As String) As Integer
On Error GoTo skdjskj

For i = 1 To clColecao.count

    If LCase(clColecao(i)) = LCase(cValor) Then
       Colecao_LocalizarItemCodigo = i
       Exit For
    End If
Next


Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Colecao_LocalizarItemCodigo"

End Function


Function Sincronizar_VerificarAmbiente() As Boolean
On Error GoTo skdjskj

If Conexao.Execute("select 1 from INFORMATION_SCHEMA.TABLES where table_name in ('dinnamus_arquivos','dinnamus_versao','dinnamus_pastas')").RecordCount <> 3 Then
    MsgBox "ESTRUTURA DE TABELAS DO DINNAMUS UPDATE ESTA INCOMPLETA OU NÃO ESTÁ PRESENTE", vbExclamation
    Exit Function
End If

If Conexao.Execute("select 1 from blv_dti where idscriptatualizacao ='1.1-DTI-156-020515'").RecordCount = 0 Then
    MsgBox "PARA REALIZAR DINNAMUS UPDATE, É OBRIGATORIO A EXECUÇÃO DO PACOTE [ 156]", vbExclamation
    Exit Function
End If


Sincronizar_VerificarAmbiente = True


Exit Function
skdjskj:
MsgBox Err.Description, vbExclamation, "Sincronizar_VerificarAmbiente"
End Function
