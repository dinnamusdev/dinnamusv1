Attribute VB_Name = "modulos_comuns"
'Public feFuncoesExtras As New FUNCOES_EXTRAS.MetodosDeNegocio
Public rw_ArquivoTmp As TextStream
Public ts_ArquivoTmp As TextStream
Public fso As New FileSystemObject
Public crc32_Validador As New clsCRC

Function CriarArquivo(NomeDoArquivo As String) As Integer
On Error GoTo dfkjdfkj

nArquivoLivre = FreeFile

Open NomeDoArquivo For Binary As #nArquivoLivre
CriarArquivo = nArquivoLivre

Exit Function
dfkjdfkj:
MsgBox Err.Description & "-CriaArquivo", vbInformation
CriarArquivo = 0
Exit Function
End Function
Function GravaLinhaNoArquivo(ByVal nArquivo As Integer, ByVal cLinha As String) As Integer
On Error GoTo dkjfdkj

Put #nArquivo, , cLinha

GravaLinhaNoArquivo = 1

Exit Function
dkjfdkj:
MsgBox Err.Description & " - GravaLinhaNoArquivo"

GravaLinhaNoArquivo = 0
Exit Function
End Function

Public Function GravarArquivo_stream(cNomeArquivo As String, cTexto As String) As Boolean
On Error GoTo skdjsjk

Set rw_ArquivoTmp = fso.CreateTextFile(cNomeArquivo, True)

rw_ArquivoTmp.Write (cTexto)

rw_ArquivoTmp.Close

GravarArquivo_stream = True

Exit Function
skdjsjk:
MsgBox Err.Description

End Function


Function LerArquivo2(cNomeDoArquivo As String, Optional frmForm As Form) As String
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
     
            cConteudoDoArquivo = cConteudoDoArquivo & cLetra & Chr(10) & Chr(13)
            
            
    Wend
    If Not frmForm Is Nothing Then
       frmForm.status_leitura = ""
    End If
    Close #nArquivoLivre
     
    LerArquivo2 = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
LerArquivo2 = Err.Number

End Function
Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form) As String
On Error GoTo SDKJDFKJ



    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Set ts_ArquivoTmp = fso.OpenTextFile(cNomeDoArquivo, ForReading, True)
     
    LerArquivo = ts_ArquivoTmp.ReadAll
    
    ts_ArquivoTmp.Close
 
Exit Function
SDKJDFKJ:
LerArquivo = Err.Number

End Function


Function ValidarCRCArquivos(cArquivoCRC As String) As String
On Error GoTo sdkjsdkj
Dim cConteudoArquivoCRC As Variant
Dim cNomeArquivoCorrompido As String
Dim cDadosLinha As Variant

cConteudoArquivoCRC = Split(Replace(LerArquivo(cArquivoCRC), vbLf, ""), vbCr)

For i = 0 To UBound(cConteudoArquivoCRC) - 1
    cDadosLinha = Split(cConteudoArquivoCRC(i), "=")
    If UBound(cDadosLinha) > 0 Then
       If Trim(GetFileMD5HashCode(CStr(cDadosLinha(0)))) <> Trim(cDadosLinha(1)) Then
           cNomeArquivoCorrompido = cDadosLinha(0)
           Exit For
       End If
    End If
Next

ValidarCRCArquivos = cNomeArquivoCorrompido

Exit Function
sdkjsdkj:
MsgBox Err.Description

End Function


Public Function RestauraBackup(vLocalBackup As String, cBancoAtivo As String, cNomeServidorAtivo As String, cUsuarioAtivo As String, cSenhaAtiva As String, cNomeArquivoDados As String, cNomeArquivoLog As String) As Boolean
    On Error GoTo ErrHandler:
    
    Dim oRestore As SQLDMO.Restore
    
    Dim Msg As String
    Dim Response As String

    gDatabaseName = cBancoAtivo
    Set gSQLServer = Nothing
    Set oRestore = New SQLDMO.Restore
    Set oRestoreEvent = oRestore
    oRestore.Database = cBancoAtivo
    oRestore.Database = gDatabaseName
    gBkupRstrFileName = vLocalBackup
    oRestore.Files = gBkupRstrFileName
     
    'oRestore.RelocateFiles = "[" & cBancoAtivo & "_Data]" & ",[" & cNomeArquivoDados & "],[" & cBancoAtivo & "_Log]" & ",[" & cNomeArquivoLog & "]"
     
    oRestore.ReplaceDatabase = True
    oRestore.RelocateFiles = "[principal_Data]" & ",[" & cNomeArquivoDados & "],[principal_Log]" & ",[" & cNomeArquivoLog & "]"
    
         
    Set gSQLServer = New SQLDMO.SQLServer
    gSQLServer.LoginTimeout = 15
    gSQLServer.Connect cNomeServidorAtivo, cUsuarioAtivo, cSenhaAtiva
    
    ' Change mousepointer while trying to connect.
    Screen.MousePointer = vbHourglass
    
    
    oRestore.PercentCompleteNotification = 1
    ' Restore the database.
    DoEvents
    oRestore.SQLRestore gSQLServer
    
    ' Change mousepointer back to the default after connect.
    Screen.MousePointer = vbDefault
   
    Set oRestoreEvent = Nothing
    Set oRestore = Nothing
    
    RestauraBackup = True
    
    
    
Exit Function
ErrHandler:
MsgBox "Error " & Err.Description
Screen.MousePointer = vbDefault
RestauraBackup = False
End Function

Public Function RestauraBackup_2(dDaoConexaoAssinante As DAO_DinnamuS.DAO_Generico, vLocalBackup As String, cBancoAtivo As String, cNomeArquivoDados As String, cNomeArquivoLog As String) As String
On Error GoTo ErrHandler:
    
Dim cStringSQL As String

cStringSQL = "Restore FILELISTONLY FROM DISK = '" & vLocalBackup & "' " & _
           " RESTORE DATABASE " & cBancoAtivo & _
           " FROM DISK = '" & vLocalBackup & "' " & _
           " With Move 'principal_Data' TO '" & cNomeArquivoDados & "', " & _
           " Move 'principal_Log' TO '" & cNomeArquivoLog & "' "
     

AssinanteModulo_FrmListaAssinante.MensagemAoUsuario cStringSQL


If Not dDaoConexaoAssinante.ExecutarSQL(cStringSQL) Then
   RestauraBackup_2 = dDaoConexaoAssinante.MensagemErro
End If



Exit Function
ErrHandler:
MsgBox "Error " & Err.Description
RestauraBackup_2 = False

End Function



Public Function RedefineDefinirLogin(Optional cNomeBanco As String, Optional cUsuarioAtivo As String, Optional dDaoDinnamus As DAO_DinnamuS.DAO_Generico) As Boolean
On Error GoTo KJSKDJKS
Dim bRetorno As Boolean
Dim vrInfoRegra As Variant
Dim rstTmp As ADODB.Recordset
Dim bExistePerfil As Boolean
Dim bExisteUsuario As Boolean

If Len(Trim(cNomeBanco)) > 0 Then
   BancoAtivo = cNomeBanco
End If

Set rstTmp = dDaoDinnamus.GerarResultSet("sp_helprolemember ")
If Len(Trim(dDaoDinnamus.MensagemErro)) Then
   MsgBox dDaoDinnamus.MensagemErro
End If
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                If Trim(UCase(!dbrole)) = UCase("Usuario_DinnamuS") Then
                   bExistePerfil = True
                End If
                If Trim(UCase(!MemberName)) = UCase(cUsuarioAtivo) Then
                   bExisteUsuario = True
                End If
                .MoveNext
                
       Wend
    Else
        Exit Function
    End If
End With
If Not bExistePerfil Then
    bRetorno = dDaoDinnamus.ExecutarSQL("sp_addrole 'Usuario_DinnamuS'")
End If
If bExisteUsuario Then

       bRetorno = dDaoDinnamus.ExecutarSQL("sp_revokedbaccess  '" & cUsuarioAtivo & "'")

End If
bRetorno = dDaoDinnamus.ExecutarSQL("sp_grantdbaccess '" & cUsuarioAtivo & "'")

If Not dDaoDinnamus.ExecutarSQL("sp_addrolemember 'Usuario_DinnamuS', '" & cUsuarioAtivo & "'") Then Exit Function
    
If Not dDaoDinnamus.ExecutarSQL("sp_addrolemember 'db_owner', '" & cUsuarioAtivo & "'") Then Exit Function

If Not dDaoDinnamus.ExecutarSQL("sp_addsrvrolemember '" & cUsuarioAtivo & "', 'sysadmin'") Then Exit Function

If Not dDaoDinnamus.ExecutarSQL("sp_addsrvrolemember '" & cUsuarioAtivo & "', 'diskadmin'") Then Exit Function


RedefineDefinirLogin = True

Exit Function
KJSKDJKS:
MsgBox Err.Description
End Function


Public Function Assinante_ObterConteudoArquivoHeader(cLocalPacoteInicial As String) As Collection
On Error GoTo jdksajdk

Dim clDados As New Collection
Dim vrConteudo As Variant
Dim vrConteudoTerceiroElemento As Variant
vrConteudo = Split(Replace(Replace(LerArquivo(Replace(UCase(Dir(cLocalPacoteInicial)), ".DTZ", ".DTH")), vbLf, ""), vbCr, ""), "|")
vrConteudoTerceiroElemento = Split(Base64Decode(Trim(vrConteudo(2))), "|")

clDados.Add CDate(Format(vrConteudo(0), "0#/0#/####")), "Data"
clDados.Add Format(vrConteudo(1), "0#:0#:0#"), "Hora"
clDados.Add vrConteudoTerceiroElemento(0), "CodigoAssinante"
clDados.Add vrConteudoTerceiroElemento(1), "NomeAssinante"
clDados.Add vrConteudoTerceiroElemento(2), "ChaveAssinante"
clDados.Add vrConteudoTerceiroElemento(3), "UltimaTransacao"
clDados.Add Trim(vrConteudo(2)), "PacoteCriptografado"

Set Assinante_ObterConteudoArquivoHeader = clDados
              
              
Exit Function
jdksajdk:
MsgBox Err.Description
End Function


Public Function TesteDaGeracaoParaXML() As Boolean

        Dim servidorTeste As New ServidorSQL
        With servidorTeste
              .Host = "."
              .Banco = "Sincronismo_Editor"
              .Usuario = "sa"
              .Senha = "sa"
         End With
         Dim adoTeste As New DAO_Generico
         
         Debug.Print adoTeste.InicializaConexao(servidorTeste)
        
        Dim rstteste As ADODB.Recordset
        Set rstteste = adoTeste.GerarResultSet("select * from Sincronismo_TransacoesRealizadas")
        Debug.Print rstteste.RecordCount
        
        Dim testexml As String
        testexml = Recordset_Para_XML_Via_DOM(rstteste)
        Dim rstTeste2 As ADODB.Recordset
        Set rstTeste2 = XML_Para_Recordset(testexml)
        
        Debug.Print rstTeste2.RecordCount
        
        adoTeste.TerminaConexao
        
        TesteDaGeracaoParaXML = True
        
        
End Function


Public Function Atachar_Banco(cNomeBanco As String, cNomeArquivoDados As String, cNomeArquivoLog As String, cPastaBase As String, dDaoCNX As DAO_DinnamuS.DAO_Generico) As Boolean
On Error GoTo sdkfjdkf
Dim cString As String

cString = " EXEC sp_attach_db @dbname = N'" & cNomeBanco & "'," & _
"@filename1 = N'" & cPastaBase & "\" & cNomeArquivoDados & "', " & _
"@filename2 = N'" & cPastaBase & "\" & cNomeArquivoLog & "'"

If dDaoCNX.ExecutarSQL(cString) Then
   bRetorno = True
End If

Atachar_Banco = bRetorno

Exit Function
sdkfjdkf:
MsgBox Err.Description
End Function


