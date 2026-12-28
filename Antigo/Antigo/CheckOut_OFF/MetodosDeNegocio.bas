Attribute VB_Name = "MetodosDeNegocio"
Public cStringConexaoServidorPrincipal As String
Public cNomeServidor As String
Public cNomeUsuario As String
Public cSenhaUsuario As String
Public cScriptBanco As String
Sub main()
On Error GoTo sdkjsdkj

Dim conn_teste As New ADODB.Connection

conn_teste.Open "file name=cnxdinnamus.cnx"

cStringConexaoServidorPrincipal = conn_teste.ConnectionString

cNomeServidor = conn_teste.Properties.Item(15).Value
cNomeUsuario = conn_teste.Properties.Item(68).Value
cSenhaUsuario = conn_teste.Properties.Item(66).Value

conn_teste.Close

Set conn_teste = Nothing

SincInicial.Show 1


Exit Sub
sdkjsdkj:
MsgBox "Não foi possivel estabelecer comunicação com o servidor.", vbInformation
End

End Sub

Function Preencher_RDP() As ADODB.Recordset
On Error GoTo fkjdfkjd

Dim conn_RDP As New ADODB.Connection
conn_RDP.CursorLocation = adUseClient
conn_RDP.Open cStringConexaoServidorPrincipal

Set Preencher_RDP = conn_RDP.Execute("SELECT * FROM VW_OFFLINE_RDP ORDER BY DATA DESC")
 
Exit Function
fkjdfkjd:
MsgBox Err.Description

End Function

Public Function BuscaServidor() As Variant
On Error GoTo sksdkjsdkj
    
    Dim RetornoBusca As String
    Dim oApplication As SQLDMO.Application
    DoEvents
    Set oApplication = New SQLDMO.Application
    If oApplication Is Nothing Then Exit Function
    
    Dim i, ii As Integer
    
    DoEvents
    ii = oApplication.ListAvailableSQLServers.Count
    For i = 1 To ii
        DoEvents
        RetornoBusca = RetornoBusca & IIf(Len(Trim(RetornoBusca)) <= 0, "", "/") & oApplication.ListAvailableSQLServers.Item(i)
    Next
    
    Set oApplication = Nothing
    
    BuscaServidor = Array(True, RetornoBusca)

Exit Function
sksdkjsdkj:
MsgBox "Erro ao buscar servidores disponíveis." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
BuscaServidor = Array(False)
End Function

Function MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLojaRecepcao As Integer, cnConecao As ADODB.Connection) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String

 

cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To rstOrigemDosDados.Fields.Count - 1
      
      If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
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


MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"




Exit Function

dsdskds:
MsgBox Err.Description
Resume Next

End Function



Function TrataExcessaoCampo(fldCampo As ADODB.Field, cNomeTabelaCampo As String, cnConexao As ADODB.Connection) As Boolean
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

Public Function ConsultaDados(tsNomeDoServidor As String, vComandoSQL As String, vRetornaRS As Boolean) As Variant
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
On Error GoTo Erro
    
    cmd.ActiveConnection = cStringConexaoServidorPrincipal ' "Provider=SQLOLEDB.1;Persist Security Info=true; Initial Catalog=" & Trim(BancoAtivo) & "; Data Source=" & NomeServidorAtivo & ";Password=" & SenhaAtiva & ";User ID=" & UsuarioAtivo
    cmd.CommandText = vComandoSQL
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        ConsultaDados = Array(True, rs.RecordCount, IIf(vRetornaRS, rs, ""))
    Else
        ConsultaDados = Array(True, rs.RecordCount, "")
    End If
    If rs.State = 1 Then
        rs.Close
    End If
    Exit Function

ResultadoVazio:
    ConsultaDados = Array(True, -1)

Exit Function
Erro:
If Err.Number <> -2147217900 Then
    MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Else
    MsgBox Err.Description
    GoTo ResultadoVazio
End If
Resume Next
ConsultaDados = Array(False)
End Function

Public Function ExecutaComandoSQL(tsNomeDoServidor As String, vComandoSQL As String) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command

On Error GoTo Erro

    cmd.ActiveConnection = "Provider=SQLOLEDB.1;Persist Security Info=true; Initial Catalog=" & Trim(BancoAtivo) & "; Data Source=" & NomeServidorAtivo & ";Password=" & SenhaAtiva & ";User ID=" & UsuarioAtivo
    cmd.CommandText = vComandoSQL
    cmd.Execute
    ExecutaComandoSQL = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
ExecutaComandoSQL = False
End Function
    
Public Function TestaSenha(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, vBancoRegistrado As String) As Boolean
On Error GoTo ErroConfg
Dim conexao As New ADODB.Connection

    conexao.CommandTimeout = 5
    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;" & IIf(Len(Trim(vBancoRegistrado)) <= 0, "", "Initial Catalog=" & Trim(vBancoRegistrado)) & ";Data Source=" & tsNomeDoServidor, tsLogim, tsSenha
    TestaSenha = True
    conexao.Close
    
Exit Function
ErroConfg:
If conexao.State = 1 Then
    conexao.Close
End If
TestaSenha = False
End Function


Public Function ExecutaBackup(tsNomeDoServidor As String, vDevice As String) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
Dim rs As New ADODB.Recordset
Dim oBackup As SQLDMO.Backup

Screen.MousePointer = vbHourglass

On Error GoTo Erro:
    Set oBackup = New SQLDMO.Backup
    Set oBackupEvent = oBackup ' enable eventos
    
    'set configurações
    Set gSQLServer = Nothing
    oBackup.Database = BancoAtivo
    oBackup.Devices = vDevice

    Screen.MousePointer = vbHourglass
    'faz con que informe  o andamento do backup em porcentagem
    oBackup.PercentCompleteNotification = 1
    
    'Configura o objeto gSQLServer (con a string de conecção)
    Set gSQLServer = New SQLDMO.SQLServer
    gSQLServer.LoginTimeout = 15
    gSQLServer.Connect tsNomeDoServidor, UsuarioAtivo, SenhaAtiva
   
    'Executa Backup
    DoEvents
    oBackup.SQLBackup gSQLServer

    Screen.MousePointer = vbDefault
   
    Set oBackupEvent = Nothing
    Set oBackup = Nothing

    Call gSQLServer.Disconnect
    Set gSQLServer = Nothing

    Screen.MousePointer = vbDefault
    ExecutaBackup = True

Exit Function
Erro:
Screen.MousePointer = vbDefault
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If gSQLServer.status = 1 Then
    Call gSQLServer.Disconnect
    Set gSQLServer = Nothing
End If
Screen.MousePointer = vbDefault
ExecutaBackup = False
End Function

Function ExcluirTemporario(cNomeArquivo As String) As Integer
On Error GoTo DKJFJK
   
   Kill (cNomeArquivo)
   ExcluirTemporario = 1

Exit Function
DKJFJK:
ExcluirTemporario = 0
Exit Function
End Function

Function CriarArquivo(NomeDoArquivo As String) As Integer
On Error GoTo dfkjdfkj

nArquivoLivre = FreeFile

Open NomeDoArquivo For Binary As #nArquivoLivre
CriarArquivo = nArquivoLivre

Exit Function
dfkjdfkj:
MsgBox Err.Description & "-CriaArquivo", vbInformation, "TEF DinnamuS"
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

Function LerArquivo(cNomeDoArquivo As String, Optional frmForm As Form) As String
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
     
    LerArquivo = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
LerArquivo = Err.Number
Exit Function
End Function
