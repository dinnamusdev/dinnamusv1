Attribute VB_Name = "Module2"
Private cnConexao As New ADODB.Connection
Private dDao_Editor As DAO_DinnamuS.conexao
Public Function MultiLoja_setCnx(dDao As DAO_DinnamuS.conexao) As Boolean
On Error GoTo sdjsdkjk

Set dDao_Editor = dDao

MultiLoja_setCnx = True

Exit Function
sdjsdkjk:
MsgBox Err.Description

End Function


Public Function MultiLoja_BackupBaseProducao_LocalGravacaoBackup() As String
On Error GoTo skdfjskjdsk
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDao_Editor.GerarResultSet("sp_helpdevice")
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
             If UCase(Trim(!device_name)) = UCase("BACKUP_DINNAMUS") Then
                 MultiLoja_BackupBaseProducao_LocalGravacaoBackup = !physical_name
                 Exit Function
              End If
              .MoveNext
       Wend
    End If
End With


Exit Function
skdfjskjdsk:
MsgBox Err.Description
Resume Next
End Function
Function MultiFilial_ServidorProducao() As ServidorSQL
On Error GoTo sdkjsdjk

Dim sServidorSQL_BaseProducao As New DAO_DinnamuS.ServidorSQL

With sServidorSQL_BaseProducao
    .Host = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG\", "Serv1")
    .Banco = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1\", "Banco")
    .Usuario = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")
    .senha = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha")
   
End With

Set MultiFilial_ServidorProducao = sServidorSQL_BaseProducao

Exit Function

sdkjsdjk:
MsgBox Err.Description
End Function


Public Function MultiFilial_BackupBaseProducao(sServidorSQLProducao As ServidorSQL) As Boolean
On Error GoTo skdfjskjdsk
With sServidorSQLProducao
        
     If Not ExecutaBackup(.Host, "Backup_DinnamuS", .Banco, .Usuario, .senha) Then Exit Function
     
End With

MultiFilial_BackupBaseProducao = True

Exit Function
skdfjskjdsk:
MsgBox Err.Description

End Function


Public Function MultiFilial_CRC_Arquivos(clArquivo As Collection, cNomeArquivoCRC As String) As Boolean
On Error GoTo kjskdjsk
Dim nHandle As Integer
Dim cConteudoArquivo As String
Dim nRetorno As Integer

For i = 1 To clArquivo.Count
    cConteudoArquivo = cConteudoArquivo & Dir(clArquivo(i)) & "=" & GetFileMD5HashCode(clArquivo(i)) & vbCrLf
Next

nHandle = CriarArquivo(cNomeArquivoCRC)

If nHandle <> 0 Then
   nRetorno = GravaLinhaNoArquivo(nHandle, cConteudoArquivo)
End If

Close #nHandle

If nRetorno <> 1 Then
    Exit Function
End If

MultiFilial_CRC_Arquivos = True


Exit Function
kjskdjsk:
MsgBox Err.Description
Resume Next
End Function
Public Function MultiFilial_GerarArquivoEnvio(cNomeArquivoEnvio As String) As Boolean
On Error GoTo kjskdjsk
Dim cConteudoArquivo As String

cConteudoArquivo = Base64Encode("DATAENVIO:" & Format(date, "MM/DD/YYYY") & ";HORAENVIO:" & Format(Time, "hhmmss"))

GravaArquivoComConteudo cNomeArquivoEnvio, cConteudoArquivo

MultiFilial_GerarArquivoEnvio = True

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function

Public Function MultiFilial_GerarArquivoInfo(cNomeArquivoInfo As String, nCodigoFilial As Integer, nCodigoLoja As Integer) As Boolean
On Error GoTo kjskdjsk
Dim cConteudoArquivo As String

cConteudoArquivo = MultiFilial_GerarInfoFilial(nCodigoFilial, nCodigoLoja)

GravaArquivoComConteudo cNomeArquivoInfo, cConteudoArquivo


MultiFilial_GerarArquivoInfo = True

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function
Public Function MultiFilial_GerarInfoFilial(nCodigoFilial As Integer, nCodigoLoja As Integer) As String
On Error GoTo kjskdjsk
Dim cConteudoArquivo As String

cConteudoArquivo = Base64Encode("CODIGOLOJA:" & nCodigoLoja & ";CODIGOFILIAL:" & nCodigoFilial)

MultiFilial_GerarInfoFilial = cConteudoArquivo

Exit Function
kjskdjsk:
MsgBox Err.Description

End Function

Public Function testerestauracao()

Dim cnConexaoBaseProducao As New ADODB.Connection
cnConexaoBaseProducao.CursorLocation = adUseClient
cnConexaoBaseProducao.Open "Provider=SQLOLEDB.1;Password=sa" & _
                    ";Persist Security Info=True;User ID=sa" & _
                    ";Initial Catalog=PRINCIPAL" & _
                    ";Data Source=pc_dinnamus"

AtualizarValoresChavesPrimarias cnConexaoBaseProducao, 1


End Function
Public Function MultiFilial_RestaurarBanco(cNomeArquivo As String, cNomeHost As String, cUsuario As String, cSenha As String) As Boolean
On Error GoTo skdjskdjk
Dim cnConexaoBaseProducao  As New ADODB.Connection
Dim clDadosStringMultiFilial As New Collection
Dim cConteudoArquivoInfo As String, cNomeArquivoEnvio As String
Dim cNomeArquivoInfo As String
Dim cRetornoBackup As String
Dim nCodigoLoja As Integer
Dim nCodigoFilial As Integer
Dim clDadosArquivoEnvio As New Collection
Dim cNomeArquivoBanco As String
If Not ExtractZipArquivo(cNomeArquivo, CurDir) Then
   MsgBox "Não foi possível descompactar os arquivos", vbExclamation
   Exit Function
End If

cNomeArquivoInfo = Replace(UCase(Dir(cNomeArquivo)), ".DAT", ".INFO")

cNomeArquivoEnvio = Replace(UCase(Dir(cNomeArquivo)), ".DAT", ".ENV")
    
cNomeArquivoBanco = Replace(UCase(Dir(cNomeArquivo)), ".DAT", ".BAK")
    
cConteudoArquivoInfo = LerArquivo(CurDir & "\" & cNomeArquivoInfo)

'MsgBox CurDir & "\" & cNomeArquivoInfo

Set clDadosStringMultiFilial = MultiFilial_TratarCodigoFilial(cConteudoArquivoInfo)

nCodigoLoja = clDadosStringMultiFilial("CodigoLoja")

nCodigoFilial = clDadosStringMultiFilial("CodigoFilial")

cRetornoBackup = RestauraBackup_2(CurDir & "\" & cNomeArquivoBanco, "PRINCIPAL", CurDir & "\BDPrincipal\PRINCIPAL.mdf", CurDir & "\BDPrincipal\PRINCIPAL_log.ldf", cUsuario, cSenha, cNomeHost)

cnConexaoBaseProducao.Open "Provider=SQLOLEDB.1;Password=" & cSenha & _
                    ";Persist Security Info=True;User ID=" & cUsuario & _
                    ";Initial Catalog=PRINCIPAL" & _
                    ";Data Source=" & cNomeHost

cnConexaoBaseProducao.CursorLocation = adUseClient

Set clDadosArquivoEnvio = MultiFilial_TratarDadosArquivoEnv(LerArquivo(CurDir & "\" & cNomeArquivoEnvio))

cnConexaoBaseProducao.BeginTrans

If ProcessarRegistrosRestauracao(cConteudoArquivoInfo, clDadosArquivoEnvio, nCodigoLoja, cnConexaoBaseProducao, nCodigoFilial) Then
   cnConexaoBaseProducao.CommitTrans
   
   MultiFilial_RestaurarBanco = True
Else
   cnConexaoBaseProducao.RollbackTrans
End If

cnConexaoBaseProducao.Close

Set cnConexaoBaseProducao = Nothing

Exit Function
skdjskdjk:
MsgBox Err.Description & " - MultiFilial_RestaurarBanco"

End Function
Function ProcessarRegistrosRestauracao(cConteudoArquivoInfo As String, clDadosArquivoEnvio As Collection, nCodigoLoja As Integer, cnConexaoSQL As ADODB.Connection, nCodigoFilial As Integer) As Boolean
On Error GoTo KJSKDJKS
Dim nCodigoLocalPadrao As Integer
Dim cDadosFilial As String

nCodigoLocalPadrao = cnConexaoSQL.Execute("select isnull(filialpadrao,0) filialpadrao from lojas where codigo=" & nCodigoFilial).Fields("filialpadrao").Value

SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva", Trim(CStr(nCodigoFilial))
   
SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "FilialAtiva", Trim(CStr(nCodigoLocalPadrao))

cDadosFilial = Base64Encode("CODIGOLOJA:" & nCodigoFilial & ";CODIGOFILIAL:" & nCodigoLocalPadrao)

cConteudoArquivoInfo = cDadosFilial

If cnConexaoSQL.Execute("select * from Sincronismo_DadosFilial").RecordCount = 0 Then
    cnConexaoSQL.Execute "insert into Sincronismo_DadosFilial (dadosdafilial) values ('" & cConteudoArquivoInfo & "')"
Else
    cnConexaoSQL.Execute "update Sincronismo_DadosFilial set dadosdafilial='" & cConteudoArquivoInfo & "'"
End If

cnConexaoSQL.Execute "delete from Sincronismo_Envio"

cnConexaoSQL.Execute "insert into Sincronismo_Receber(DataEnvio,HoraEnvio,DataRecebido,HoraRecebido,LojaOrigem) values ('" & Format(CDate(clDadosArquivoEnvio("DataEnvio")), "mm/dd/yy") & "','" & clDadosArquivoEnvio("HoraEnvio") & "','" & Format(date, "mm/dd/yy") & "','" & Time & "'," & nCodigoLoja & ")"

If Not AtualizarValoresChavesPrimarias(cnConexaoSQL, nCodigoFilial) Then Exit Function

'Set frmLimparBaseFilial.cnConexao = cnConexaoSQL

'frmLimparBaseFilial.Show 1

If cnConexaoSQL.Errors.Count > 0 Then Exit Function

ProcessarRegistrosRestauracao = True
Exit Function
KJSKDJKS:
MsgBox Err.Description & " - ProcessarRegistrosRestauracao"
Resume Next
End Function
Function AtualizarValoresChavesPrimarias(cnConexaoSQL As ADODB.Connection, nLoja As Integer) As Boolean
On Error GoTo KJSKDJKS
Dim rstTabela As New ADODB.Recordset
Dim nValorMaiorChavePrimaria As Long
Dim nCodigoMaiorSemOCodigoDaLoja As Long
Dim rstTmp As New ADODB.Recordset
cnConexaoSQL.Execute "delete from sequencialtabelas"

Set rstTabela = cnConexaoSQL.Execute("Select * from Sincronismo_Tabelas where enviardafilial=1 order by ordem")
With rstTabela
     If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
         
                    ' MsgBox .Fields("NomeTabela").Value
                   
                   Set rstTmp = cnConexaoSQL.Execute("select isnull(max(" & .Fields("ChavePrimaria").Value & "),0) MaiorValor from " & .Fields("NomeTabela").Value & " where cast(" & .Fields("ChavePrimaria").Value & " as varchar) like '" & nLoja & "%' and len(ltrim(rtrim(cast(" & .Fields("ChavePrimaria").Value & " as varchar))))>1")
                   
                   If rstTmp.RecordCount > 0 Then
                   
                        'MsgBox nValorMaiorChavePrimaria
                        
                        nValorMaiorChavePrimaria = rstTmp.Fields("MaiorValor").Value
                        
                        If nValorMaiorChavePrimaria > 0 Then
                            
                            nCodigoMaiorSemOCodigoDaLoja = Right(Trim(Str(nValorMaiorChavePrimaria)), Len(Trim(Str(nValorMaiorChavePrimaria))) - 1)
                                                       
                            If cnConexaoSQL.Execute("select 1 from sequencialtabelas where nometabela='" & .Fields("NomeTabela").Value & "'").RecordCount = 0 Then
                               cnConexaoSQL.Execute "insert into sequencialtabelas(NomeTabela,valor) values ('" & .Fields("NomeTabela").Value & "'," & nCodigoMaiorSemOCodigoDaLoja & ")"
                            Else
                               cnConexaoSQL.Execute "update sequencialtabelas set Valor=" & nCodigoMaiorSemOCodigoDaLoja & " where nometabela='" & .Fields("NomeTabela").Value & "'"
                            End If
                            
                        End If
                        
                   End If
                   .MoveNext
         Wend
     End If
End With

AtualizarValoresChavesPrimarias = True

Exit Function
KJSKDJKS:
MsgBox Err.Description & " - AtualizarValoresChavesPrimarias"
Resume Next
End Function
Function MultiFilial_TratarDadosArquivoEnv(cConteudoArquivo As String) As Collection
On Error GoTo KJSKDJKS
Dim clRetorno As New Collection
Dim vrString As Variant
Dim cStringDeCodificada  As String
Dim vrStringDeCodificada  As Variant

cStringDeCodificada = Base64Decode(cConteudoArquivo)
vrStringDeCodificada = Split(cStringDeCodificada, ";")

vrString = Split(vrStringDeCodificada(0), ":")
clRetorno.Add CDate(vrString(1)), vrString(0)

vrString = Split(vrStringDeCodificada(1), ":")
clRetorno.Add Format(vrString(1), "##:##:##"), vrString(0)

Set MultiFilial_TratarDadosArquivoEnv = clRetorno

Exit Function
KJSKDJKS:
MsgBox Err.Description
End Function
Function MultiFilial_TratarCodigoFilial(cStringCodificada As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrDadosFilial  As Variant
Dim vrDadosCampo  As Variant
Dim cString As String
cString = Replace(Replace(cStringCodificada, vbCr, ""), vbLf, "")
'MsgBox "string : " & cString
'MsgBox Base64Decode(cString)

vrDadosFilial = Split(Base64Decode(cString), ";")

vrDadosCampo = Split(vrDadosFilial(0), ":")

nCodigoLoja = CInt(vrDadosCampo(1))
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoLoja"

vrDadosCampo = Split(vrDadosFilial(1), ":")
clRetorno.Add CInt(vrDadosCampo(1)), "CodigoFilial"

Set MultiFilial_TratarCodigoFilial = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

Function MultiFilial_VerSeLojaEFilial2() As Integer
On Error GoTo aksjdaksjdak
Dim nCodigoFilial As Integer
'Dim cStringCNX As String
'Set cnConexao = New ADODB.Connection
Dim rstTmp As New ADODB.Recordset
'cStringCNX = MultiFilial_StringCNX(clDadosCNX("NomeHost"), clDadosCNX("NomeBanco"), clDadosCNX("NomeUsuario"), clDadosCNX("Senha"))

Set dDao_Editor = New DAO_DinnamuS.conexao
dDao_Editor.AbrirConexaoUniversal True
Set rstTmp = dDao_Editor.GerarResultSet("select isnull(DadosDaFilial,'') DadosDaFilial from Sincronismo_DadosFilial")
With rstTmp
     If .RecordCount > 0 Then
        Dim cDados As String
        cDados = .Fields("DadosDaFilial").Value
        If Len(Trim(cDados)) > 0 Then
            Dim clDados As New Collection
            Set clDados = MultiFilial_TratarCodigoFilial(cDados)
            nCodigoFilial = clDados("CodigoLoja")
        Else
            nCodigoFilial = 0
        End If
        
     End If
End With

dDao_Editor.FechaConexaoUniversal , True

MultiFilial_VerSeLojaEFilial2 = nCodigoFilial

Exit Function
aksjdaksjdak:
MsgBox Err.Description

End Function

Function MultiFilial_StringCNX(cNomeHost As String, cNomeBanco As String, cUsuario As String, cSenha As String) As String
On Error GoTo sdkjsjk

Dim cStringSQL As String
cStringSQL = "Provider=SQLOLEDB.1;Password=" & cSenha & _
                    ";Persist Security Info=True;User ID=" & cUsuario & _
                    ";Initial Catalog=" & cNomeBanco & _
                    ";Data Source=" & cNomeHost
                    
MultiFilial_StringCNX = cStringSQL

Exit Function

sdkjsjk:
MsgBox Err.Description

End Function
Function AjusteChaves()
    Dim dDao As New DAO_DinnamuS.conexao
    
    dDao.AbrirConexaoUniversal True
    
    AtualizarValoresChavesPrimarias dDao.GetObjetoConexao, 2
    
    dDao.FechaConexaoUniversal , True
 End Function

Function MultiFilial_DadosFilial_Atual(nCodigoLoja As Integer, nCodigoFilial As Integer) As String
On Error GoTo dklfjdkfjkd
Dim cStringDados As String

cStringDados = "CODIGOLOJA:" & nCodigoLoja & ";CODIGOFILIAL:" & nCodigoFilial

MultiFilial_DadosFilial_Atual = cStringDados

Exit Function
dklfjdkfjkd:
MsgBox Err.Description
End Function


