Attribute VB_Name = "Module1"
Public dDaoDinnamus As New DAO_DinnamuS.DAO_Generico

Function ListarBancos_Servidor() As Collection
On Error GoTo kjdksj

Set ListarBancos_Servidor = ListaBancos()


Exit Function
kjdksj:
MsgBox Err.Description

          
End Function


Function ListaBancos() As Collection
On Error GoTo kjskdjsk

Dim clListaBancos As New Collection
Dim rstBancos As ADODB.Recordset
Dim cNomeBanco As String

Set rstBancos = dDaoDinnamus.GerarResultSet("sp_helplogins")

Set rstBancos = rstBancos.NextRecordset()

With rstBancos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
        
                  If !UserName = "Usuario_DinnamuS" Then
                     cNomeBanco = CStr(!dbname)
                     clListaBancos.Add cNomeBanco
                  End If
        
                  .MoveNext
                  
        Wend
     End If
     
End With

Set ListaBancos = clListaBancos


Exit Function
kjskdjsk:
MsgBox Err.Description

End Function


Function ListarTabelas(cNomeBanco As String) As Collection
On Error GoTo sdjskj
Dim rstTmp As ADODB.Recordset
Dim clListaTabelas As New Collection
Dim cStringSQL As String
Dim cStringConexao As String
Dim cTabelasNaoIncluidas As String
cTabelasNaoIncluidas = TabelasNaoIncluidas()
cStringConexao = SubstituiBancoStringConexao(dDaoDinnamus.ObjetoConexao.ConnectionString, cNomeBanco)
If Len(Trim(cStringConexao)) > 0 Then
   With dDaoDinnamus
        .TerminaConexao
        .ObjetoConexao = cStringConexao
        With .ObjetoConexao
             .Open
             .CursorLocation = adUseClient
        End With
   End With
End If

Set rstTmp = dDaoDinnamus.GerarResultSet("select name from " & cNomeBanco & "..sysobjects  where xtype='U' and not name in (" & cTabelasNaoIncluidas & ") order by name")

With rstTmp
     If .RecordCount > 0 Then
        
        .MoveFirst
         While Not .EOF
               
               clListaTabelas.Add CStr(!Name)
               .MoveNext
         Wend
     End If
     
     
End With

Set ListarTabelas = clListaTabelas


Exit Function
sdjskj:
MsgBox Err.Description
Resume Next
End Function

Function SubstituiBancoStringConexao(cStringConexao As String, cNomeBanco As String) As String
On Error GoTo dkfjdkj
Dim vrListaDadosConexao As Variant
Dim nIndice As Integer
nIndice = -1
vrListaDadosConexao = Split(cStringConexao, ";")

For i = 0 To UBound(vrListaDadosConexao) - 1
    If UCase(vrListaDadosConexao(i)) Like "INITIAL CATALOG=*" And UCase(vrListaDadosConexao(i)) <> "INITIAL CATALOG=" & UCase(cNomeBanco) Then
       nIndice = i
    End If
Next
If nIndice > -1 Then
   SubstituiBancoStringConexao = Replace(cStringConexao, vrListaDadosConexao(nIndice), "INITIAL CATALOG=" & UCase(cNomeBanco))
End If

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function


Public Function TabelasNaoIncluidas() As String
On Error GoTo dkjskjk

Dim vrDados As Variant
Dim cString As String
vrDados = Split(LerArquivo("Sincronismo_Tabelas_NaoIncluidas.txt"), vbLf & vbCr)



For i = 0 To UBound(vrDados) - 1
    If Len(Trim(UBound(vrDados))) > 0 Then
       cString = cString & "'" & vrDados(i) & "'" & ","
    End If
    
Next

TabelasNaoIncluidas = Left(cString, Len(cString) - 1)

Exit Function
dkjskjk:
MsgBox Err.Description
End Function

