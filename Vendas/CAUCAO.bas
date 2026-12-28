Attribute VB_Name = "caucao"
Dim dDaoDinnamus As New DAO_DinnamuS.Conexao
Function Caucao_EncargosOperacionais(nLoja As Integer) As Currency
On Error GoTo sdskjdk

dDaoDinnamus.AbrirConexaoUniversal True

Caucao_EncargosOperacionais = Caucao_EncargosOperacionais_Acao(nLoja)

dDaoDinnamus.FechaConexaoUniversal , True

Exit Function
sdskjdk:
MsgBox Err.Description
End Function

Function Caucao_EncargosOperacionais_Acao(nLoja As Integer) As Currency
On Error GoTo sdskjdk

Dim rstTMp As ADODB.Recordset

Set rstTMp = dDaoDinnamus.GerarResultSet("select isnull(EncargosOperacionais,0) EncargosOperacionais from lojas where codigo=" & nLoja)

With rstTMp
    If .RecordCount > 0 Then
       .MoveFirst
       Caucao_EncargosOperacionais_Acao = CStr(!EncargosOperacionais)
    End If
End With

Exit Function
sdskjdk:
MsgBox Err.Description
End Function

