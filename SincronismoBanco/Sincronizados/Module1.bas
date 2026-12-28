Attribute VB_Name = "RST_Transacoes"
Private nUltimaTransacaoLida As Long
Private rstRepositorio As ADODB.Recordset
Public cMensagemErro As String
'Public rstTransacoes As New ADODB.Recordset
Public cStringSQLRepositorio As String


Public Function Repositorio() As ADODB.Recordset
On Error GoTo skdjskj
cStringSQLRepositorio = "select top 50 * from Sincronismo_TransacoesRealizadas order by IdentificadorDeProcesso desc"

Set rstRepositorio = dDao_Editor.GerarResultSet(cStringSQLRepositorio)

Set Repositorio = rstRepositorio

Exit Function
skdjskj:
MensagemAoUsuario Err.Description, "Erro"
End Function

Public Function Repositorio_UltimaTransacao() As Long
On Error GoTo lfkjdlkl


Repositorio_UltimaTransacao = CDbl(dDao_Editor.GerarResultSet("select isnull(max(IdentificadorDeProcesso),0) IdentificadorDeProcesso from Sincronismo_TransacoesRealizadas ")!IdentificadorDeProcesso)



Exit Function
lfkjdlkl:
MensagemAoUsuario Err.Description, "Erro"


End Function

 
Public Function Repositorio_VerificarUltimaTransacao_Lida() As Boolean
On Error GoTo lfkjdlkl
With rstRepositorio
    If .RecordCount > 0 Then
        If nUltimaTransacaoLida <> !IdentificadorDeProcesso Then
           nUltimaTransacaoLida = !IdentificadorDeProcesso
           Repositorio_VerificarUltimaTransacao_Lida = True
        End If
    End If
End With
Exit Function
lfkjdlkl:
MensagemAoUsuario Err.Description, "Erro"


End Function


