Attribute VB_Name = "frmListarDirServidorSQL_Mod"
Public cPastaServidor As String
Private cCaminhoCompleto As String
Private sServidorSQL_Listar_Mod As ServidorSQL
Private dDaoTmp_Listar As New DAO_DinnamuS.DAO_Generico
Private rstTmp_Listar As New ADODB.Recordset


Private Function InicializarServidor(sServidorSQL_Listar As ServidorSQL) As Boolean
On Error GoTo ksdjsk

Set sServidorSQL_Listar_Mod = sServidorSQL_Listar

Set dDaoTmp_Listar = New DAO_DinnamuS.DAO_Generico

If Not dDaoTmp_Listar.InicializaConexao(sServidorSQL_Listar_Mod) Then
   MsgBox dDaoTmp_Listar.MensagemErro
   Exit Function
End If

InicializarServidor = True

Exit Function
ksdjsk:
MsgBox Err.Description

End Function
Public Function ObterListaDiretoriosServidorSQL(cPastaAtual As String, Optional sServidorSQL_Listar As ServidorSQL) As Collection
On Error GoTo skdjskdj

Dim clColecao As New Collection
Dim cStringSQL As String

If sServidorSQL_Listar_Mod Is Nothing Then
   If Not InicializarServidor(sServidorSQL_Listar) Then
      Set ObterListaDiretoriosServidorSQL = Nothing
      Exit Function
    End If
End If

cStringSQL = "exec master..xp_cmdshell 'dir " & Chr(34) & cPastaAtual & Chr(34) & " /ad/b'"
DoEvents
Set rstTmp_Listar = dDaoTmp_Listar.GerarResultSet(cStringSQL)

If Len(Trim(dDaoTmp_Listar.MensagemErro)) > 0 Then
   MsgBox dDaoTmp_Listar.MensagemErro
   Set ObterListaDiretoriosServidorSQL = Nothing
   Exit Function
End If
With rstTmp_Listar
     If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
                    If Not IsNull(!OUTPUT) Then
                       clColecao.Add CStr(!OUTPUT)
                    End If
                   .MoveNext
         Wend
     End If
End With

Set ObterListaDiretoriosServidorSQL = clColecao

Exit Function
skdjskdj:
MsgBox Err.Description
End Function


Public Function PastaServidorRemoto(sServidorConsulta As ServidorSQL) As String
On Error GoTo kfjdkj

cPastaServidor = ""
Set frmListaDirServidorSQL.sServidorSQListarForm = sServidorConsulta
frmListaDirServidorSQL.Show 1


PastaServidorRemoto = cPastaServidor

Exit Function
kfjdkj:
MsgBox Err.Description

End Function
