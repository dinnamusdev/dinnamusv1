Attribute VB_Name = "IdentificarUsuario"
Public nUsuarioIDentificado As Integer
Public Function IdentificarUsuarioDinnamuS() As Integer
On Error GoTo kjksdjks

nUsuarioIDentificado = 0

frmIdentificarUsuario.Show 1

IdentificarUsuarioDinnamuS = nUsuarioIDentificado

Exit Function
kjksdjks:
MsgBox Err.Description

End Function
   



Private Function IdentificarUsuario(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj

dDaoDinnamus.AbrirConexaoUniversal True

Set IdentificarUsuario = IdentificarUsuario_SQL(uUsuario)

dDaoDinnamus.FechaConexaoUniversal , True

Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function

Private Function IdentificarUsuario_SQL(uUsuario As Usuario) As Usuario
On Error GoTo dkfjdkfj
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("select codigo,nome from usuario where sigla='" & uUsuario.sigla & "' " & IIf(Len(Trim(uUsuario.senha)) > 0, " and senha='" & uUsuario.senha & "'", ""))

With rstTmp
     If .RecordCount = 1 Then
        uUsuario.Codigo = !Codigo
        uUsuario.Nome = !Nome
     Else
        uUsuario.Codigo = 0
     End If
End With

Set IdentificarUsuario_SQL = uUsuario

Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function

   








