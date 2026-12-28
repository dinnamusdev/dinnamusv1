VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LogarUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"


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

   




