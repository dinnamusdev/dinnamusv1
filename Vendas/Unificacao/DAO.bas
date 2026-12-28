Attribute VB_Name = "mod_DAO"

Private rstNotasUnificadas As ADODB.Recordset
Private dDaoUnificacao As New DAO_DinnamuS.Conexao
Public Function Inicializar_Conexao_Unificacao() As Boolean
On Error GoTo dfkjdkj

If Not dDaoUnificacao_Obj().InicializaConexao("FILE NAME=cnxdinnamus.cnx", True) Then Exit Function

If Not maMetodosAuxiliares.Inicializar_DAO(dDaoUnificacao_Obj()) Then
   Exit Function
End If

If Not urUnificacao_RegrasDeNegocio.Inicializar_Class() Then Exit Function

Inicializar_Conexao_Unificacao = True


Exit Function
dfkjdkj:
MsgBox Err.Description

End Function

Public Function Terminar_Conexao_Unificacao() As Boolean
On Error GoTo dfkjdkj

Terminar_Conexao_Unificacao = dDaoUnificacao_Obj().FechaConexaoUniversal(, True)


Exit Function
dfkjdkj:
MsgBox Err.Description

End Function


Public Function dDaoUnificacao_Obj() As DAO_DinnamuS.Conexao
On Error GoTo dfkjdkj

Set dDaoUnificacao_Obj = dDaoUnificacao


Exit Function
dfkjdkj:
MsgBox Err.Description

End Function



