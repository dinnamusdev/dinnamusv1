Attribute VB_Name = "Module3"

Private dDaoModCadastro As New DAO_DinnamuS.conexao

Public Function Iniciar_DaoCadastro() As Boolean
On Error GoTo skdjskj

Iniciar_DaoCadastro = dDaoModCadastro.AbrirConexaoUniversal(True)


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function get_DaoCadastro() As DAO_DinnamuS.conexao
On Error GoTo skdjskj

Set get_DaoCadastro = dDaoModCadastro


Exit Function
skdjskj:
MsgBox Err.Description
End Function


Public Function Fechar_DaoCadastro() As Boolean
On Error GoTo skdjskj

Fechar_DaoCadastro = dDaoModCadastro.FechaConexaoUniversal(, True)


Exit Function
skdjskj:
MsgBox Err.Description
End Function






 Public Function NivelSuperior(cContas As String) As String
 On Error GoTo kjkdfjk
 Dim cNivel As String
 
 Dim nPos As Integer
 
         cNivel = ""
         For i = Len(cContas) To 1 Step -1
             cLetra = Mid(cContas, i, 1)
             If cLetra = "." Then
                nPos = i - 1
                cNivel = Left(cContas, nPos)
                Exit For
             End If
         Next
         NivelSuperior = cNivel
         
Exit Function
kjkdfjk:
MsgBox Err.Description

End Function
