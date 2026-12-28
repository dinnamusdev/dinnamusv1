Attribute VB_Name = "Mod_Usuario"
Private cMensagemErroUsuario As String
Public Function Operador_MensagemAoUsuario() As String
        Operador_MensagemAoUsuario = cMensagemErroUsuario
End Function
Public Function Operadores_Listar() As ADODB.Recordset
On Error GoTo askdjaskj

Set Operadores_Listar = dDao_Editor.GerarResultSet("select * from Sincronismo_Usuario order by NomeUsuario")


Exit Function
askdjaskj:
MsgBox Err.Description
End Function


Public Function Operador_Incluir(uUsuario As Usuario) As Boolean
On Error GoTo aksjdaskj

With uUsuario
     If Operador_LoginNaoUtilizado(.Sigla) Then
        cMensagemErroUsuario = ""
        dDao_Editor.IniciarTransacao
        If Operador_Incluir_Acao(uUsuario) Then
           dDao_Editor.ConfirmarTransacao
           Operador_Incluir = True
        Else
           dDao_Editor.DesfazerTransacao
        End If
     Else
        cMensagemErroUsuario = "O login informado já foi utilizado"
     End If
End With


Exit Function
aksjdaskj:
MsgBox Err.Description
End Function
Public Function Operador_Incluir_Acao(uUsuario As Usuario) As Boolean
On Error GoTo aksjdaskj
Dim bRetorno As Boolean
With uUsuario
    
     bRetorno = dDao_Editor.ExecutarSQL("insert into Sincronismo_Usuario(Login,NomeUsuario,Senha) values('" & .Sigla & "','" & .Nome & "','" & .Senha & "')")
     
     If bRetorno Then
        bRetorno = dDao_Editor.ExecutarSQL("insert into Sincronismo_Usuario_Acesso(CodigoUsuario,CodigoModulo,Permitir)(select " & dDao_Editor.GerarResultSet("select @@identity CodigoUsuario")!CodigoUsuario & ",CodigoModulo,0 from Sincronismo_Usuario_ModulosDisponiveis)")
     End If
     
End With
If Not bRetorno Then cMensagemErroUsuario = dDao_Editor.MensagemErro

Operador_Incluir_Acao = bRetorno

Exit Function
aksjdaskj:
MsgBox Err.Description
End Function

Private Function Operador_LoginNaoUtilizado(cLogin As String, Optional nCodigoUsuario As Integer) As Boolean
On Error GoTo SKJDSKJ

If dDao_Editor.GerarResultSet("select 1 from Sincronismo_Usuario where login='" & cLogin & "'" & IIf(nCodigoUsuario > 0, " and CodigoUsuario<>" & nCodigoUsuario, "")).RecordCount = 0 Then
    Operador_LoginNaoUtilizado = True
End If

Exit Function
SKJDSKJ:
MsgBox Err.Description
End Function


Function Operador_Alterar(uUsuario As Usuario) As Boolean
On Error GoTo aksjdaskj

With uUsuario
    If Operador_LoginNaoUtilizado(.Sigla, .CodigoUsuario) Then
       Operador_Alterar = dDao_Editor.ExecutarSQL("update Sincronismo_Usuario set Login='" & .Sigla & "',NomeUsuario='" & .Nome & "',Senha='" & .Senha & "' where CodigoUsuario=" & .CodigoUsuario)
       If Not Operador_Alterar Then
          cMensagemErroUsuario = dDao_Editor.MensagemErro
       End If
    Else
       cMensagemErroUsuario = "O login informado já foi utilizado"
    End If
End With


Exit Function
aksjdaskj:
MsgBox Err.Description
End Function

Function Operador_Excluir(uUsuario As Usuario) As Boolean
On Error GoTo aksjdaskj

With uUsuario
     Operador_Excluir = dDao_Editor.ExecutarSQL("delete Sincronismo_Usuario where CodigoUsuario=" & .CodigoUsuario)
End With


Exit Function
aksjdaskj:
MsgBox Err.Description
End Function


Public Function Operador_Permissoes_Listar(nCodigoOperador As Integer) As ADODB.Recordset
On Error GoTo askdjaskj

Set Operador_Permissoes_Listar = dDao_Editor.GerarResultSet("select sumd.CodigoModulo, sumd.NomeModulo,sua.permitir from Sincronismo_Usuario_Acesso sua inner join Sincronismo_Usuario_ModulosDisponiveis sumd on sua.CodigoModulo=sumd.CodigoModulo where sua.CodigoUsuario=" & nCodigoOperador & "  order by id")

cMensagemErroUsuario = dDao_Editor.MensagemErro

Exit Function
askdjaskj:
MsgBox Err.Description
End Function



Public Function Operador_ModificarPermissoes(nCodigoOperador As Integer, nNodes As Nodes) As Boolean
On Error GoTo sdkjskjk

Dim bRetorno As Boolean
With dDao_Editor
      .IniciarTransacao
      bRetorno = Operador_ModificarPermissoes_Acao(nCodigoOperador, nNodes)
      If bRetorno Then
         .ConfirmarTransacao
      Else
         .DesfazerTransacao
         cMensagemErroUsuario = dDao_Editor.MensagemErro
      End If
End With




Operador_ModificarPermissoes = bRetorno


Exit Function
sdkjskjk:
MsgBox Err.Description

End Function
Public Function Operador_ModificarPermissoes_Acao(nCodigoOperador As Integer, nNodes As Nodes) As Boolean
On Error GoTo sdkjskjk
Dim cStringSQL As String
Dim bRetorno As Boolean
Dim nNode As Node
For Each nNode In nNodes
    cStringSQL = "update Sincronismo_Usuario_Acesso set Permitir=" & IIf(nNode.Image = 1, 0, 1) & " From Sincronismo_Usuario_Acesso where CodigoUsuario=" & nCodigoOperador & " and CodigoModulo=" & Replace(nNode.Key, "Mod", "")
    bRetorno = dDao_Editor.ExecutarSQL(cStringSQL)
    If Not bRetorno Then
       cMensagemErroUsuario = dDao_Editor.MensagemErro
    End If
Next

Operador_ModificarPermissoes_Acao = bRetorno


Exit Function
sdkjskjk:
MsgBox Err.Description

End Function

Public Function Operador_Localizar(cLogin As String, Optional cSenha As String) As Usuario
On Error GoTo askdasjk

Dim rstTmp As ADODB.Recordset
Dim uUsuario As New Usuario
If Not dDao_Editor.VerificarConexao() Then
   InicializarConexaoEditor
End If

Set rstTmp = dDao_Editor.GerarResultSet("select * from Sincronismo_Usuario where login='" & Replace(cLogin, "'", "") & "'" & IIf(Len(Trim(cSenha)) > 0, " and senha='" & Replace(cSenha, "'", "") & "'", ""))

With rstTmp
     If .RecordCount > 0 Then
         uUsuario.CodigoUsuario = !CodigoUsuario
         uUsuario.Nome = !NomeUsuario
         uUsuario.Sigla = !Login
     Else
         uUsuario.Nome = ""
     End If
End With

Set Operador_Localizar = uUsuario

Exit Function
askdasjk:
MsgBox Err.Description
End Function


Public Function Operador_VerificarPermissaoAcesso(nCodigoOperador As Integer, cIDModulo As String) As Boolean
On Error GoTo skdjskjdk

Dim bRetorno As Boolean

If dDao_Editor.GerarResultSet("select 1 from Sincronismo_Usuario su inner join Sincronismo_Usuario_Acesso sua on su.CodigoUsuario=sua.CodigoUsuario inner join Sincronismo_Usuario_ModulosDisponiveis sumd on sumd.CodigoModulo=sua.CodigoModulo where  sua.Permitir=1 and sumd.IdModulo='" & cIDModulo & "' and su.CodigoUsuario=" & nCodigoOperador).RecordCount > 0 Then
   bRetorno = True
End If
   
MensagemAoUsuario dDao_Editor.MensagemErro

Operador_VerificarPermissaoAcesso = bRetorno

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Public Function Operador_VerificarAcesso(nCodigoOperador As Integer, cIDModulo As String, cDescricaoModulo As String) As Boolean
On Error GoTo skdjskjdk

Dim bRetorno As Boolean

bRetorno = Operador_VerificarPermissaoAcesso(nCodigoOperador, cIDModulo)
If bRetorno Then
   Operador_VerificarAcesso = True
   Exit Function
End If

nCodigoOperador = Operador_Form_Identificacao(cDescricaoModulo).CodigoUsuario

bRetorno = Operador_VerificarPermissaoAcesso(nCodigoOperador, cIDModulo)

If bRetorno Then
   Operador_VerificarAcesso = True
   Exit Function
End If

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function




