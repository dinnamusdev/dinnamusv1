Attribute VB_Name = "Module3"
Public ddaoDinnamus_cadpadrao As New DAO_DinnamuS.conexao

Function definirCadastroProdutoPadrao(nomeCadastroPAdrao As String, codigoUsuario As Long, CodigoProduto As Double) As Boolean
On Error GoTo akjdkasjk

ddaoDinnamus_cadpadrao.IniciarTransaction

If definirCadastroPadrao_Acao(nomeCadastroPAdrao, codigoUsuario, CodigoProduto) Then
    ddaoDinnamus_cadpadrao.GravarTransacao
    definirCadastroProdutoPadrao = True
Else
    ddaoDinnamus_cadpadrao.DefazerTransacao
End If

Exit Function
akjdkasjk:
MsgBox Err.Description
End Function


Function definirCadastroPadrao_Acao(nomeCadastroPAdrao As String, codigoUsuario As Long, CodigoProduto As Double) As Boolean
On Error GoTo akjdkasjk

If Not iniciarCadastroPadrao_para_o_usuario(nomeCadastroPAdrao, codigoUsuario) Then Exit Function

If Not definir_dados_cadastro_ao_padrao_do_usuario(nomeCadastroPAdrao, codigoUsuario, CodigoProduto) Then Exit Function

definirCadastroPadrao_Acao = True

Exit Function
akjdkasjk:
MsgBox Err.Description
End Function



Private Function definir_dados_cadastro_ao_padrao_do_usuario(nomeCadastroPAdrao As String, codigoUsuario As Long, CodigoProduto As Double) As Boolean
On Error GoTo skdskdj

Dim rstCadPradrao As ADODB.Recordset

Set rstCadPradrao = lista_cadastro_valor_padrao(nomeCadastroPAdrao)

If rstCadPradrao.RecordCount > 0 Then
   Dim rstDadosPadrao As ADODB.Recordset
   Dim rstDadosPadraoDetalhes As ADODB.Recordset
   Dim cadastro_valor_padrao_detalhe_usuario As Long
   Dim cQuery As String
   
   cQuery = Replace(rstCadPradrao.Fields("query_dados").Value, ":chaveunica", CodigoProduto)
   
   Set rstDadosPadrao = ddaoDinnamus_cadpadrao.GerarResultSet(cQuery)
   
   Set rstDadosPadraoDetalhes = lista_cadastro_valor_padrao_detalhe(nomeCadastroPAdrao)
   
   Dim rstDadosPadraoUsuario As ADODB.Recordset
   
   Set rstDadosPadraoUsuario = lista_cadastro_valor_padrao_detalhe_usuario(nomeCadastroPAdrao, codigoUsuario)
   
   While Not rstDadosPadraoDetalhes.EOF
   
        rstDadosPadraoUsuario.MoveFirst
        
        rstDadosPadraoUsuario.Find "id_cad_prod_val_pdr_det=" & rstDadosPadraoDetalhes.Fields("id").Value
        
        If Not rstDadosPadraoUsuario.EOF Then
           rstDadosPadraoUsuario.Fields("valor").Value = rstDadosPadrao.Fields(rstDadosPadraoDetalhes.Fields("campo").Value).Value
           rstDadosPadraoUsuario.UpdateBatch adAffectCurrent
        End If
        
        rstDadosPadraoDetalhes.MoveNext
   Wend
          
End If


definir_dados_cadastro_ao_padrao_do_usuario = True


Exit Function
skdskdj:
MsgBox Err.Description
End Function


Private Function iniciarCadastroPadrao_para_o_usuario(nomeCadastroPAdrao As String, codigoUsuario As Long) As Boolean
On Error GoTo akjdkasjk


Dim rstCadPradraoDet As ADODB.Recordset

Set rstCadPradraoDet = lista_cadastro_valor_padrao_detalhe(nomeCadastroPAdrao)

If rstCadPradraoDet.RecordCount = 0 Then
   MsgBox "Padrão de cadastro " & idCadastroPadrao & " não localizado", vbInformation
   Exit Function
End If

If Not iniciar_cadastro_padrao_usuario(nomeCadastroPAdrao, rstCadPradraoDet, codigoUsuario) Then
   MsgBox "Não foi possível iniciar o valores padrão para o usuario " & codigoUsuario, vbExclamation
   Exit Function
End If

iniciarCadastroPadrao_para_o_usuario = True

Exit Function
akjdkasjk:
MsgBox Err.Description
End Function
Public Function lista_cadastro_valor_padrao(nomeCadastroPAdrao As String) As ADODB.Recordset
On Error GoTo akjdkasjk

Dim rsttmmp As ADODB.Recordset

Set rsttmmp = ddaoDinnamus_cadpadrao.GerarResultSet("select cvp.* from cadastro_valor_padrao cvp where  cvp.ativo=1 and cvp.nome='" & nomeCadastroPAdrao & "'")

Set lista_cadastro_valor_padrao = rsttmmp
    

Exit Function
akjdkasjk:
MsgBox Err.Description

End Function



Private Function lista_cadastro_valor_padrao_detalhe(nomeCadastroPAdrao As String, Optional cNomeCampo As String) As ADODB.Recordset
On Error GoTo akjdkasjk

Dim rsttmmp As ADODB.Recordset

Set rsttmmp = ddaoDinnamus_cadpadrao.GerarResultSet( _
"select cvpd.* from cadastro_valor_padrao_detalhe cvpd, cadastro_valor_padrao cvp " & _
 "where" & _
"  cvp.ativo=1 and " & _
"  cvp.id=cvpd.id_cad_prod_val_pdr and cvp.nome='" & nomeCadastroPAdrao & "' " & _
IIf(cNomeCampo <> "", " and cvpd.campo='" & cNomeCampo & "'", "") & _
" order by cvpd.id")

Set lista_cadastro_valor_padrao_detalhe = rsttmmp
    

Exit Function
akjdkasjk:
MsgBox Err.Description

End Function

Private Function lista_cadastro_valor_padrao_detalhe_usuario(nomeCadastroPAdrao As String, codigoUsuario As Long) As ADODB.Recordset
On Error GoTo akjdkasjk

Dim rsttmmp As ADODB.Recordset

Set rsttmmp = ddaoDinnamus_cadpadrao.Gerar_ResultSet_Editaval( _
"  select cvpdud.* " & _
" from cadastro_valor_padrao_usuario cvpdu, cadastro_valor_padrao_usuario_detalhe cvpdud , cadastro_valor_padrao cvp," & _
"  cadastro_valor_padrao_detalhe cvpd  " & _
"  where  cvpdud.id_cadastro_valor_padrao_usuario=cvpdu.id and " & _
         "cvp.id=cvpd.id_cad_prod_val_pdr and " & _
         "cvpd.id=cvpdud.id_cad_prod_val_pdr_det and " & _
         "cvpdu.usuario = " & codigoUsuario & " and " & _
         " cvp.nome='" & nomeCadastroPAdrao & _
         "' order by cvp.id", adOpenDynamic, adLockOptimistic)

Set lista_cadastro_valor_padrao_detalhe_usuario = rsttmmp
    
Exit Function
akjdkasjk:
MsgBox Err.Description
    

End Function

Public Function lista_cadastro_valor_padrao_detalhe_usuario_2_valor_final(rstValorPadraoUsuario As ADODB.Recordset, nomeCadastroPAdrao As String, codigoUsuario As Long) As ADODB.Recordset
On Error GoTo akjdkasjk

Dim rstTmpFinalizado As New ADODB.Recordset

With rstTmpFinalizado
     .Fields.Append "id", adInteger
     .Fields.Append "descricao", adVarChar, 1000
     .Fields.Append "valor", adVarChar, 1000
     .Fields.Append "ativo", adBoolean
     
End With
    
rstTmpFinalizado.Open , , adOpenStatic, adLockOptimistic
Dim rstTmpDadosCombo As ADODB.Recordset
With rstValorPadraoUsuario
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
            rstTmpFinalizado.AddNew
            rstTmpFinalizado.Fields("id").Value = .Fields("id").Value
            rstTmpFinalizado.Fields("descricao").Value = IIf(IsNull(.Fields("descricao").Value), "", .Fields("descricao").Value)
            If .Fields("ui_componente_tipo").Value = "dbcombo" Then
            
                Set rstTmpDadosCombo = obter_resultset_ui_combo(.Fields("campo").Value, nomeCadastroPAdrao, codigoUsuario)
                If rstTmpDadosCombo.RecordCount > 0 Then
                    rstTmpDadosCombo.MoveFirst
                    If Len(Trim(.Fields("valor").Value)) > 0 Then
                        rstTmpDadosCombo.Find .Fields("ui_componente_combo_query_field_value").Value & "=" & .Fields("valor").Value
                        If Not rstTmpDadosCombo.EOF Then
                            rstTmpFinalizado.Fields("valor").Value = rstTmpDadosCombo.Fields(.Fields("ui_componente_combo_query_field_name").Value).Value
                        End If
                    Else
                       rstTmpFinalizado.Fields("valor").Value = ""
                    End If
                End If
                
                
            Else
                rstTmpFinalizado.Fields("valor").Value = IIf(IsNull(.Fields("valor").Value), "", .Fields("valor").Value)
                If .Fields("campo_tipo").Value = "booleano" Then
                    rstTmpFinalizado.Fields("valor").Value = IIf(rstTmpFinalizado.Fields("valor").Value = "True", "ATIVADO", "inativo")
                End If
                
            End If
            rstTmpFinalizado.Fields("ativo").Value = IIf(IsNull(.Fields("ativo").Value), False, .Fields("ativo").Value)
       
            .MoveNext
       Wend
    End If
End With

Set lista_cadastro_valor_padrao_detalhe_usuario_2_valor_final = rstTmpFinalizado
Exit Function
akjdkasjk:
MsgBox Err.Description

End Function
Public Function lista_cadastro_valor_padrao_detalhe_usuario_2(nomeCadastroPAdrao As String, codigoUsuario As Long) As ADODB.Recordset
On Error GoTo akjdkasjk

Dim rsttmmp As ADODB.Recordset

Set rsttmmp = ddaoDinnamus_cadpadrao.GerarResultSet("  select cvpdud.* , cvpd.campo, cvpd.descricao, ui_componente_tipo, ui_componente_tam, ui_componente_combo_query, ui_componente_combo_query_field_value, " & _
                      " ui_componente_combo_query_field_name , campo_tipo , ui_componente_mascara " & _
" from cadastro_valor_padrao_usuario cvpdu, cadastro_valor_padrao_usuario_detalhe cvpdud , cadastro_valor_padrao cvp," & _
"  cadastro_valor_padrao_detalhe cvpd  " & _
"  where  cvpdud.id_cadastro_valor_padrao_usuario=cvpdu.id and " & _
         "cvp.id=cvpd.id_cad_prod_val_pdr and " & _
         "cvpd.id=cvpdud.id_cad_prod_val_pdr_det and " & _
         "cvpdu.usuario = " & codigoUsuario & " and " & _
         " cvp.nome='" & nomeCadastroPAdrao & _
         "' order by cvp.id")




Set lista_cadastro_valor_padrao_detalhe_usuario_2 = rsttmmp
    
Exit Function
akjdkasjk:
MsgBox Err.Description
    

End Function

Private Function iniciar_cadastro_padrao_usuario(nomeCadastroPAdrao As String, rstCadastroPadraoDet As ADODB.Recordset, codigoUsuario As Long) As Boolean
On Error GoTo akjdkasjk

Dim cadastro_valor_padrao_usuario_PK As Long
Dim cadastro_valor_padrao_detalhe_usuario_PK As Long


Dim rstCadasreoPadraoUsuario As ADODB.Recordset

Set rstCadasreoPadraoUsuario = lista_cadastro_valor_padrao_detalhe_usuario(nomeCadastroPAdrao, codigoUsuario)

If rstCadasreoPadraoUsuario.RecordCount = 0 Then
    cadastro_valor_padrao_usuario_PK = GerarNovoCodigoTabela(ddaoDinnamus_cadpadrao.GetObjetoConexao.ConnectionString, "cadastro_valor_padrao_usuario")

    ddaoDinnamus_cadpadrao.ExecutaSQL ("INSERT INTO cadastro_valor_padrao_usuario " & _
                      "(id, id_cadastro_padrao_detalhe, usuario) " & _
                       "VALUES(" & cadastro_valor_padrao_usuario_PK & ", " & rstCadastroPadraoDet.Fields("id_cad_prod_val_pdr").Value & ", " & codigoUsuario & ")")
                       
Else

    cadastro_valor_padrao_usuario_PK = rstCadasreoPadraoUsuario.Fields("id_cadastro_valor_padrao_usuario").Value

End If


While Not rstCadastroPadraoDet.EOF
    
    
    If ddaoDinnamus_cadpadrao.GerarResultSet("select 1 from cadastro_valor_padrao_usuario cvpu,cadastro_valor_padrao_usuario_detalhe cvpud " & _
         "  where cvpu.id=cvpud.id_cadastro_valor_padrao_usuario and " & _
                 " cvpu.usuario=" & CodUsuario & " and " & _
                 " cvpud.id_cad_prod_val_pdr_det=" & rstCadastroPadraoDet.Fields("id").Value).RecordCount = 0 Then
                
        cadastro_valor_padrao_detalhe_usuario_PK = GerarNovoCodigoTabela(ddaoDinnamus_cadpadrao.GetObjetoConexao.ConnectionString, "cadastro_valor_padrao_detalhe_usuario")
        
        ddaoDinnamus_cadpadrao.ExecutaSQL _
            "INSERT INTO cadastro_valor_padrao_usuario_detalhe(id, id_cadastro_valor_padrao_usuario, id_cad_prod_val_pdr_det,  valor, ativo) " & _
            "VALUES     (" & cadastro_valor_padrao_detalhe_usuario_PK & ", " & _
                            cadastro_valor_padrao_usuario_PK & "," & _
                            rstCadastroPadraoDet.Fields("id").Value & "," & _
                            "'', 1)"
                        
    End If
    rstCadastroPadraoDet.MoveNext
        
        
Wend

iniciar_cadastro_padrao_usuario = True
    
Exit Function
akjdkasjk:
MsgBox Err.Description
End Function


Public Function definir_valores_padrao_ao_produto(nomepadrao As String, codigoUsuario As Long, CodigoProduto As Double) As Boolean
On Error GoTo sdkjskdj

Dim rstPadraoUsuario As ADODB.Recordset
Dim rstCadproduto As ADODB.Recordset
Set rstPadraoUsuario = lista_cadastro_valor_padrao_detalhe_usuario_2(nomepadrao, codigoUsuario)
Dim cNomeCampo As String

If rstPadraoUsuario.RecordCount > 0 Then
    Set rstCadproduto = ddaoDinnamus_cadpadrao.Gerar_ResultSet_Editaval("select * from cadproduto where codigo=" & CodigoProduto, adOpenDynamic, adLockOptimistic)
    If rstCadproduto.RecordCount > 0 Then
        While Not rstPadraoUsuario.EOF
            If rstPadraoUsuario.Fields("ativo").Value Then
                cNomeCampo = rstPadraoUsuario.Fields("campo").Value
                rstCadproduto.Fields(rstPadraoUsuario.Fields("campo").Value).Value = rstPadraoUsuario.Fields("valor").Value
                rstCadproduto.UpdateBatch adAffectCurrent
            End If
            rstPadraoUsuario.MoveNext
        Wend
    Else
        MsgBox "Não foi possível acesso o cadasto do produto", vbExclamation
    End If
Else
   MsgBox "Não foi possível localizar o padrão de cadastro para esse usuário", vbExclamation
End If


Exit Function
sdkjskdj:
MsgBox Err.Description & " - campo : " & cNomeCampo
End Function


Public Function obter_resultset_ui_combo(nomecampo As String, nomeCadastroPAdrao As String, codigoUsuario As Long) As ADODB.Recordset
On Error GoTo sdkjskdj

Dim rstTmp As ADODB.Recordset
Set rstTmp = ddaoDinnamus_cadpadrao.GerarResultSet("select ui_componente_combo_query from cadastro_valor_padrao_detalhe where campo='" & nomecampo & "'")
If rstTmp.RecordCount > 0 Then
   Dim cSQL As String
   Dim clDependencias As MatchCollection
   
   cSQL = rstTmp.Fields("ui_componente_combo_query").Value
   
   Set clDependencias = obter_dependencias_query(cSQL)
   If clDependencias.Count > 0 Then
       cSQL = definir_dependencias_query(cSQL, clDependencias, nomeCadastroPAdrao, codigoUsuario)
       
       If Len(Trim(cSQL)) = 0 Then
          Exit Function
       End If
   End If
      
   Set obter_resultset_ui_combo = ddaoDinnamus_cadpadrao.GerarResultSet(cSQL)
Else
    MsgBox "Não foi possível obter a query do datacombo", vbExclamation
End If


Exit Function
sdkjskdj:
MsgBox Err.Description

End Function

Private Function definir_dependencias_query(cSQL As String, clDependencias As MatchCollection, nomeCadastroPAdrao As String, codigoUsuario As Long) As String
On Error GoTo sdkjskdj
Dim dependenciaNome As String
Dim DependenciaCampo As String
Dim DependenciaMetadado As String
Dim DependenciaValor As String
Dim DependenciaId As Integer
Dim rstTmp As ADODB.Recordset
For i = 0 To clDependencias.Count - 1

    DependenciaMetadado = clDependencias.Item(i)
    
    DependenciaCampo = Replace(Replace(DependenciaMetadado, "<dep:", ""), ">", "")
    
    Set rstTmp = lista_cadastro_valor_padrao_detalhe(nomeCadastroPAdrao, DependenciaCampo)
    
    DependenciaId = rstTmp.Fields("id").Value
    
    DependenciaValor = obter_valor_padrao_usuario(nomeCadastroPAdrao, DependenciaId, codigoUsuario)
    
    If Len(Trim(DependenciaValor)) = 0 Then
       MsgBox "Esse campo possui uma dependência [ " & rstTmp.Fields("descricao").Value & " ] que ainda não foi definida. Defina esse valor primeiro e depois volte", vbExclamation
       Exit Function
    End If
    
    
    cSQL = Replace(cSQL, DependenciaMetadado, DependenciaValor)
        
Next

definir_dependencias_query = cSQL

Exit Function
sdkjskdj:
MsgBox Err.Description

End Function
Private Function obter_dependencias_query(cSQL As String) As MatchCollection
On Error GoTo asajsja
Dim clDependencias As New Collection
Dim expresao As New RegExp
Dim resultado As MatchCollection
expresao.IgnoreCase = True
expresao.Global = True
expresao.Pattern = "\<dep:\w+>"

Set obter_dependencias_query = expresao.Execute(cSQL)

Exit Function
asajsja:
MsgBox Err.Description

End Function
Public Function alterar_valor_padrao_usuario(nomeCadastroPAdrao As String, id_campo As String, novo_valor, ativo As Boolean, codigoUsuario As Long) As Boolean
On Error GoTo skdjskjd

Dim rstTmp As ADODB.Recordset
Set rstTmp = lista_cadastro_valor_padrao_detalhe_usuario(nomeCadastroPAdrao, codigoUsuario)
If rstTmp.RecordCount > 0 Then
   rstTmp.MoveFirst
   rstTmp.Find "id_cad_prod_val_pdr_det=" & id_campo
   If Not rstTmp.EOF Then
      rstTmp.Fields("valor").Value = novo_valor
      rstTmp.Fields("ativo").Value = ativo
      
      rstTmp.UpdateBatch adAffectCurrent
      alterar_valor_padrao_usuario = True
   End If
   
End If

Exit Function
skdjskjd:
MsgBox Err.Description

End Function


Public Function obter_valor_padrao_usuario(nomeCadastroPAdrao As String, id_campo As Integer, codigoUsuario As Long) As String
On Error GoTo skdjskjd

Dim rstTmp As ADODB.Recordset
Set rstTmp = lista_cadastro_valor_padrao_detalhe_usuario(nomeCadastroPAdrao, codigoUsuario)
If rstTmp.RecordCount > 0 Then
   rstTmp.MoveFirst
   rstTmp.Find "id_cad_prod_val_pdr_det=" & id_campo
   If Not rstTmp.EOF Then
      obter_valor_padrao_usuario = rstTmp.Fields("valor").Value
   End If
End If

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

