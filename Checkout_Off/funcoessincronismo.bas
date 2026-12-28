Attribute VB_Name = "Module3"
Function CheckOut_Off_SincronizarCadastroBasicos(conn_Universal As ADODB.Connection, tmp_rst_Origem As ADODB.Recordset) As Boolean
On Error GoTo fdfjhdjhf

Dim clTabelasBasicas As New Collection
clTabelasBasicas.Add "Lojas.Lojas.Codigo"
clTabelasBasicas.Add "Grupo.Grupo.ChaveUnica"
clTabelasBasicas.Add "SubGrupo.SubGrupo.ChaveUnica"
clTabelasBasicas.Add "Cores.Cores.IdUnico"
clTabelasBasicas.Add "Fornecedores.Fornecedores.IdUnico"
clTabelasBasicas.Add "Fabricantes.Fabricante.IdUnico"
clTabelasBasicas.Add "Grade.Grade.IdUnico"
clTabelasBasicas.Add "TabGrade.ItensTabGrade.IdUnico"
clTabelasBasicas.Add "Produto.Cadproduto.Chaveunica"
clTabelasBasicas.Add "Itensgrade.ItensgradeProduto.Chaveunica"
clTabelasBasicas.Add "TabelaDePreco.TabelaDePreco.IdUnico"
clTabelasBasicas.Add "ItensTabeladePreco.ItensTabelaPreco.ChaveUnica"
clTabelasBasicas.Add "FORNECEPRODUTOS.FORNECEPRODUTO.ChaveUnica"
clTabelasBasicas.Add "Filial.Filial.CodigoLoja"
clTabelasBasicas.Add "EstoqueFilial.EstoqueFilial.Id"


Dim cNomeArquivo As String

Dim cNomeTabela As String
Dim cNomeCampo As String

Dim cChaveConsulta As String
Dim cStringSQL As String
'Dim tmp_rst_Origem As New ADODB.Recordset
Dim tmp_rst_Destino As New ADODB.Recordset
Dim bCampoChaveUnica As Boolean
 
For i = 1 To clTabelasBasicas.Count
    'obtem a informação transferida
    
    aDadosTabela = Split(clTabelasBasicas(i), ".")
    cNomeTabela = aDadosTabela(1)
    cNomeCampo = aDadosTabela(2)
    cNomeArquivo = aDadosTabela(0)
    Dim cNomeChaveUnica As String
    Dim cValorChaveUnica As Long
    'Set tmp_rst_Origem = MontaRecordSetApartirDoArquivoXML(cNomeArquivo, CStr(nCodigoTransferencia))
    With tmp_rst_Origem
         If .RecordCount > 0 Then
            .MoveFirst
            
            'cStringSQL = "SET IDENTITY_INSERT " & cNomeTabela & " ON"
            'conn_Universal.Execute cStringSQL, , adCmdText
    
            While Not .EOF
                       
                      For j = 0 To tmp_rst_Origem.Fields.Count - 1
                          If tmp_rst_Origem.Fields(j).Properties(5).Value = True Then
                             cNomeChaveUnica = tmp_rst_Origem.Fields(j).Name
                             cValorChaveUnica = tmp_rst_Origem.Fields(j).Value
                             Exit For
                          End If
                      Next
                      If Len(Trim(cNomeChaveUnica)) = 0 Then
                         MsgBox "Foi encontrado uma inconsistencia na tabela " & cNomeTabela & String(2, vbCrLf) & "Favor solicitar um sincronismo para o deposito" & String(2, vbCrLf) & "Esta Transferência não será recebida, enquanto a pendencia não for resolvida", vbInformation
                         SincronizarCadastroBasicos = False
                         Exit Function
                      End If
                      
                      cStringSQL = "select * from " & cNomeTabela & " where " & cNomeChaveUnica & "=" & cValorChaveUnica
                      
                      If conn_Universal.Execute(cStringSQL).RecordCount = 0 Then
                         cString = MontaStringInsert(tmp_rst_Origem, cNomeTabela, nLojaRec, conn_Universal, 0)
                      Else
                         If Not bAtualizaTabelaDePrecoProdutosExistentes Then
                            If UCase(cNomeTabela) <> UCase("ItensTabelaPreco") Then
                               cString = MontaStringUpdate(tmp_rst_Origem, cNomeTabela, conn_Universal)
                            End If
                         Else
                            cString = MontaStringUpdate(tmp_rst_Origem, cNomeTabela, conn_Universal)
                         End If
                      End If
                      If Len(Trim(cString)) > 0 Then
                         conn_Universal.Execute cString
                         cString = ""
                      End If
                      cNomeChaveUnica = ""
                       
                      .MoveNext
            Wend
            'cStringSQL = "SET IDENTITY_INSERT " & cNomeTabela & " OFF"
            'conn_Universal.Execute (cStringSQL)
         End If
         
    End With
    
Next

CheckOut_Off_SincronizarCadastroBasicos = True


Exit Function
fdfjhdjhf:
MsgBox "Informe esta Mensagem ao Suporte DTI" & String(2, vbCrLf) & Err.Description & vbCrLf & cString, vbInformation, "Suporte DTI"
'Resume Next ' retirar isto daqui
  
End Function


Private Sub Drive1_Change()
On Error GoTo skjsdkj

Dir1.Path = Drive1.Drive

Exit Sub
skjsdkj:
MsgBox Err.Description
Dir1.Path = "c:\"
Drive1.Drive = "C:\"
Resume Next

End Sub
Function VerificarExistenciaCampoNoBancoDestino(cNomeCampo As String, cNomeTabela As String, cnConexao As ADODB.Connection) As Boolean
On Error GoTo dskfdfkjj


Dim cStringSQL As String
cStringSQL = "SELECT  distinct 1" & _
             "FROM         syscolumns INNER JOIN  sysobjects ON syscolumns.id = sysobjects.id " & _
             "where  sysobjects.name='" & cNomeTabela & "' and syscolumns.name='" & cNomeCampo & "'"
             
If cnConexao.Execute(cStringSQL).RecordCount = 1 Then
   VerificarExistenciaCampoNoBancoDestino = True
End If






Exit Function
dskfdfkjj:
MsgBox Err.Description
Resume Next


End Function
Function MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLojaRecepcao As Integer, cnConecao As ADODB.Connection, nCodigoFilial As Integer) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String



cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To rstOrigemDosDados.Fields.Count - 1
     
     If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
           cStringInsert2 = cStringInsert2 & rstOrigemDosDados.Fields(i).Name
           
           If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
              rstOrigemDosDados.Fields(i).Type = adChar Or _
              rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
              rstOrigemDosDados.Fields(i).Type = adDate Or _
              rstOrigemDosDados.Fields(i).Type = adDBDate Or _
              rstOrigemDosDados.Fields(i).Type = adDBTime Or _
              rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
              rstOrigemDosDados.Fields(i).Type = adDBTime Or _
              rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
              If rstOrigemDosDados.Fields(i).Type = 135 Then
                 cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
              Else
                 cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
              End If
           Else
              If UCase(rstOrigemDosDados.Fields(i).Name) = "LOJA" Or UCase(rstOrigemDosDados.Fields(i).Name) = "CODIGOLOJA" Then
                 cCampo = nLojaRecepcao
              Else
                 If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                    cCampo = "Null"
                 Else
                    If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                       cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                    Else
                       If rstOrigemDosDados.Fields(i).Type = adCurrency Or rstOrigemDosDados.Fields(i).Type = adDouble Or rstOrigemDosDados.Fields(i).Type = adDecimal Then  'troca a (,) pelo (.)
                          cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                       Else
                          cCampo = rstOrigemDosDados.Fields(i).Value
                       End If
                    End If
                 End If
              End If
           End If
           
           cStringInsert3 = cStringInsert3 & cCampo
           If i < rstOrigemDosDados.Fields.Count - 1 Then ' colocar o separadores
               cStringInsert2 = cStringInsert2 & ","
               cStringInsert3 = cStringInsert3 & ","
           End If
     End If
                     
           

Next

If Right(Trim(cStringInsert2), 1) = "," Then
  cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
End If
If Right(Trim(cStringInsert3), 1) = "," Then
  cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
End If

MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

Exit Function

dsdskds:
MsgBox Err.Description


End Function
Function MontaStringUpdate(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, cnConecao As ADODB.Connection, Optional cNomeChaveUnica As String, Optional nValorChaveUnica As Long) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim cCampo As String

'If cNomeTabelaInsert = "Filial" Then MsgBox "pare"

For i = 0 To rstOrigemDosDados.Fields.Count - 1
   If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
        cStringInsert2 = rstOrigemDosDados.Fields(i).Name
        If rstOrigemDosDados.Fields(i).Properties(5).Value = True Then  ' Campo auto-incrementavel
            
           cNomeChaveUnica = rstOrigemDosDados.Fields(i).Name
           nValorChaveUnica = rstOrigemDosDados.Fields(i).Value
        Else
          If UCase(rstOrigemDosDados.Fields(i).Name) <> "LOJA" And UCase(rstOrigemDosDados.Fields(i).Name) <> "CODIGOLOJA" And UCase(rstOrigemDosDados.Fields(i).Name) <> "CODIGOFILIAL" Then
               If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
                  rstOrigemDosDados.Fields(i).Type = adChar Or _
                  rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
                  rstOrigemDosDados.Fields(i).Type = adDate Or _
                  rstOrigemDosDados.Fields(i).Type = adDBDate Or _
                  rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
                  rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
                  If rstOrigemDosDados.Fields(i).Type = 135 Then
                     cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
                  Else
                     cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
                  End If
               Else
                 
                       If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                          cCampo = "Null"
                       Else
                          If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                             cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                          ElseIf rstOrigemDosDados.Fields(i).Type = adCurrency Or rstOrigemDosDados.Fields(i).Type = adDouble Then
                                cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                          Else
                              cCampo = rstOrigemDosDados.Fields(i).Value
                          End If
                       End If
                
               End If
                           
               'cStringInsert3 = cStringInsert3 & cCampo
                cStringInsert1 = cStringInsert1 & cStringInsert2 & "=" & cCampo & IIf(i <> rstOrigemDosDados.Fields.Count - 1, ",", "") ' colocar o separadores
         End If
       End If
   End If
           

Next

If Right(Trim(cStringInsert1), 1) = "," Then
  cStringInsert1 = Left(cStringInsert1, Len(cStringInsert1) - 1)
End If


MontaStringUpdate = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "=" & nValorChaveUnica




Exit Function

dsdskds:
MsgBox Err.Description
 

End Function


