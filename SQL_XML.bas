Attribute VB_Name = "SQL_XML"
Function MontaRecordSetApartirDoArquivoXML(cNomeArquivo As String, nCodigoTrans As String) As ADODB.Recordset
On Error GoTo sdkskdjk

Dim cNomeArquivoNovo As String
 
cNomeArquivoNovo = Dir(Replace(Dir1.Path & "\" & UCase(cNomeArquivo) & Trim(nCodigoTrans) & "*.DIN", "\\", "\"))
Set MontaRecordSetApartirDoArquivoXML = XML_Para_Recordset(LerArquivo(Replace(Dir1.Path & "\" & cNomeArquivoNovo, "\\", "\")))



Exit Function
sdkskdjk:
MsgBox Err.Description
Resume Next


End Function

Function MontaStringInsert2(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLojaRecepcao As Integer, cnConecao As ADODB.Connection) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String

 

cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To rstOrigemDosDados.Fields.Count - 1
      
      If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
            cStringInsert2 = cStringInsert2 & rstOrigemDosDados.Fields(i).name
           
            If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
               rstOrigemDosDados.Fields(i).Type = adChar Or _
               rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
               rstOrigemDosDados.Fields(i).Type = adDate Or _
               rstOrigemDosDados.Fields(i).Type = adDBDate Or _
               rstOrigemDosDados.Fields(i).Type = adDBTime Or _
               rstOrigemDosDados.Fields(i).Type = addoubleVarChar Or _
               rstOrigemDosDados.Fields(i).Type = adDBTime Or _
               rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
               If rstOrigemDosDados.Fields(i).Type = 135 Then
                  cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
               Else
                  cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
               End If
            Else
               If UCase(rstOrigemDosDados.Fields(i).name) = "LOJA" Or UCase(rstOrigemDosDados.Fields(i).name) = "CODIGOLOJA" Then
                  cCampo = nLojaRecepcao
               Else
                  If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                     cCampo = "Null"
                  Else
                     If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                        cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                     Else
                        If rstOrigemDosDados.Fields(i).Type = adCurrency Then 'troca a (,) pelo (.)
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

MontaStringInsert2 = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

Exit Function

dsdskds:
MsgBox Err.Description


End Function
Function MontaStringUpdate2(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, cnConecao As ADODB.Connection, Optional cNomeChaveUnica As String, Optional nValorChaveUnica As String) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim cCampo As String




For i = 0 To rstOrigemDosDados.Fields.Count - 1
    If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
         cStringInsert2 = rstOrigemDosDados.Fields(i).name
         If rstOrigemDosDados.Fields(i).Properties(5).Value = True Then  ' Campo auto-incrementavel
            cNomeChaveUnica = rstOrigemDosDados.Fields(i).name
            nValorChaveUnica = rstOrigemDosDados.Fields(i).Value
         Else
           If UCase(rstOrigemDosDados.Fields(i).name) <> "LOJA" Or UCase(rstOrigemDosDados.Fields(i).name) = "CODIGOLOJA" Then
                If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
                   rstOrigemDosDados.Fields(i).Type = adChar Or _
                   rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
                   rstOrigemDosDados.Fields(i).Type = adDate Or _
                   rstOrigemDosDados.Fields(i).Type = adDBDate Or _
                   rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                   rstOrigemDosDados.Fields(i).Type = addoubleVarChar Or _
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
                           ElseIf rstOrigemDosDados.Fields(i).Type = adCurrency Then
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

MontaStringUpdate2 = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "='" & nValorChaveUnica & "'"

Exit Function

dsdskds:
MsgBox Err.Description


End Function


Function TrataExcessaoCampo(fldCampo As ADODB.Field, cNomeTabelaCampo As String, cnConexao As ADODB.Connection) As Boolean
On Error GoTo sdhsj


If fldCampo.Type = adGUID Or _
   fldCampo.Type = 205 Or _
   UCase(fldCampo.Properties(1).Value) <> UCase(cNomeTabelaCampo) Or _
   (UCase(fldCampo.name) = "IDUNICO" And UCase(cNomeTabelaCampo) = "CLIENTES") Or _
   (UCase(fldCampo.name) = "ESTOQUEINICIAL" And UCase(fldCampo.Properties(1).Value) = "ITENSGRADEPRODUTO") Or _
   (UCase(fldCampo.name) = "LOJAS" And UCase(fldCampo.Properties(1).Value) = "FILIALPADRAO") Then
   '(UCase(fldCampo.name) = "ESTOQUE" And UCase(fldCampo.Properties(1).Value) = "ESTOQUEFILIAL") Then
   TrataExcessaoCampo = False
   Exit Function
End If
   

 

TrataExcessaoCampo = True
Exit Function
sdhsj:
MsgBox Err.Description

End Function


