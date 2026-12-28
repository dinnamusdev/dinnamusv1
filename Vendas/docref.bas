Attribute VB_Name = "Module8"
Public Function NFE_Doc_Ref_Excluir(CodigoNFEDOCRef As Double) As Boolean
On Error GoTo sdjskdk

NFE_Doc_Ref_Excluir = getDaoNFE().ExecutaSQL("delete from NFE_DOC_FISCAL_REF where CodigoNFEDOCRef=" & CodigoNFEDOCRef)


Exit Function
sdjskdk:
MsgBox Err.Description

End Function


Public Function NFE_Doc_Ref_Listar(CodigoNFE As Double) As ADODB.Recordset
On Error GoTo sdjskdk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE().GerarResultSet("SELECT CodigoNFEDOCRef, CASE WHEN ISNULL(REFNFE, '') <> '' " & _
    "THEN 'NFe' " & _
    "ELSE ( " & _
        "CASE WHEN ISNULL(NNF_NFP,'') <> '' THEN 'NOTA FISCAL PRODUTOR'" & _
        "Else " & _
             "(  CASE WHEN ISNULL(REFCTE,'')<>'' THEN 'CTe' " & _
            "Else (case when isnull(nNF_1a,'')<>'' THEN 'NOTA FISCAL 1/1a' else  'CUPOM FISCAL' END)  END " & _
             ")" & _
        "End " & _
         ") " & _
    "END AS TIPO, " & _
    "CASE WHEN ISNULL(REFNFE, '') <> '' " & _
    "THEN REFNFE " & _
    "ELSE ( " & _
        "CASE WHEN ISNULL(NNF_NFP,'') <> '' THEN NNF_NFP " & _
        "Else " & _
             "(  CASE WHEN ISNULL(REFCTE,'')<>'' THEN REFCTE " & _
            "ELSE  (case when isnull(nNF_1a,'')<>'' THEN nNF_1a else nCOO_ECF END)  END " & _
             ") " & _
        "End " & _
         ") " & _
    "END As IDENTIFICACAO " & _
"FROM         NFE_DOC_FISCAL_REF where codigonfe=" & CodigoNFE)



Set NFE_Doc_Ref_Listar = rstTmp

Exit Function
sdjskdk:
MsgBox Err.Description
End Function


Public Function NFE_Doc_Ref_ListaDoc(IDDoc As Double) As ADODB.Recordset
On Error GoTo skjdksj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE().Gerar_ResultSet_Editaval("select * from NFE_DOC_FISCAL_REF where CodigoNFEDOCRef=" & IDDoc, adOpenStatic, adLockBatchOptimistic)

Set NFE_Doc_Ref_ListaDoc = rstTmp

Exit Function
skjdksj:
MsgBox Err.Description
End Function
