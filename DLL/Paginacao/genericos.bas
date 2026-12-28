Attribute VB_Name = "genericos"
Public Function CopiarRecordset(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CapturarCheques_CopiarRecordset = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function

