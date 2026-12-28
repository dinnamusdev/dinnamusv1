Attribute VB_Name = "Module1"

Public Function CopiarRecordset(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CopiarRecordset = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function
