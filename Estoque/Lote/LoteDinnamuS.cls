VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LoteDinnamuS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"LoteVO"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private mvarLoteVO As New LoteVO

Private Sub Class_Initialize()
    'create the mLote object when the LoteDinnamuS class is created
    Set mvarLote = New LoteVO
End Sub


Public Property Get LoteVO() As LoteVO
    Set LoteVO = mvarLoteVO
End Property


Public Property Set LoteVO(vData As LoteVO)
    Set mvarLoteVO = vData
End Property
Private Sub Class_Terminate()
    Set mvarLoteVO = Nothing
End Sub
Public Function Incluir_Lote(ltLoteVO As LoteVO) As Boolean
On Error GoTo kjsdkjsk
Dim bRetorno As Boolean
dDaoDinnamus.AbrirConexaoUniversal
 
bRetorno = Incluir_Lote_Acao(ltLoteVO)

dDaoDinnamus.FechaConexaoUniversal bRetorno

Incluir_Lote = bRetorno

Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function

Private Function Incluir_Lote_Acao(ltLoteVO As LoteVO) As Boolean
On Error GoTo kjsdkjsk

If Consultar_Lote_SQL(ltLoteVO.idLote).idLote = ltLoteVO.idLote Then Exit Function

If Not Incluir_Lote_SQL(ltLoteVO) Then Exit Function

Incluir_Lote_Acao = True

Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function

Private Function Incluir_Lote_SQL(ltLoteVO As LoteVO) As Boolean
On Error GoTo kjsdkjsk


Incluir_Lote_SQL = dDaoDinnamus.ExecutaSQL("insert into Lotes(IdLote,DataValidade,DataFabricacao,Fabricante,UnidadeTempo,QtUnidadeTempo) values " & _
                        "('" & ltLoteVO.idLote & "','" & Format(ltLoteVO.DataValidade, "mm/dd/yy") & "','" & Format(ltLoteVO.DataFabricacao, "mm/dd/yy") & "'," & ltLoteVO.Fabricante & ",'" & ltLoteVO.UnidadeTempo & "'," & ltLoteVO.QtUnidadeTempo & ")")



Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function


Function Consultar_Lote(cIdLote As String) As LoteVO
On Error GoTo skjdksjdk

dDaoDinnamus.AbrirConexaoUniversal True

Set Consultar_Lote = Consultar_Lote_Acao(cIdLote)

dDaoDinnamus.FechaConexaoUniversal , True

Exit Function
skjdksjdk:
MsgBox Err.Description

End Function
Private Function Consultar_Lote_Acao(cIdLote As String) As LoteVO
On Error GoTo skjdksjdk


Set Consultar_Lote_Acao = Consultar_Lote_SQL(cIdLote)



Exit Function
skjdksjdk:
MsgBox Err.Description

End Function

Private Function Consultar_Lote_SQL(cIdLote As String) As LoteVO
On Error GoTo skjdksjdk

Dim tmpLoteVO As New LoteVO
Dim rstTMP_Lote As New ADODB.Recordset
Set rstTMP_Lote = dDaoDinnamus.GerarResultSet("select * from Lotes where idLote='" & cIdLote & "'")
With rstTMP_Lote
     If .RecordCount > 0 Then
        .MoveFirst
        tmpLoteVO.idLote = cIdLote
        tmpLoteVO.Fabricante = !Fabricante
        tmpLoteVO.DataFabricacao = IIf(IsNull(!DataFabricacao), "", !DataFabricacao)
        tmpLoteVO.DataValidade = IIf(IsNull(!DataValidade), "", !DataValidade)
        tmpLoteVO.UnidadeTempo = IIf(IsNull(!UnidadeTempo), 0, !UnidadeTempo)
        tmpLoteVO.QtUnidadeTempo = IIf(IsNull(!QtUnidadeTempo), 0, !QtUnidadeTempo)
     End If
End With

Set Consultar_Lote_SQL = tmpLoteVO

Exit Function
skjdksjdk:
MsgBox Err.Description

End Function
  
Public Function Alterar_Lote(ltLoteVO As LoteVO, cIdLoteAntigo As String) As Boolean
On Error GoTo kjsdkjsk
Dim bRetorno As Boolean
dDaoDinnamus.AbrirConexaoUniversal
 
bRetorno = Alterar_Lote_Acao(ltLoteVO, cIdLoteAntigo)

dDaoDinnamus.FechaConexaoUniversal bRetorno

Alterar_Lote = bRetorno

Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function

Private Function Alterar_Lote_Acao(ltLoteVO As LoteVO, cIdLoteAntigo As String) As Boolean
On Error GoTo kjsdkjsk

'If Alterar_Lote_SQL(ltLoteVO.idLote).idLote = ltLoteVO.idLote Then Exit Function

If Not Alterar_Lote_SQL(ltLoteVO, cIdLoteAntigo) Then Exit Function

Alterar_Lote_Acao = True

Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function

Private Function Alterar_Lote_SQL(ltLoteVO As LoteVO, cIdLoteAntigo As String) As Boolean
On Error GoTo kjsdkjsk


Alterar_Lote_SQL = dDaoDinnamus.ExecutaSQL("update Lotes set " & _
                        " idlote='" & ltLoteVO.idLote & "',DataValidade='" & _
                        Format(ltLoteVO.DataValidade, "mm/dd/yy") & "',DataFabricacao='" & _
                        Format(ltLoteVO.DataFabricacao, "mm/dd/yy") & "',Fabricante=" & ltLoteVO.Fabricante & _
                        ",UnidadeTempo='" & ltLoteVO.UnidadeTempo & "',QtUnidadeTempo=" & ltLoteVO.QtUnidadeTempo & _
                        " where idLote='" & cIdLoteAntigo & "'")



Exit Function
kjsdkjsk:
MsgBox Err.Description
End Function


