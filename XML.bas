Attribute VB_Name = "XML"

Public Function XML_Para_Recordset(strXML As String, Optional cStringSQL As String) As ADODB.Recordset
    On Error GoTo fdkhdfdhj
    
    Dim objStream As ADODB.Stream
    Dim oRecordset As ADODB.Recordset
   
    Set objStream = New ADODB.Stream
   
    objStream.Open
    objStream.WriteText strXML
    objStream.Position = 0
   
    Set oRecordset = New ADODB.Recordset
    If Len(Trim(cStringSQL)) = 0 Then
       oRecordset.Open objStream
    Else
       oRecordset.Open cStringSQL, objStream
    End If
   
    objStream.Close
    Set objStream = Nothing

    Set XML_Para_Recordset = oRecordset

    'Set oRecordset = Nothing
    
    
        Exit Function
fdkhdfdhj:
    MsgBox Err.Description
    
    
End Function
Function Recordset_Para_XML(ByVal rstRecordset As ADODB.Recordset) As String

On Error GoTo fdkhdfdhj

  Dim oStream As ADODB.Stream
  
  Set oStream = New ADODB.Stream
  If Not rstRecordset.ActiveConnection Is Nothing Then
     rstRecordset.Close
     rstRecordset.Open
  End If
 
  rstRecordset.Save oStream, adPersistXML
  
  'rstRecordset.Save "\arquivo2.xml", adPersistXML
  Dim ArquivoXML As String
  ArquivoXML = oStream.ReadText

  Set rstRecordset = Nothing
  oStream.Close
  Set oStream = Nothing

  Recordset_Para_XML = ArquivoXML

Exit Function
fdkhdfdhj:
    MsgBox Err.Description
 

End Function
Function Recordset_Para_XML_Via_DOM(ByVal rstRecordset As ADODB.Recordset) As String
On Error GoTo fdkhdfdhj
    
  Dim oDOM As New DOMDocument
  
  oDOM.async = False

  rstRecordset.Save oDOM, adPersistXML
  
  'rstRecordset.Save "\caixa.xml", adPersistXML
  
  Dim ArquivoXML As String
  
  ArquivoXML = oDOM.XML
 
  Set oDOM = Nothing
  
  Recordset_Para_XML_Via_DOM = ArquivoXML

Exit Function
fdkhdfdhj:
    MsgBox Err.Description
    Resume Next

End Function
Function Recordset_Para_XML_Via_DOM_2(Tabela As String, ByVal rstRecordset As ADODB.Recordset) As String
On Error GoTo fdkhdfdhj
    
  'Dim oDOM As New DOMDocument
  Dim cNomeArquivo As String
  'oDOM.async = False

  'rstRecordset.Save oDOM, adPersistXML
  
  cNomeArquivo = CurDir & "\tmp_sinc_" & Tabela & ".xml"
  
  If Dir(cNomeArquivo, vbArchive) <> "" Then
      Kill cNomeArquivo
  End If
  
  rstRecordset.Save cNomeArquivo, adPersistXML
  
  Dim ArquivoXML As String
  
  ArquivoXML = LerArquivo_FSO(cNomeArquivo)
 
  'Set oDOM = Nothing
  
  Recordset_Para_XML_Via_DOM_2 = ArquivoXML

Exit Function
fdkhdfdhj:
    MsgBox Err.Description
    Resume Next

End Function

 

Public Function ProcurarItemNaColecao(clColecao As Collection, cTexto As String) As Integer
On Error GoTo skjskjdk
Dim nIndice As Integer

For i = 1 To clColecao.Count
    If clColecao(i) = cTexto Then
       nIndice = i
       Exit For
     End If

Next

ProcurarItemNaColecao = nIndice

Exit Function
skjskjdk:
MsgBox Err.Description
End Function

Public Function CopiarRecordset2(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CopiarRecordset2 = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function



