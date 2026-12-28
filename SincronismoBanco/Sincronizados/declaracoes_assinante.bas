Attribute VB_Name = "declaracoes_assinante"
Public dDao_ServidorAssinantes As DAO_DinnamuS.DAO_Generico
Public dDao_Assinante_Selecionado As DAO_DinnamuS.DAO_Generico
Public clTiposArquivo As New Collection

Public Function Monta_clTiposArquivo() As Boolean
On Error GoTo sdkaslkl


clTiposArquivo.Add "dtz"
clTiposArquivo.Add "dth"
clTiposArquivo.Add "dt"
clTiposArquivo.Add "crc"


Monta_clTiposArquivo = True
Exit Function
sdkaslkl:
MsgBox Err.Description
End Function
