Attribute VB_Name = "Module1"
Public Function LerArquivo_FSO2(FsoLinha As TextStream) As String
On Error GoTo kdjsjdk

LerArquivo_FSO2 = FsoLinha.ReadLine
        
Exit Function
kdjsjdk:
MsgBox Err.Description
End Function

Public Function ArquivoExiste(cNomeArquivo As String) As Boolean

Dim ObjFSO As New FileSystemObject

ArquivoExiste = ObjFSO.FileExists(cNomeArquivo)

End Function


Public Function AbrirArquivo_FSO2(cNomeArquivo As String) As TextStream
On Error GoTo kdjsjdk

Dim ObjFSO As New FileSystemObject
'Dim FsoLinha As TextStream

Set AbrirArquivo_FSO2 = ObjFSO.OpenTextFile(cNomeArquivo, ForReading, False, TristateFalse)


Exit Function
kdjsjdk:
MsgBox Err.Description
End Function

 

