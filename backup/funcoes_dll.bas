Attribute VB_Name = "Module1"
Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
            cRetorno = cRetorno & cLetra
        Next
        Repli = cRetorno
End Function

