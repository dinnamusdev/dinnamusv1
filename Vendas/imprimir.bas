Attribute VB_Name = "Module5"
Function ImprimirDoc(cPrintFileName As String) As Boolean
On Error GoTo sdjfkjdk

Dim cConteudoDoArquivo As String
Dim ArvImpresso2  As String
Dim nPosicaoFimDoc As Integer

Open cPrintFileName For Input As #1
     ArvImpresso2 = Input(LOF(1), #1)
Close #1

Printer.Print ArvImpresso2

' Espacamento final
For i = 1 To 5
    Printer.Print "" & vbCrLf
Next

Printer.EndDoc

ImprimirDoc = True

Exit Function
sdjfkjdk:
MsgBox Err.Description

End Function

'exemplo de uso
'modo imediate CONTROL + G
'debug.print imprimirDoc("c:\nota.txt")



