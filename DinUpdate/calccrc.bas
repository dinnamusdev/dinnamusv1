Attribute VB_Name = "modulo_crc"

  

Function CalcularCRC(NomeArquivo As String) As String
On Error GoTo kjskjdks
Dim Retorno As String


    Dim cStream As New cBinaryFileStream
   cStream.file = NomeArquivo
   
   Dim cCRC32 As New cCRC32
   Dim lCRC32 As Long
   
   'Dim cTimer As New cHiResTimer
   'cTimer.StartTimer
   lCRC32 = cCRC32.GetFileCrc32(cStream)
   'cTimer.StopTimer
   
   'txtFileSize.Text = cStream.Length
   Retorno = Hex(lCRC32)
   'txtTime.Text = cTimer.ElapsedTime



CalcularCRC = Retorno
Exit Function
kjskjdks:
MsgBox Err.Description

End Function
