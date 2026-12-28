Attribute VB_Name = "Module3"
Sub teste()
Dim gerarxmlemitente As New GerarXML

Debug.Print gerarxmlemitente.GerarArquivoXML_NotaFiscal(1031844, "C:\Documen ts and Settings\Fernando\Desktop\", "15180620816073000163550050000000061109902751")
'Debug.Print gerarxmlemitente.GerarArquivoXML_CCe_NotaFiscal(2, "c:\", "15cartacorrecao")

End Sub


Sub testecancelamento()
Dim gerarxmlemitente As New GerarXML

Debug.Print gerarxmlemitente.GerarArquivoXML_CancelamentoNotaFiscal(10537, "C:\Documents and Settings\Fernando\Desktop\", "15180620816073000163550050000000061109902751")
'Debug.Print gerarxmlemitente.GerarArquivoXML_CCe_NotaFiscal(2, "c:\", "15cartacorrecao")

End Sub


Sub testeCCE()
Dim gerarxmlemitente As New GerarXML

'Debug.Print gerarxmlemitente.GerarArquivoXML_CancelamentoNotaFiscal(10537, "C:\Documents and Settings\Fernando\Desktop\", "15180620816073000163550050000000061109902751")
Debug.Print gerarxmlemitente.GerarArquivoXML_CCe_NotaFiscal(47, "c:\", "15cartacorrecao")

End Sub


