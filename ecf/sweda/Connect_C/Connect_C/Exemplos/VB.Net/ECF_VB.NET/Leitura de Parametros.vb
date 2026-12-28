Option Strict Off
Option Explicit On
Module Module25
    Private Declare Function ECF_ImprimeConfiguracoesImpressora Lib "CONVECF.DLL" () As Integer
	
	Function LeituraDeParametros() As Object
		Dim retorno As Object
		
        Form1.List1.Items.Clear()
        retorno = ECF_ImprimeConfiguracoesImpressora

        Form1.List1.Items.Add(" 'ECF_ImprimeConfiguracoesImpressora' - Status: " & retorno)
	End Function
End Module