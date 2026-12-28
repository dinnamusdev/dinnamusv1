Attribute VB_Name = "Module5"
Private maMetodosAux As New Metodos_Aux.CapturaValores

Function CapturarDadosAgenda(cStringCaminho As String, cHora As String, nTop As Long, nLeft As Long) As Collection
On Error GoTo kfjdkfj
Dim clRetorno As New Collection

maMetodosAux.Iniciar "Informe os dados do agendamento", nTop, nLeft
maMetodosAux.AddCampo "Hora", "99:99", "", cHora, eSemValidacao
Set CapturarDadosAgenda = maMetodosAux.Exibir()

Exit Function
kfjdkfj:
MsgBox Err.Description
End Function
