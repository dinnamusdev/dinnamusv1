VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Paginar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Public Function Inicializar(dDaoDinnamuS As DAO_DinnamuS.Conexao, cQuery As String, cCampoChavePrimaria As String, nNumeroRegistros As Integer) As Boolean
On Error GoTo skdjskj

If dDaoDinnamuS.GetObjetoConexao.State = adStateClosed Then
   MsgBox "A conexão esta fechada", vbInformation
   Exit Function
Else
   Set dDao = dDaoDinnamuS
   c_Query = cQuery
   c_CampoChavePrimaria = cCampoChavePrimaria
   nUltimoValorChavePrimaria = 0
   nRegistrosPorPaginas = nNumeroRegistros
   If Not Inicializar_Parametros() Then
      MsgBox "Não foi possível preparar a query", vbInformation
      Exit Function
   End If
End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function


Public Function Paginar_Proximo() As ADODB.Recordset
On Error GoTo skdjskj

Set Paginar_Proximo = PaginarRegistros(1)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function Paginar_Anterior() As ADODB.Recordset
On Error GoTo skdjskj

Set Paginar_Anterior = PaginarRegistros(2)

Exit Function
skdjskj:
MsgBox Err.Description
End Function



Public Function NumeroDePaginas() As Long

    NumeroDePagina = nNumeroDePaginas

End Function
