VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Metodos_Auxiliares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"


Public Function Inicializar_DAO(ByVal dDaoConexao As DAO_DinnamuS.Conexao) As Boolean
On Error GoTo sdkjsdkj

If Not dDaoConexao Is Nothing Then
   Set dDaoDinnamus = dDaoConexao
   Inicializar_DAO = True
End If

Exit Function
sdkjsdkj:
MsgBox Err.Description
End Function
Private Function dDaoDinnamus_obj() As DAO_DinnamuS.Conexao
On Error GoTo sdkjsdkj


Set dDaoDinnamus_obj = dDaoDinnamus


Exit Function
sdkjsdkj:
MsgBox Err.Description
End Function

Public Function RetornaClientePadrao(nLoja As Integer) As Collection
On Error GoTo kfdjdkfjk

Dim rstDadosCliente As ADODB.Recordset
Dim clDados As New Collection

Set rstDadosCliente = dDaoDinnamus_obj().GerarResultSet("select c.codigo,c.nome " & _
                                                        " from clientes c " & _
                                                        "    inner join lojas l " & _
                                                        "        on l.codigo=c.loja " & _
                                                        " where l.clientepadrao=c.codigo  and l.codigo=" & nLoja)


With clDados
    If rstDadosCliente.RecordCount > 0 Then
        .Add CStr(rstDadosCliente!CODIGO), "Codigo"
        .Add CStr(rstDadosCliente!Nome), "Nome"
    Else
        .Add "0", "Codigo"
        .Add "** Consumidor **", "Nome"
    End If
End With


Set RetornaClientePadrao = clDados

Exit Function
kfdjdkfjk:
MsgBox Err.Description

End Function



Function Padr(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padr = cTexto + Repli(cCar, nTam - Len(cTexto))

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Function PadC(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

PadC = Repli(cCar, nTam - Len(cTexto) / 2) + cTexto + Repli(cCar, nTam - Len(cTexto) / 2)

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function


Function Padl(ByVal cTexto As String, ByVal nTam As Integer, Optional ByVal cCar As String) As String

On Error GoTo dfdjkfjd
If Len(Trim(cCar)) = 0 Then
   cCar = " "
End If

Padl = Repli(cCar, nTam - Len(cTexto)) + cTexto

Exit Function
dfdjkfjd:
MsgBox Err.Description
Resume Next

End Function

Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
        cRetorno = ""
        For i = 1 To nVezes
        cRetorno = cRetorno & cLetra
        Next
        Repli = cRetorno
End Function

'pega posição de argumento, a partir da direita
Public Function Rat(ByVal vgAlvo As String, ByVal Pesq As String) As Integer
 Dim i As Integer, RetVal As Integer, _
     j As Integer, p As String                    'dimensiona
 RetVal = False                                   'prepara retorno falso
 j = Len(Pesq$)                                   'pega tamanho da string a pesquisar
 For i = Len(vgAlvo$) To 1 Step -1                'corre de trás para a frente
  p$ = Mid$(vgAlvo$, i, j)                        'para comparar...
  If p$ = Pesq$ Then                              'se achou,
   RetVal = i                                     'prepara para retornar posição
   Exit For                                       'sai do for...
  End If
 Next
 Rat = RetVal                                     'retorna posição
End Function




