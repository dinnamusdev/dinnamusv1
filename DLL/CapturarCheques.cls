VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CapturarCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

Private n_CodigoForma As Integer
Private cl_Cheques As New Collection
Private c_Titular As String
Private c_CPF As String
Private clCheques_Capturar As New Collection
Private cTitulo_CapturarCheques As String
Private nLoja_CapturarCheques As Integer
Public Function CapturarCheques_Iniciar(dDaoDinnamuS_Cheques As DAO_DinnamuS.Conexao, nCodigoLoja As Integer, cTitulo As String, nTop As Long, nLeft As Long, Optional clCheques As Collection) As Boolean
On Error GoTo skkdjskdjk

nTop_CapturarCheque = nTop

nLeft_CapturarCheque = nLeft

If Not CapturarCheques_PrepararUI(cTitulo, nTop, nLeft) Then
   MsgBox "Não pode prepara a UI", vbInformation
   Exit Function
End If

If Not CapturarCheques_Recordset_Preparar() Then
   MsgBox "Não foi possível preparar o recordset de cheques", vbInformation
   Exit Function
End If

If Not CapturarCheques_ConsultarCliente_Inicializa(dDaoDinnamuS_Cheques, nCodigoLoja) Then
    MsgBox "Não foi possível iniciar o grid de busca por cliente", vbInformation
    Exit Function
End If

n_CodigoLoja_CapturarCheque = nCodigoLoja

Set cl_Cheques = clCheques

n_CodigoForma = nCodigoForma

CapturarCheques_Iniciar = True

Exit Function
skkdjskdjk:
MsgBox Err.Description


End Function

Public Function CapturarCheques_AddCheque(nValor As Currency, dVencimento As Date) As Boolean
On Error GoTo dkfjdk

Dim clDadosCheque As New Collection

clDadosCheque.Add nValor, "Valor"
clDadosCheque.Add dVencimento, "Vencimento"

clCheques_Capturar.Add clDadosCheque


CapturarCheques_AddCheque = True

Exit Function
dkfjdk:
MsgBox Err.Description

End Function
Private Sub CapturarCheques_LimparColecaoCheque()
On Error GoTo dkfjdk

Set clCheques_Capturar = New Collection

Exit Sub
dkfjdk:
MsgBox Err.Description

End Sub
Public Function CapturarCheques_Finalizar() As Boolean
On Error GoTo skjdskj

If Not CapturarCheques_Resetar Then Exit Function

Set rstCheque_CapturarCheques = New ADODB.Recordset

Exit Function
skjdskj:
MsgBox Err.Description
End Function

Private Function CapturarCheques_Resetar() As Boolean
On Error GoTo dkfjdk

With rstCheque_CapturarCheques
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                .Delete
                .MoveNext
        Wend
     End If
End With


Set clCheques_Capturar = New Collection

Set cl_Cheques = New Collection

'Set rstCheque_CapturarCheques = Nothing

CapturarCheques_Resetar = True

Exit Function
dkfjdk:
MsgBox Err.Description

End Function


Public Function CapturarCheques_Exibir(cTitular As String, cCPF As String) As ADODB.Recordset
On Error GoTo dkfjdk

If clCheques_Capturar.Count > 0 Then
   Set cl_Cheques = clCheques_Capturar
End If

c_Titular = cTitular

c_CPF = cCPF

If rstCheque_CapturarCheques.RecordCount = 0 Then
    If Not CapturarCheques_PreparaListaCheques(n_CodigoForma, cl_Cheques, c_Titular, c_CPF) Then
        MsgBox "Não foi possível prepara lista de cheques", vbInformation
        Exit Function
    Else
      Set rstCheques_Original = CapturarCheques_CopiarRecordset(rstCheque_CapturarCheques)
    End If
End If

frmCapturarCheques.Show 1

If rstCheque_CapturarCheques_Retorno.State <> 0 Then
    Dim pb As New PropertyBag
    pb.WriteProperty "Copia", rstCheque_CapturarCheques_Retorno
    Set CapturarCheques_Exibir = pb.ReadProperty("Copia")
End If
CapturarCheques_Resetar

Exit Function
dkfjdk:
MsgBox Err.Description
Resume Next
End Function


Public Function CapturarCheques_SetarRecordSet(rstDadosCheques As ADODB.Recordset) As Boolean
On Error GoTo skdjskj
Dim clCheque As Collection

Set rstCheques_Original = CapturarCheques_CopiarRecordset(rstDadosCheques)

Set rstCheque_CapturarCheques = rstDadosCheques

Set cl_Cheques = New Collection

Set clCheques_Capturar = New Collection

With rstDadosCheques
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   Set clCheque = New Collection
                   
                   clCheque.Add .Fields("Valor").Value, "Valor"
                   
                   clCheque.Add .Fields("Vencimento").Value, "Vencimento"
                   
                   cl_Cheques.Add clCheque
                   
                  .MoveNext
        Wend
        
        Set clCheques_Capturar = cl_Cheques
        
     End If
End With

CapturarCheques_SetarRecordSet = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function


