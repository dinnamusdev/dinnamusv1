Attribute VB_Name = "Module3"
Public n_CodigoLoja_CapturarCheque As Integer
Public nTop_CapturarCheque As Long
Public nLeft_CapturarCheque As Long
Public rstCheques_Original As ADODB.Recordset
Public rstCheque_CapturarCheques_Retorno  As New ADODB.Recordset
Public CapturarCheques_clCheques As New Collection
Public CapturarCheques_GRID As New c_Grid
Public rstCheque_CapturarCheques  As New ADODB.Recordset
Public Function CapturarCheques_Recordset_Incluir(nCodigoForma As Integer, nValor As Currency, _
dVencimento As Date, cNumero As String, cBanco As String, cAgencia As String, cConta As String, _
cTitular As String, cCPF As String) As Boolean

On Error GoTo sdjskj

With rstCheque_CapturarCheques
     .AddNew
     !CodigoForma = nCodigoForma
     !Valor = nValor
     !Vencimento = dVencimento
     !Numero = cNumero
     !Banco = cBanco
     !Agencia = cAgencia
     !Conta = cConta
     !Titular = cTitular
     !CPF = cCPF
End With

CapturarCheques_Recordset_Incluir = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function

Public Function CapturarCheques_Recordset_Preparar() As Boolean
On Error GoTo sdjskj

With rstCheque_CapturarCheques.Fields
     .Append "CodigoForma", adInteger
     .Append "Valor", adCurrency
     .Append "Vencimento", adDate, 8
     .Append "Numero", adVarChar, 20
     .Append "Banco", adVarChar, 100
     .Append "Agencia", adVarChar, 20
     .Append "Conta", adVarChar, 40
     .Append "Titular", adVarChar, 100
     .Append "CPF", adVarChar, 20
End With

rstCheque_CapturarCheques.Open , , adOpenStatic, adLockBatchOptimistic

CapturarCheques_Recordset_Preparar = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function



Public Function CapturarCheques_PreparaListaCheques(nCodigoForma As Integer, clCheques As Collection, cTitular As String, cCPF As String) As Boolean
On Error GoTo skkdjskdjk

Dim clDadosCheque As Collection

Set CapturarCheques_clCheques = clCheques


For i = 1 To clCheques.Count
    Set clDadosCheque = clCheques(i)
    If Not CapturarCheques_Recordset_Incluir(nCodigoForma, clDadosCheque("Valor"), clDadosCheque("Vencimento"), "", "", "", "", cTitular, cCPF) Then
        MsgBox "Não foi possível inciar a captura de cheques", vbInformation
        Exit Function
    End If
Next


CapturarCheques_PreparaListaCheques = True


Exit Function
skkdjskdjk:
MsgBox Err.Description


End Function

Public Function CapturarCheques_PrepararUI(cTitulo As String, nTop As Long, nLeft As Long) As Boolean
On Error GoTo skkdjskdjk


With frmCapturarCheques
    .Caption = cTitulo
    .Top = nTop
    .Left = nLeft
End With


CapturarCheques_PrepararUI = True


Exit Function
skkdjskdjk:
MsgBox Err.Description


End Function
Public Function CapturarCheques_ConsultarCliente_Inicializa(dDaoDinnamus_Consulta As DAO_DinnamuS.Conexao, nCodigoLoja As Integer) As Boolean
On Error GoTo kdfjdkfj

With CapturarCheques_GRID

     .Add_Coluna "Codigo", 1000
     .Add_Coluna "Nome Cliente", 4500
     .Add_Coluna "CPF", 1500
     
     
     
     .Add_CampoBusca "Nome do Cliente", "Nome", , "like"
     .Add_CampoBusca "CPF do Cliente", "CPF", , "="

     bRetorno = .Inicializa(dDaoDinnamus_Consulta, "select codigo,nome,isnull(CPF,'') CPF  from clientes where loja=" & nCodigoLoja & " order by nome", , "Localizar Cliente", 8500, 6000, False)
     
End With

CapturarCheques_ConsultarCliente_Inicializa = bRetorno

Exit Function

kdfjdkfj:
MsgBox Err.Description
End Function

Public Function CapturarCheques_ConsultaCliente_Exibir(cNome As String, nCodigoLoja As Integer) As Collection
On Error GoTo skjdksjk

With CapturarCheques_GRID
    CapturarCheques_ConsultarCliente_Inicializa dDaoDinnamus, nCodigoLoja
    Set CapturarCheques_ConsultaCliente_Exibir = .Exibir_Form(cNome, 0, False, True)
    .Finaliza
End With

Exit Function
skjdksjk:
MsgBox Err.Description
End Function


Private Sub Class_Finalize()
        MsgBox "teste"
End Sub


Public Function CapturarCheques_CopiarRecordset(rstDadosCopias As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", rstDadosCopias

Set CapturarCheques_CopiarRecordset = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function
