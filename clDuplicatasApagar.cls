VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clDuplicatasApagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"DuplicatasApagar"
Attribute VB_Ext_KEY = "Member0" ,"DuplicatasApagar"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable to hold collection
Private mCol As Collection

Public Function Add(TITULO As String, digito As String, CodCliente As String, CodForma As String, Forma As String, valor As Currency, Valorrestante As Currency, NotaFiscal As String, DataEntrega As Date, Emissao As Date, Vencimento As Date, DataResto As Date, TipoJuros As Integer, Incidencia As Integer, loja As Integer, Situacao As String, Nome As String, Juros As Currency, CCusto As Integer, nSituacaoDuplicata As Integer, Optional sKey As String) As DuplicatasApagar
    'create a new object
    Dim objNewMember As DuplicatasApagar
    Set objNewMember = New DuplicatasApagar


    'set the properties passed into the method
    objNewMember.TITULO = TITULO
    objNewMember.digito = digito
    objNewMember.CodCliente = CodCliente
    objNewMember.CodForma = CodForma
    objNewMember.Forma = Forma
    objNewMember.valor = valor
    objNewMember.Valorrestante = Valorrestante
    objNewMember.NotaFiscal = NotaFiscal
    objNewMember.DataEntrega = DataEntrega
    objNewMember.Emissao = Emissao
    objNewMember.Vencimento = Vencimento
    objNewMember.DataResto = DataResto
    objNewMember.TipoJuros = TipoJuros
    objNewMember.Incidencia = Incidencia
    objNewMember.loja = loja
    objNewMember.Situacao = Situacao
    objNewMember.Nome = Nome
    objNewMember.Juros = Juros
    objNewMember.CCusto = CCusto
    objNewMember.SituacaoDuplicata = nSituacaoDuplicata
    
    If Len(sKey) = 0 Then
        mCol.Add objNewMember
    Else
        mCol.Add objNewMember, sKey
    End If


    'return the object created
    Set Add = objNewMember
    Set objNewMember = Nothing


End Function

Public Property Get Item(vntIndexKey As Variant) As DuplicatasApagar
Attribute Item.VB_UserMemId = 0
    'used when referencing an element in the collection
    'vntIndexKey contains either the Index or Key to the collection,
    'this is why it is declared as a Variant
    'Syntax: Set foo = x.Item(xyz) or Set foo = x.Item(5)
  Set Item = mCol(vntIndexKey)
End Property



Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mCol.Count
End Property


Public Sub Remove(vntIndexKey As Variant)
    'used when removing an element from the collection
    'vntIndexKey contains either the Index or Key, which is why
    'it is declared as a Variant
    'Syntax: x.Remove(xyz)


    mCol.Remove vntIndexKey
End Sub


Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mCol.[_NewEnum]
End Property


Private Sub Class_Initialize()
    'creates the collection when this class is created
    Set mCol = New Collection
End Sub


Private Sub Class_Terminate()
    'destroys collection when this class is terminated
    Set mCol = Nothing
End Sub

