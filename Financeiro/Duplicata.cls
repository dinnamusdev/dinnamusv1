VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Duplicata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"cl_Duplicata_Baixa"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarTitulo As String 'local copy
Private mvarParcela As String 'local copy
Private mvarCodigo As Integer 'local copy
Private mvarCliente As Integer 'local copy
Private mvarValorDuplicata As Currency 'local copy
Private mvarEmissao As Date 'local copy
Private mvarVencimento As Date 'local copy
Private mvarSituacao As String 'local copy
Private mvarcl_Duplicata_Baixa As cl_Duplicata_Baixa
'local variable(s) to hold property value(s)
Private mvarClienteNome As String 'local copy
'local variable(s) to hold property value(s)
Private mvarValorRestante As Currency 'local copy
Public Property Let ValorRestante(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorRestante = 5
    mvarValorRestante = vData
End Property


Public Property Get ValorRestante() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorRestante
    ValorRestante = mvarValorRestante
End Property



Public Property Let ClienteNome(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ClienteNome = 5
    mvarClienteNome = vData
End Property


Public Property Get ClienteNome() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ClienteNome
    ClienteNome = mvarClienteNome
End Property





Public Property Get cl_Duplicata_Baixa() As cl_Duplicata_Baixa
    If mvarcl_Duplicata_Baixa Is Nothing Then
        Set mvarcl_Duplicata_Baixa = New cl_Duplicata_Baixa
    End If


    Set cl_Duplicata_Baixa = mvarcl_Duplicata_Baixa
End Property


Public Property Set cl_Duplicata_Baixa(vData As cl_Duplicata_Baixa)
    Set mvarcl_Duplicata_Baixa = vData
End Property
Private Sub Class_Terminate()
    Set mvarcl_Duplicata_Baixa = Nothing
End Sub



Public Property Let Situacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Situacao = 5
    mvarSituacao = vData
End Property


Public Property Get Situacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Situacao
    Situacao = mvarSituacao
End Property



Public Property Let Vencimento(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Vencimento = 5
    mvarVencimento = vData
End Property


Public Property Get Vencimento() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Vencimento
    Vencimento = mvarVencimento
End Property



Public Property Let Emissao(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Emissao = 5
    mvarEmissao = vData
End Property


Public Property Get Emissao() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Emissao
    Emissao = mvarEmissao
End Property



Public Property Let ValorDuplicata(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorDuplicata = 5
    mvarValorDuplicata = vData
End Property


Public Property Get ValorDuplicata() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorDuplicata
    ValorDuplicata = mvarValorDuplicata
End Property



Public Property Let Cliente(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cliente = 5
    mvarCliente = vData
End Property


Public Property Get Cliente() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cliente
    Cliente = mvarCliente
End Property



Public Property Let Codigo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get Codigo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    Codigo = mvarCodigo
End Property



Public Property Let Parcela(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Parcela = 5
    mvarParcela = vData
End Property


Public Property Get Parcela() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Parcela
    Parcela = mvarParcela
End Property



Public Property Let Titulo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Titulo = 5
    mvarTitulo = vData
End Property


Public Property Get Titulo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Titulo
    Titulo = mvarTitulo
End Property



