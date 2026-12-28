VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Duplicata_Baixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private mvarCodigo As Integer 'local copy
Private mvarDataPagto As Date 'local copy
Private mvarJuros As Currency 'local copy
Private mvarDesconto As Currency 'local copy
Private mvarValorPago As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarObs As String 'local copy
Public Property Let obs(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Obs = 5
    mvarObs = vData
End Property


Public Property Get obs() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Obs
    obs = mvarObs
End Property



Public Property Let ValorPago(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorPago = 5
    mvarValorPago = vData
End Property


Public Property Get ValorPago() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorPago
    ValorPago = mvarValorPago
End Property



Public Property Let Desconto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Desconto = 5
    mvarDesconto = vData
End Property


Public Property Get Desconto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Desconto
    Desconto = mvarDesconto
End Property



Public Property Let Juros(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Juros = 5
    mvarJuros = vData
End Property


Public Property Get Juros() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Juros
    Juros = mvarJuros
End Property



Public Property Let DataPagto(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataPagto = 5
    mvarDataPagto = vData
End Property


Public Property Get DataPagto() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataPagto
    DataPagto = mvarDataPagto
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



