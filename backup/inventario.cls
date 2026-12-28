VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Long 'local copy
'local variable(s) to hold property value(s)
Private mvarLoja As Integer 'local copy
Private mvarDataInicio As Date 'local copy
Private mvarDataFim As Date 'local copy
Private mvarResponsavel As String 'local copy
Private mvarFeito As String 'local copy
Private mvarFilial As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarNomeFilial As String 'local copy
Public Property Let NomeFilial(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeFilial = 5
    mvarNomeFilial = vData
End Property


Public Property Get NomeFilial() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeFilial
    NomeFilial = mvarNomeFilial
End Property



Public Property Let Filial(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Filial = 5
    mvarFilial = vData
End Property


Public Property Get Filial() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Filial
    Filial = mvarFilial
End Property



Public Property Let Feito(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Feito = 5
    mvarFeito = vData
End Property


Public Property Get Feito() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Feito
    Feito = mvarFeito
End Property



Public Property Let Responsavel(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Responsavel = 5
    mvarResponsavel = vData
End Property


Public Property Get Responsavel() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Responsavel
    Responsavel = mvarResponsavel
End Property



Public Property Let DataFim(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataFim = 5
    mvarDataFim = vData
End Property


Public Property Get DataFim() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataFim
    DataFim = mvarDataFim
End Property



Public Property Let DataInicio(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataInicio = 5
    mvarDataInicio = vData
End Property


Public Property Get DataInicio() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataInicio
    DataInicio = mvarDataInicio
End Property



Public Property Let loja(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Loja = 5
    mvarLoja = vData
End Property


Public Property Get loja() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Loja
    loja = mvarLoja
End Property



Public Property Let codigo(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get codigo() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    codigo = mvarCodigo
End Property



