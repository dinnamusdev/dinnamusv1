VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LoteVO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvaridLote As String 'local copy
Private mvarFabricante As Integer 'local copy
Private mvarDataValidade As Date 'local copy
Private mvarDataFabricacao As Date 'local copy
'local variable(s) to hold property value(s)
Private mvarUnidadeTempo As String   'local copy
Private mvarQtUnidadeTempo As Integer 'local copy
Public Property Let QtUnidadeTempo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.QtUnidadeTempo = 5
    mvarQtUnidadeTempo = vData
End Property


Public Property Get QtUnidadeTempo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QtUnidadeTempo
    QtUnidadeTempo = mvarQtUnidadeTempo
End Property



Public Property Let UnidadeTempo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.UnidadeTempo = 5
    mvarUnidadeTempo = vData
End Property


Public Property Get UnidadeTempo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.UnidadeTempo
    UnidadeTempo = mvarUnidadeTempo
End Property



Public Property Let DataFabricacao(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataFabricacao = 5
    mvarDataFabricacao = vData
End Property


Public Property Get DataFabricacao() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataFabricacao
    DataFabricacao = mvarDataFabricacao
End Property



Public Property Let DataValidade(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataValidade = 5
    mvarDataValidade = vData
End Property


Public Property Get DataValidade() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataValidade
    DataValidade = mvarDataValidade
End Property



Public Property Let Fabricante(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Fabricante = 5
    mvarFabricante = vData
End Property


Public Property Get Fabricante() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Fabricante
    Fabricante = mvarFabricante
End Property



Public Property Let idLote(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.idLote = 5
    mvaridLote = vData
End Property


Public Property Get idLote() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.idLote
    idLote = mvaridLote
End Property



