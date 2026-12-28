VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PadraoContabil_Itens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigoPadraoContabil As Integer 'local copy
Private mvarConta As Integer 'local copy
Private mvarTipo As String 'local copy
Private mvarIdentificadorCampo As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarid As Long 'local copy
Public Property Let id(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.id = 5
    mvarid = vData
End Property


Public Property Get id() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.id
    id = mvarid
End Property



Public Property Let IdentificadorCampo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IdentificadorCampo = 5
    mvarIdentificadorCampo = vData
End Property


Public Property Get IdentificadorCampo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IdentificadorCampo
    IdentificadorCampo = mvarIdentificadorCampo
End Property



Public Property Let Tipo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Tipo = 5
    mvarTipo = vData
End Property


Public Property Get Tipo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Tipo
    Tipo = mvarTipo
End Property



Public Property Let Conta(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Conta = 5
    mvarConta = vData
End Property


Public Property Get Conta() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Conta
    Conta = mvarConta
End Property



Public Property Let CodigoPadraoContabil(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoPadraoContabil = 5
    mvarCodigoPadraoContabil = vData
End Property


Public Property Get CodigoPadraoContabil() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoPadraoContabil
    CodigoPadraoContabil = mvarCodigoPadraoContabil
End Property



