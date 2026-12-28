VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Usuario_Acesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private mvarCodigoUsuario As Integer 'local copy
Private mvarCodigoModulo As Integer 'local copy
Private mvarPermitir As Boolean 'local copy
Public Property Let Permitir(ByVal vData As Boolean)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Permitir = 5
    mvarPermitir = vData
End Property


Public Property Get Permitir() As Boolean
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Permitir
    Permitir = mvarPermitir
End Property



Public Property Let CodigoModulo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoModulo = 5
    mvarCodigoModulo = vData
End Property


Public Property Get CodigoModulo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoModulo
    CodigoModulo = mvarCodigoModulo
End Property



Public Property Let CodigoUsuario(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoUsuario = 5
    mvarCodigoUsuario = vData
End Property


Public Property Get CodigoUsuario() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoUsuario
    CodigoUsuario = mvarCodigoUsuario
End Property



