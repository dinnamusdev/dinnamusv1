VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "c_Grid_Busca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private mvarCaption As String 'local copy
Private mvarNomeCampo As String 'local copy
Private mvarOperadorBusca As String 'local copy
'local variable(s) to hold property value(s)
Private mvarTipoCampo As String 'local copy
'local variable(s) to hold property value(s)
Private mvarMascara As String 'local copy
Public Property Let Mascara(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Mascara = 5
    mvarMascara = vData
End Property


Public Property Get Mascara() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Mascara
    Mascara = mvarMascara
End Property



Public Property Let TipoCampo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoCampo = 5
    mvarTipoCampo = vData
End Property


Public Property Get TipoCampo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoCampo
    TipoCampo = mvarTipoCampo
End Property



Public Property Let OperadorBusca(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.OperadorBusca = 5
    mvarOperadorBusca = vData
End Property


Public Property Get OperadorBusca() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.OperadorBusca
    OperadorBusca = mvarOperadorBusca
End Property



Public Property Let NomeCampo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeCampo = 5
    mvarNomeCampo = vData
End Property


Public Property Get NomeCampo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeCampo
    NomeCampo = mvarNomeCampo
End Property



Public Property Let Caption(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Caption = 5
    mvarCaption = vData
End Property


Public Property Get Caption() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Caption
    Caption = mvarCaption
End Property



