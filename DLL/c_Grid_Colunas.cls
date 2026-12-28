VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "c_Grid_Colunas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarNome As String 'local copy
Private mvarTamanho As Long 'local copy
Private mvarMascara As String 'local copy
'local variable(s) to hold property value(s)
Private mvarAlinhamento As Integer 'local copy
Public Property Let Alinhamento(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Alinhamento = 5
    mvarAlinhamento = vData
End Property


Public Property Get Alinhamento() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Alinhamento
    Alinhamento = mvarAlinhamento
End Property



'local variable(s) to hold property value(s)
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



Public Property Let Tamanho(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Tamanho = 5
    mvarTamanho = vData
End Property


Public Property Get Tamanho() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Tamanho
    Tamanho = mvarTamanho
End Property



Public Property Let Nome(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Nome = 5
    mvarNome = vData
End Property


Public Property Get Nome() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Nome
    Nome = mvarNome
End Property



