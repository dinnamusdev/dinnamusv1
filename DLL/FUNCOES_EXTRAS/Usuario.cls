VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Usuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarSigla As String 'local copy
Private mvarSenha As String 'local copy
Private mvarNome As String 'local copy
'local variable(s) to hold property value(s)
Private mvarCodigo As Integer 'local copy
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



Public Property Let senha(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Senha = 5
    mvarSenha = vData
End Property


Public Property Get senha() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Senha
    senha = mvarSenha
End Property



Public Property Let sigla(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Sigla = 5
    mvarSigla = vData
End Property


Public Property Get sigla() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Sigla
    sigla = mvarSigla
End Property



