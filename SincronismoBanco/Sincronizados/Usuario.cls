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
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarNome As String 'local copy
Private mvarSigla As String 'local copy
Private mvarSenha As Variant 'local copy
Private mvarCodigoUsuario As Integer 'local copy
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



Public Property Let Senha(ByVal vData As Variant)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Senha = 5
    mvarSenha = vData
End Property


Public Property Set Senha(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Senha = Form1
    Set mvarSenha = vData
End Property


Public Property Get Senha() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Senha
    If IsObject(mvarSenha) Then
        Set Senha = mvarSenha
    Else
        Senha = mvarSenha
    End If
End Property



Public Property Let Sigla(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Sigla = 5
    mvarSigla = vData
End Property


Public Property Get Sigla() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Sigla
    Sigla = mvarSigla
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



