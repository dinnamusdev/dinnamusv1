VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ServidorSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarNome As String 'local copy
Private mvarUsuario As String 'local copy
Private mvarSenha As String 'local copy
Private mvarBanco As Variant 'local copy
Public Property Let Banco(ByVal vData As Variant)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Banco = 5
    mvarBanco = vData
End Property


Public Property Set Banco(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Banco = Form1
    Set mvarBanco = vData
End Property


Public Property Get Banco() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Banco
    If IsObject(mvarBanco) Then
        Set Banco = mvarBanco
    Else
        Banco = mvarBanco
    End If
End Property



Public Property Let Senha(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Senha = 5
    mvarSenha = vData
End Property


Public Property Get Senha() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Senha
    Senha = mvarSenha
End Property



Public Property Let Usuario(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Usuario = 5
    mvarUsuario = vData
End Property


Public Property Get Usuario() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Usuario
    Usuario = mvarUsuario
End Property



Public Property Let Host(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Nome = 5
    mvarNome = vData
End Property


Public Property Get Host() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Nome
    Host = mvarNome
End Property




