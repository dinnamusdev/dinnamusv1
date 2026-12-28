VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PadraoContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"clPadraoContabilItens"
'local variable(s) to hold property value(s)
Private mvarCodigo As Integer 'local copy
Private mvarNome As String 'local copy
Private mvarclPadraoContabilItens As clPadraoContabilItens


Public Property Get clPadraoContabilItens() As clPadraoContabilItens
    If mvarclPadraoContabilItens Is Nothing Then
        Set mvarclPadraoContabilItens = New clPadraoContabilItens
    End If


    Set clPadraoContabilItens = mvarclPadraoContabilItens
End Property


Public Property Set clPadraoContabilItens(vData As clPadraoContabilItens)
    Set mvarclPadraoContabilItens = vData
End Property
Private Sub Class_Terminate()
    Set mvarclPadraoContabilItens = Nothing
End Sub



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



