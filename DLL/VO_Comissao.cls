VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VO_Comissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodPerfilComissao As Integer 'local copy
Private mvarNomePerfilComissao As String 'local copy
Private mvarLoja As Integer 'local copy
Public Property Let Loja(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Loja = 5
    mvarLoja = vData
End Property


Public Property Get Loja() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Loja
    Loja = mvarLoja
End Property



Public Property Let NomePerfilComissao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomePerfilComissao = 5
    mvarNomePerfilComissao = vData
End Property


Public Property Get NomePerfilComissao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomePerfilComissao
    NomePerfilComissao = mvarNomePerfilComissao
End Property



Public Property Let CodPerfilComissao(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodPerfilComissao = 5
    mvarCodPerfilComissao = vData
End Property


Public Property Get CodPerfilComissao() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodPerfilComissao
    CodPerfilComissao = mvarCodPerfilComissao
End Property

