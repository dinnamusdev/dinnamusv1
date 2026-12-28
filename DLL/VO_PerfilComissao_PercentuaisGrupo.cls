VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VO_PerfilCom_PercGr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodPerfilComissao As Integer 'local copy
Private mvarCodigoGrupo As Integer 'local copy
Private mvarPercentual As Currency 'local copy
Public Property Let Percentual(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Percentual = 5
    mvarPercentual = vData
End Property


Public Property Get Percentual() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Percentual
    Percentual = mvarPercentual
End Property



Public Property Let CodigoGrupo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoGrupo = 5
    mvarCodigoGrupo = vData
End Property


Public Property Get CodigoGrupo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoGrupo
    CodigoGrupo = mvarCodigoGrupo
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



