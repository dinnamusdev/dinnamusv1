VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LogAtividades_vo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvardDataIdentificacao As Date 'local copy
Private mvarcHoraIdentificacao As String 'local copy
Private mvardDataRecebido As Date 'local copy
Private mvarcHoraRecebido As String 'local copy
Private mvarcArquivo As String 'local copy
Public Property Let cArquivo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cArquivo = 5
    mvarcArquivo = vData
End Property


Public Property Get cArquivo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cArquivo
    cArquivo = mvarcArquivo
End Property



Public Property Let cHoraRecebido(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cHoraRecebido = 5
    mvarcHoraRecebido = vData
End Property


Public Property Get cHoraRecebido() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cHoraRecebido
    cHoraRecebido = mvarcHoraRecebido
End Property



Public Property Let dDataRecebido(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.dDataRecebido = 5
    mvardDataRecebido = vData
End Property


Public Property Get dDataRecebido() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.dDataRecebido
    dDataRecebido = mvardDataRecebido
End Property



Public Property Let cHoraIdentificacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cHoraIdentificacao = 5
    mvarcHoraIdentificacao = vData
End Property


Public Property Get cHoraIdentificacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cHoraIdentificacao
    cHoraIdentificacao = mvarcHoraIdentificacao
End Property



Public Property Let dDataIdentificacao(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.dDataIdentificacao = 5
    mvardDataIdentificacao = vData
End Property


Public Property Get dDataIdentificacao() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.dDataIdentificacao
    dDataIdentificacao = mvardDataIdentificacao
End Property



