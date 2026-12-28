VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Double 'local copy
Private mvarNome As String 'local copy
Private mvaridunico As Double 'local copy
Private mvarCPF As String 'local copy
Private mvarCNPJ As String 'local copy
Private mvarTipoCli As Variant 'local copy
Public Property Let TipoCli(ByVal vData As Variant)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoCli = 5
    mvarTipoCli = vData
End Property


Public Property Set TipoCli(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.TipoCli = Form1
    Set mvarTipoCli = vData
End Property


Public Property Get TipoCli() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoCli
    If IsObject(mvarTipoCli) Then
        Set TipoCli = mvarTipoCli
    Else
        TipoCli = mvarTipoCli
    End If
End Property



Public Property Let CNPJ(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CNPJ = 5
    mvarCNPJ = vData
End Property


Public Property Get CNPJ() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CNPJ
    CNPJ = mvarCNPJ
End Property



Public Property Let CPF(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CPF = 5
    mvarCPF = vData
End Property


Public Property Get CPF() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CPF
    CPF = mvarCPF
End Property



Public Property Let idunico(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.idunico = 5
    mvaridunico = vData
End Property


Public Property Get idunico() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.idunico
    idunico = mvaridunico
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



Public Property Let Codigo(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get Codigo() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    Codigo = mvarCodigo
End Property



