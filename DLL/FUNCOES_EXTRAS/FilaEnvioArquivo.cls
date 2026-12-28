VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FilaEnvioArquivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarData As Date 'local copy
Private mvarNomeModulo As String 'local copy
Private mvarIDRegistro As Double 'local copy
Private mvarNomeArquvo As String 'local copy
Private mclFilaEnvioTransmitir As clFilaArquiivoTRX
'local variable(s) to hold property value(s)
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



Private Sub Class_Initialize()
    'create the mFilaEnvioArquivoTransmitir object when the FilaEnvioArquivo class is created
    Set mclFilaEnvioTransmitir = New clFilaArquiivoTRX
     
End Sub

Public Property Let cl_FilaEnvioTransmitir(vclFilaArquivoTRX As clFilaArquiivoTRX)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeArquvo = 5
    Set mclFilaEnvioTransmitir = vclFilaArquivoTRX
    
End Property
Public Property Get cl_FilaEnvioTransmitir() As clFilaArquiivoTRX
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeArquvo
     Set cl_FilaEnvioTransmitir = mclFilaEnvioTransmitir
End Property


Public Property Let NomeArquvo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeArquvo = 5
    mvarNomeArquvo = vData
End Property


Public Property Get NomeArquvo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeArquvo
    NomeArquvo = mvarNomeArquvo
End Property



Public Property Let IDRegistro(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IDRegistro = 5
    mvarIDRegistro = vData
End Property


Public Property Get IDRegistro() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IDRegistro
    IDRegistro = mvarIDRegistro
End Property



Public Property Let NomeModulo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeModulo = 5
    mvarNomeModulo = vData
End Property


Public Property Get NomeModulo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeModulo
    NomeModulo = mvarNomeModulo
End Property



Public Property Let Data(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Data = 5
    mvarData = vData
End Property


Public Property Get Data() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Data
    Data = mvarData
End Property




