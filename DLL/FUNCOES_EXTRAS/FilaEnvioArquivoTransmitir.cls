VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FilaEnvioArquivoTRX"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarDataHoraEnviar As Date 'local copy
Private mvarLojaDestino As Integer 'local copy
Private mvarEmail As String 'local copy
Public Property Let Email(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Email = 5
    mvarEmail = vData
End Property


Public Property Get Email() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Email
    Email = mvarEmail
End Property



Public Property Let LojaDestino(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.LojaDestino = 5
    mvarLojaDestino = vData
End Property


Public Property Get LojaDestino() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.LojaDestino
    LojaDestino = mvarLojaDestino
End Property



Public Property Let DataHoraEnviar(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataHoraEnviar = 5
    mvarDataHoraEnviar = vData
End Property


Public Property Get DataHoraEnviar() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataHoraEnviar
    DataHoraEnviar = mvarDataHoraEnviar
End Property




