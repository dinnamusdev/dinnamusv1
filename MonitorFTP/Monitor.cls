VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Monitor_vo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarcUsuarioFTP As String 'local copy
Private mvarcServidorFTP As String 'local copy
Private mvarcSenhaFTP As String 'local copy
Private mvarcPastaArquivos_ServidorFTP As String 'local copy
Private mvarcTipoArquivosMonitorar As String 'local copy
Private mvarcPastaLocalArmazenamento As String 'local copy
'local variable(s) to hold property value(s)
Private mvarcArquivoLOG As String 'local copy
Public Property Let cArquivoLOG(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cArquivoLOG = 5
    mvarcArquivoLOG = vData
End Property


Public Property Get cArquivoLOG() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cArquivoLOG
    cArquivoLOG = mvarcArquivoLOG
End Property



Public Property Let cPastaLocalArmazenamento(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cPastaLocalArmazenamento = 5
    mvarcPastaLocalArmazenamento = vData
End Property


Public Property Get cPastaLocalArmazenamento() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cPastaLocalArmazenamento
    cPastaLocalArmazenamento = mvarcPastaLocalArmazenamento
End Property



Public Property Let cTipoArquivosMonitorar(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cTipoArquivosMonitorar = 5
    mvarcTipoArquivosMonitorar = vData
End Property


Public Property Get cTipoArquivosMonitorar() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cTipoArquivosMonitorar
    cTipoArquivosMonitorar = mvarcTipoArquivosMonitorar
End Property



Public Property Let cPastaArquivos_ServidorFTP(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cPastaArquivos_ServidorFTP = 5
    mvarcPastaArquivos_ServidorFTP = vData
End Property


Public Property Get cPastaArquivos_ServidorFTP() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cPastaArquivos_ServidorFTP
    cPastaArquivos_ServidorFTP = mvarcPastaArquivos_ServidorFTP
End Property



Public Property Let cSenhaFTP(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cSenhaFTP = 5
    mvarcSenhaFTP = vData
End Property


Public Property Get cSenhaFTP() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cSenhaFTP
    cSenhaFTP = mvarcSenhaFTP
End Property



Public Property Let cServidorFTP(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cServidorFTP = 5
    mvarcServidorFTP = vData
End Property


Public Property Get cServidorFTP() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cServidorFTP
    cServidorFTP = mvarcServidorFTP
End Property



Public Property Let cUsuarioFTP(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cUsuarioFTP = 5
    mvarcUsuarioFTP = vData
End Property


Public Property Get cUsuarioFTP() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cUsuarioFTP
    cUsuarioFTP = mvarcUsuarioFTP
End Property



