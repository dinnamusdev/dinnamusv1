VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Biometria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Public Function Biometria_CapturarDigital_Cliente(nCodigoCliente As Long) As Integer
On Error GoTo sdjhsj


 
Biometria_CapturarDigital_Cliente = BioCadastra(nCodigoCliente)
 


Exit Function
sdjhsj:
MsgBox Err.Description

End Function

Public Function Biometria_Identificar(Optional nCodigo As Integer) As Integer
On Error GoTo skjskj



Biometria_Identificar = BioValida(nCodigo)




Exit Function
skjskj:
MsgBox Err.Description

End Function
