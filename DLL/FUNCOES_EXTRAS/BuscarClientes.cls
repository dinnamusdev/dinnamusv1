VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LocalizarClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

Public Function Localizar(cTextoBusca As String, cCampoBusca As String) As Cliente
On Error GoTo skdjskj
Set cClienteRetorno = New Cliente
frmConsultarCliente.cCampoBuscaPadrao = cCampoBusca
frmConsultarCliente.cTextoPadrao = cTextoBusca
frmConsultarCliente.Show 1

Set Localizar = cClienteRetorno

Unload frmConsultarCliente

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Sub Class_Initialize()
On Error GoTo skdjskj
     
    
    dDaoDinnamus.AbrirConexaoUniversal True
    cMensagem = ""
    bCargarOk = True
    
    

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Private Sub Class_Terminate()
On Error GoTo skjdskdjk
    
    dDaoDinnamus.FechaConexaoUniversal , True
    
    Set dDaoDinnamus = Nothing
    
Exit Sub
skjdskdjk:
MsgBox Err.Description
End Sub
