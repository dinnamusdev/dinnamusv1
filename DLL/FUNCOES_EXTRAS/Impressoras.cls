VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Impressoras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Public Function ImpressorasDisponiveis() As Collection
On Error GoTo kdjfkdjfk
Dim clImpressora As New Collection

frmImpressoras.Show 1

clImpressora.Add pImpressoraSelecionada

Set ImpressorasDisponiveis = clImpressora

Exit Function
kdjfkdjfk:
MsgBox Err.Description

End Function
