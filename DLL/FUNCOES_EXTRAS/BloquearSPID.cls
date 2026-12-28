VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BloquearSPID"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"BloquearSpid"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private dDaoBloqSpid As New DAO_DinnamuS.Conexao
Function Iniciar() As Boolean
On Error GoTo skdjskj

Iniciar = dDaoBloqSpid.AbrirConexaoUniversal(True)



Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function SpidAtual(cnConexao As ADODB.Connection) As Integer
On Error GoTo skdjskj

SpidAtual = cnConexao.Execute("select @@SPID SpidAtual").Fields("SpidAtual").Value

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function BloquearSpid(nSpid As Integer) As Boolean
On Error GoTo skdjskj

dDaoBloqSpid.IniciarTransaction

BloquearSpid = dDaoBloqSpid.ExecutaSQL("insert into Sincronismo_SpidBloqueados(Processo) values (" & nSpid & ")")

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function LiberarSpid() As Boolean
On Error GoTo skdjskj

LiberarSpid = dDaoBloqSpid.DefazerTransacao

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Terminar() As Boolean
On Error GoTo skdjskj

dDaoBloqSpid.FechaConexaoUniversal , True

Set dDaoBloqSpid = Nothing

Exit Function
skdjskj:
MsgBox Err.Description
End Function



