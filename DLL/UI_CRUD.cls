VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UI_CRUD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

 
Function UI_PreecheComboBusca(cNomeTabela As String) As String
On Error GoTo skdjsksd

Dim clDadosCombo As New Collection
Dim rst_Tmp As New ADODB.Recordset
Dim cStringSQL As String

cStringSQL = "SELECT     syscolumns.name, replace(cast(sysproperties.VALUE as varchar),'(busca)','') descricao ,systypes.name Tipo" & _
" From sysobjects " & _
" INNER JOIN syscolumns ON sysobjects.id = syscolumns.id " & _
" INNER JOIN sysproperties ON  sysproperties.id=sysobjects.id and syscolumns.colid=sysproperties.smallid" & _
" inner join systypes  on systypes.xusertype = syscolumns.xusertype " & _
" WHERE     cast(sysproperties.VALUE as varchar) like '%(busca)%' and " & _
" (sysobjects.name = '" & cNomeTabela & "')  order by syscolumns.colid"
 
UI_PreecheComboBusca = cStringSQL

Exit Function
skdjsksd:
MsgBox Err.Description

End Function
 Function PreecheCombo_StringSQL(cNomeTabela As String) As String
On Error GoTo dkfjdkjf
Dim cStringSQL As String

cStringSQL = "SELECT     syscolumns.name, replace(cast(sysproperties.VALUE as varchar),'(busca)','') descricao ,systypes.name Tipo" & _
" From sysobjects " & _
" INNER JOIN syscolumns ON sysobjects.id = syscolumns.id " & _
" INNER JOIN sysproperties ON  sysproperties.id=sysobjects.id and syscolumns.colid=sysproperties.smallid" & _
" inner join systypes  on systypes.xusertype = syscolumns.xusertype " & _
" WHERE     cast(sysproperties.VALUE as varchar) like '%(busca)%' and " & _
" (sysobjects.name = '" & cNomeTabela & "')  order by syscolumns.colid"


PreecheCombo_StringSQL = cStringSQL

Exit Function
dkfjdkjf:
MsgBox Err.Description
End Function
Function UI_ValidaCampoBusca(cNomeCampo As String, cBusca As String, rstOrigemDados As ADODB.Recordset) As Boolean
On Error GoTo djskdjskj
Dim bRetorno As Boolean
Dim cTipoCampo As String

If cBusca Like "*" & Chr(39) & "*" Then Exit Function

cTipoCampo = UI_TipoCampo(cNomeCampo, rstOrigemDados)

If cTipoCampo = "datetime" And cTipoCampo = "smalldatetime" Then
   If IsDate(cBusca) Then bRetorno = True
ElseIf Not UI_CampoPrecisaAspa(cTipoCampo) Then
       If IsNumeric(cBusca) Then bRetorno = True
Else
    bRetorno = True
End If

UI_ValidaCampoBusca = bRetorno

Exit Function
djskdjskj:
MsgBox Err.Description

End Function
 Function UI_LocalizaTexto(cNomeTabela As String, cNomeCampo As String, cBusca As String, rstOrigemDados As ADODB.Recordset) As String
On Error GoTo fdjfkdj
 
Dim cStringSQL As String
Dim cTipoCampo As String
Dim bCampoString As Boolean
Dim bCampoPrecisaAspa As Boolean

cTipoCampo = UI_TipoCampo(cNomeCampo, rstOrigemDados)

bCampoPrecisaAspa = UI_CampoPrecisaAspa(cTipoCampo)
If bCampoPrecisaAspa And (cTipoCampo <> "datatime" And cTipoCampo <> "smalldatatime") Then
   bCampoString = True
End If
If cTipoCampo = "datetime" Or cTipoCampo = "smalldatetime" Then cBusca = Format(cBusca, "mm/dd/yy")

cStringSQL = "select * from " & cNomeTabela & _
             " where " & cNomeCampo & _
             IIf(bCampoString, " like ", "=") & IIf(bCampoPrecisaAspa, Chr(39), "") & cBusca & IIf(bCampoString, "%", "") & IIf(bCampoPrecisaAspa, Chr(39), "")



UI_LocalizaTexto = cStringSQL

Exit Function
fdjfkdj:
MsgBox Err.Description
End Function
 Function UI_TipoCampo(cNomeCampo As String, rstOrigemDados As ADODB.Recordset) As String
On Error GoTo dfkjdk

Dim cTipoCampo As String

With rstOrigemDados
     .MoveFirst
     .Find "name='" & cNomeCampo & "'"
     If Not .EOF Then
        cTipoCampo = !TIPO
     End If
End With

UI_TipoCampo = cTipoCampo

Exit Function
dfkjdk:
MsgBox Err.Description

End Function
 Function UI_CampoPrecisaAspa(cTipoCampo As String) As Boolean
On Error GoTo kjdkfjdk
Dim bRetorno As Boolean

If cTipoCampo = "char" Or cTipoCampo = "varchar" Or cTipoCampo = "datetime" Or cTipoCampo = "smalldatetime" Or cTipoCampo = "nvarchar" Then bRetorno = True

UI_CampoPrecisaAspa = bRetorno

Exit Function
kjdkfjdk:
MsgBox Err.Description
End Function


