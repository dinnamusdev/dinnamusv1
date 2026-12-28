VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LogAtividades_br"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private lgLogVO As LogAtividades_vo
Private nHandleLog As Integer
Private rstLOGAtividades As ADODB.Recordset
Private cNomeArquivo As String
Public Function LogAtividades_ConteudoArquivoLOG() As ADODB.Recordset
On Error GoTo skdjskjk
       

       If rstLOGAtividades.RecordCount = 0 Then
          Set LogAtividades_ConteudoArquivoLOG = LogAtividades_Criar_Obj_Persistencia_Vazio()
       Else
          Set LogAtividades_ConteudoArquivoLOG = XML_Para_Recordset(LerArquivo(cNomeArquivo))
       End If
       
Exit Function
skdjskjk:
MsgBox Err.Description
End Function
Public Function LogAtividades_Iniciar(cArquivoLOG As String) As Boolean
On Error GoTo dkjfdkjk
cNomeArquivo = cArquivoLOG
LogAtividades_Iniciar = VerificarArquivoLOG(cArquivoLOG)

Exit Function
dkjfdkjk:
MsgBox Err.Description

End Function


Private Function LogAtividades_Iniciar_Obj_Persistencia() As Boolean
On Error GoTo jkdfjdkj

Set rstLOGAtividades = LogAtividades_Criar_Obj_Persistencia_Vazio()

LogAtividades_Iniciar_Obj_Persistencia = True

Exit Function
jkdfjdkj:
MsgBox Err.Description
End Function
Private Function LogAtividades_Criar_Obj_Persistencia_Vazio() As ADODB.Recordset
On Error GoTo kdjksj

Dim rstObjetoVazio As New ADODB.Recordset

With rstObjetoVazio
    .Fields.Append "NomeArquivo", adVarChar, 100
    .Fields.Append "DataIdentificacao", adDate, 10
    .Fields.Append "HoraIdentificacao", adVarChar, 8
    .Fields.Append "DataRecebido", adDate, 10
    .Fields.Append "HoraRecebido", adVarChar, 8
    .Fields.Append "Recebido", adBoolean, 8
    .Open , , adOpenStatic, adLockBatchOptimistic
End With

Set LogAtividades_Criar_Obj_Persistencia_Vazio = rstObjetoVazio

Exit Function
kdjksj:
MsgBox Err.Description

End Function


Public Function LogAtividades_Inserir(lgVoLogAtividadesVO_Inserir As LogAtividades_vo) As Boolean
On Error GoTo dkfjdk

With rstLOGAtividades
     .AddNew
     !NomeArquivo = lgVoLogAtividadesVO_Inserir.cArquivo
     !DataIdentificacao = lgVoLogAtividadesVO_Inserir.dDataIdentificacao
     !HoraIdentificacao = lgVoLogAtividadesVO_Inserir.cHoraIdentificacao
     !DataRecebido = lgVoLogAtividadesVO_Inserir.dDataRecebido
     !HoraRecebido = lgVoLogAtividadesVO_Inserir.cHoraRecebido
     !recebido = False
     .UpdateBatch adAffectAllChapters
End With

If Not LogAtividade_PersistirLog(cNomeArquivo) Then Exit Function

LogAtividades_Inserir = True

Exit Function
dkfjdk:
MsgBox Err.Description
Resume Next
End Function


Private Function LogAtividade_PersistirLog(cNomeArquivoLOG As String) As Boolean

On Error GoTo asdkjadkaj

Dim cConteudoArquivoLOG_XML As String

cConteudoArquivoLOG_XML = Recordset_Para_XML(rstLOGAtividades)

If GravaLinhaNoArquivo(cNomeArquivoLOG, cConteudoArquivoLOG_XML) = 0 Then Exit Function

LogAtividade_PersistirLog = True

Exit Function
asdkjadkaj:
MsgBox Err.Description

End Function


Private Function CriarArquivo(NomeDoArquivo As String) As Integer
On Error GoTo dfkjdfkj

nArquivoLivre = FreeFile
Open NomeDoArquivo For Binary As #nArquivoLivre
CriarArquivo = nArquivoLivre

Exit Function
dfkjdfkj:
MsgBox Err.Description & "-CriaArquivo", vbExclamation
CriarArquivo = 0
Exit Function
End Function
Private Function GravaLinhaNoArquivo(cArquivoLOG As String, ByVal cLinha As String) As Integer
On Error GoTo dkjfdkj
Dim nArquivo As Integer

nArquivo = CriarArquivo(cArquivoLOG)

Put #nArquivo, , cLinha

Close #nArquivo

GravaLinhaNoArquivo = 1

Exit Function
dkjfdkj:
MsgBox Err.Description & " - GravaLinhaNoArquivo", vbExclamation
 
 
End Function

Private Function VerificarArquivoLOG(cNomeArquivo As String) As Boolean
On Error GoTo kjfkjfk
 
Dim cArquivoEncontrado As String
cArquivoEncontrado = UCase(Dir(cNomeArquivo))

If Not UCase(cNomeArquivo) Like "*" & cArquivoEncontrado Or Len(Trim(cArquivoEncontrado)) = 0 Then
   If Not LogAtividades_Iniciar_Obj_Persistencia Then Exit Function
Else
   Set rstLOGAtividades = XML_Para_Recordset(LerArquivo(cNomeArquivo))
End If
 
VerificarArquivoLOG = True

Exit Function
kjfkjfk:
MsgBox Err.Description
End Function

Private Function LerArquivo(cNomeDoArquivo As String) As String
On Error GoTo SDKJDFKJ

    Dim cLetra As String
        
    nArquivoLivre = FreeFile
        
    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Open cNomeDoArquivo For Input As #nArquivoLivre
     
    cLetra = " "
    
    While Not EOF(nArquivoLivre)
     
            Line Input #nArquivoLivre, cLetra
            
            cConteudoDoArquivo = cConteudoDoArquivo & cLetra & Chr(10) & Chr(13)
            
    Wend
    
    Close #nArquivoLivre
    
    LerArquivo = cConteudoDoArquivo
 
Exit Function
SDKJDFKJ:
MsgBox Err.Description
LerArquivo = Err.Number
 
End Function


Private Sub LogAtividades_Finanlizar()
            Close #nHandleLog
End Sub

Private Sub Class_Terminate()
                        
            LogAtividades_Finanlizar
            Set rstLOGAtividades = Nothing
End Sub


Public Function LogAtividades_RetornaAtividade(cArquivo As String) As LogAtividades_vo
On Error GoTo kdjskj

Set lgLogVO = New LogAtividades_vo

With rstLOGAtividades
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "NomeArquivo='" & cArquivo & "'"
        If Not .EOF Then
           lgLogVO.cArquivo = cArquivo
           lgLogVO.dDataIdentificacao = IIf(IsNull(!DataIdentificacao), "", !DataIdentificacao)
           lgLogVO.cHoraIdentificacao = IIf(IsNull(!HoraIdentificacao), "", !HoraIdentificacao)
           lgLogVO.dDataRecebido = IIf(IsNull(!DataRecebido), "", !DataRecebido)
           lgLogVO.cHoraRecebido = IIf(IsNull(!HoraRecebido), "", !HoraRecebido)
        End If
     End If
End With

Set LogAtividades_RetornaAtividade = lgLogVO

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Public Function LogAtividades_Procurar(cArquivo As String) As Boolean

On Error GoTo kdjskj

With rstLOGAtividades
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "NomeArquivo='" & cArquivo & "'"
        If Not .EOF Then
           LogAtividades_Procurar = True
        End If
     End If
End With

Exit Function
kdjskj:
MsgBox Err.Description

End Function


Function LogAtividades_Atualizar(lgLogVO_Atualizar As LogAtividades_vo) As Boolean
On Error GoTo dksjdks

With rstLOGAtividades
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("NomeArquivo='" & lgLogVO_Atualizar.cArquivo & "'")
        If Not .EOF Then
           !DataRecebido = lgLogVO_Atualizar.dDataRecebido
           !HoraRecebido = lgLogVO_Atualizar.cHoraRecebido
           .UpdateBatch adAffectAllChapters
           If Not LogAtividade_PersistirLog(cNomeArquivo) Then Exit Function
        End If
     End If
End With

LogAtividades_Atualizar = True

Exit Function
dksjdks:
MsgBox Err.Description
End Function
