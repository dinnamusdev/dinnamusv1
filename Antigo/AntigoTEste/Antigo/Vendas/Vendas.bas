Attribute VB_Name = "vendas"
Public Const cMensagemVendaNaoConcluida   As String = "Não foi possivel iniciar o processo de venda" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista , entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemOSNAOConcluida   As String = "Não foi possivel iniciar o processamento da OS" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista, entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemProcedimentoOK As String = "Procedimento realizado com sucesso !!!"
Public Const cMensagemProcedimentoNaoConcluido As String = "Procedimento não realizado . Favor tentar novamente"
Public Const cMensagemServidorBancoSemComunicacao As String = "Não foi possível estabelecer comunicação com o servidor de banco de dados!!!"
Public Const cMensagemContateOSuporte As String = "Tente novamente . Caso o problema persista ,contate o Suporte DTI"
Public Const cMensagemFalhaRecebCrediario   As String = "Não foi possivel realizar o processo de Recebimento do Crediario" & vbCrLf & vbCrLf
Public cnConexaoUniversal As New ADODB.Connection
Public Function InicializaConexao(cStringConn As String, Optional bCancelaTransacao As Boolean) As Boolean
On Error GoTo skdjskdks

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateClosed Then
      cnConexaoUniversal.CursorLocation = adUseClient
      cnConexaoUniversal.Open cStringConn
      If Not bCancelaTransacao Then
         cnConexaoUniversal.IsolationLevel = adXactReadUncommitted
         cnConexaoUniversal.BeginTrans
      End If
   
   End If
End If


InicializaConexao = True

Exit Function
skdjskdks:
MsgBox Err.Description

End Function
Function TerminaConexao(Optional bForcaRollback As Boolean, Optional bCancelaTransacao As Boolean) As Boolean
On Error GoTo dfkjfkjd

Dim bEncontrouErros As Boolean

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateOpen Then
        With cnConexaoUniversal
             If Not bCancelaTransacao Then
                If .Errors.Count > 0 Or bForcaRollback Then
                   .RollbackTrans
                   bEncontrouErros = True
                Else
                   .CommitTrans
                End If
             End If
             .Close
             Set cnConexaoUniversal = Nothing
        End With
        
    End If
End If

If bEncontrouErros Then
   TerminaConexao = False
Else
   TerminaConexao = True
End If

Exit Function
dfkjfkjd:
MsgBox Err.Description


End Function

