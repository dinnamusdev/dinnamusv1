VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form RealizarConfirmacao 
   BackColor       =   &H00DDECEE&
   Caption         =   "Detalhes da Confirmação"
   ClientHeight    =   6150
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11640
   LinkTopic       =   "Form2"
   ScaleHeight     =   6150
   ScaleWidth      =   11640
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Realizar Confirmação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   105
      TabIndex        =   2
      Top             =   5505
      Width           =   1980
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9525
      TabIndex        =   1
      Top             =   5505
      Width           =   1980
   End
   Begin MSDataGridLib.DataGrid dbgConfirmacao 
      Height          =   5235
      Left            =   105
      TabIndex        =   0
      Top             =   255
      Width           =   11385
      _ExtentX        =   20082
      _ExtentY        =   9234
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Codigo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "DataRecebimento"
         Caption         =   "Data Recebimento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "HoraRecebimento"
         Caption         =   "Hora Recebimento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "situacao"
         Caption         =   "Situação"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "UsuarioRecebedor"
         Caption         =   "Usuario Recebedor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "Confirmar"
         Caption         =   "Confirmar?"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "SIM"
            FalseValue      =   "NAO"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   1725,165
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   1755,213
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   2805,166
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2055,118
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Pressione [S/N] para executar ou não o procedimento de confirmação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2160
      TabIndex        =   3
      Top             =   5640
      Width           =   7410
   End
End
Attribute VB_Name = "RealizarConfirmacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub DataGrid1_Click()

End Sub

Private Sub Command2_Click()
On Error GoTo sdkjsdkj

   Dim rst_tmpConfirmar As New ADODB.Recordset
   Dim cMensagem As String
   Set rst_tmpConfirmar = dbgConfirmacao.DataSource
   
   With rst_tmpConfirmar
        If .RecordCount = 0 Then
           MsgBox "Não existem transferencias para serem confirmadas", vbInformation
           Exit Sub
        Else
           .MoveFirst
           .Find ("confirmar=true")
           If .EOF Then
               MsgBox "Não existem transferencias para serem confirmadas", vbInformation
               Exit Sub
           End If
        End If
   End With

If MsgBox("Deseja confirmar as TRANSFERENCIAS selecionadas ?", vbYesNo + vbInformation, "Confirmar Transferencia") = vbYes Then
   
   cMensagem = IniciarConfirmacao(rst_tmpConfirmar, Form1.lojaAtual.Recordset!Codigo, ConsultaTransferencia.Caminho)
   If Len(Trim(cMensagem)) > 0 Then
      MsgBox cMensagem, vbInformation, "Ocorreram problemas durante a confirmação"
   Else
      MsgBox "Confirmações Realizadas com sucesso !!!!", vbInformation, "Confirmações Efetivadas"
      Unload Me
   End If
   
End If
Exit Sub
sdkjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgConfirmacao_KeyPress(KeyAscii As Integer)
On Error Resume Next
     If dbgConfirmacao.Columns(3) Like "*AGUARDANDO*" Then
        If UCase(Chr(KeyAscii)) = "S" Then
           dbgConfirmacao.Columns(5).text = "SIM"
        ElseIf UCase(Chr(KeyAscii)) = "N" Then
            dbgConfirmacao.Columns(5).text = "NAO"
        End If
     End If
         
End Sub
Function IniciarConfirmacao(rstAConfirmar As ADODB.Recordset, nCodigoLoja As Integer, cCaminho As String) As String
On Error GoTo sakdjaskdjsk
Dim cMsg As String
With rstAConfirmar
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                
                  If !confirmar And !Situacao Like "*AGUARDANDO*" Then
                     If Not ConfirmarTransferencia(!Codigo, !Situacao, nCodigoLoja, cCaminho) Then
                        cMsg = cMsg & "TRANSFERENCIA NÃO CONFIRMADA " & !Codigo & vbCrLf
                     End If
                  End If
                  .MoveNext
        Wend
     End If
End With

IniciarConfirmacao = cMsg

Exit Function
sakdjaskdjsk:
MsgBox Err.Description
Resume Next

End Function
Function AtualizaSituacaoTransferencia(nCodigoTransf As Double, nSituacao As Integer, Optional cUsuarioRecebedor As String, Optional dDataRecebimento As Date, Optional cHoraRecebimento As String, Optional dDataCancelamento As Date) As Boolean
On Error GoTo ahdaksjdkja


cStringSQL = "update dadostransf set situacao=" & nSituacao & IIf(dDataCancelamento <> CDate("00:00:00"), ",datacancelamento='" & Format(dDataCancelamento, "mm/dd/yy") & "'", "") & IIf(Len(Trim(cUsuarioRecebedor)) > 0, ",usuariorecebedor='" & cUsuarioRecebedor & "',datarecebimento='" & Format(dDataRecebimento, "mm/dd/yy") & "', horarecebimento='" & cHoraRecebimento & "', dataconfirmacao='" & Format(date, "mm/dd/yy") & "',horaconfirmacao='" & Time & "'", "") & " where codigo=" & nCodigoTransf

ConsultaTransferencia.cnConnection.Execute cStringSQL

If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
   Exit Function
End If

AtualizaSituacaoTransferencia = True



Exit Function
ahdaksjdkja:
MsgBox Err.Description

End Function

Function CancelarTransferenciaNaoRecebida(nCodigoTransf As Double, nLojaAtual As Integer) As Boolean
 On Error GoTo adhasjda
 
 ConsultaTransferencia.cnConnection.CursorLocation = adUseClient
 ConsultaTransferencia.cnConnection.BeginTrans
 
 
 
 If Not AtualizaSituacaoTransferencia(nCodigoTransf, 5, , , , date) Then Exit Function
 
 If Not DesfazTodaMovimentacaoGeradaPelaTransferencia(nCodigoTransf, nLojaAtual) Then
    ConsultaTransferencia.cnConnection.RollbackTrans
    Exit Function
 End If
 
 
 If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
    ConsultaTransferencia.cnConnection.RollbackTrans
    Exit Function
 Else
    ConsultaTransferencia.cnConnection.CommitTrans
 End If
 
 
 
 CancelarTransferenciaNaoRecebida = True
 
 Exit Function
adhasjda:
 MsgBox Err.Description
  

End Function
Function DesfazTodaMovimentacaoGeradaPelaTransferencia(nCodigoTransferencia As Double, nCodigoLoja As Integer) As Boolean
On Error GoTo skjdskjk
Dim nFilialOrigem As Integer
Dim nEstoqueAtual As Integer
Dim nNumeroMovimentacao As Long
Dim rst_itens_transferidos As New ADODB.Recordset

nFilialOrigem = CodigoDaFilialOrigem(nCodigoTransferencia)
'faz um ajuste de entrada
nNumeroMovimentacao = ReceberEstoqueMatriz.CriaDetalheMovimentacao(ConsultaTransferencia.cnConnection, 3, nCodigoTransferencia, nCodigoLoja, nFilialOrigem)

If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
   Exit Function
End If

Set rst_itens_transferidos = ConsultaTransferencia.cnConnection.Execute("select itensmovtrans.codprod,itensmovtrans.quantidade, estoquefilial.estoque estoqueinicial from itensmovtrans inner join itensgradeproduto on itensmovtrans.codprod=itensgradeproduto.chaveunica inner join estoquefilial on estoquefilial.codigoproduto=itensgradeproduto.chaveunica where estoquefilial.codigofilial=" & nFilialOrigem & " and itensmovtrans.codigo=" & nCodigoTransferencia)

With rst_itens_transferidos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   nEstoqueAtual = IIf(IsNull(rst_itens_transferidos!estoqueinicial), 0, rst_itens_transferidos!estoqueinicial) + IIf(IsNull(!Quantidade), 0, !Quantidade)
                   'atualiza estoque atual
                   If Not GeraMovimentacaoDosItensNoEstoque(nNumeroMovimentacao, !codprod, !Quantidade, nEstoqueAtual, nCodigoLoja, nFilialOrigem) Then
                      Exit Function
                   End If
                  .MoveNext
        Wend
     End If
End With

DesfazTodaMovimentacaoGeradaPelaTransferencia = True

Exit Function
skjdskjk:
MsgBox Err.Description

End Function
Function GeraMovimentacaoDosItensNoEstoque(nNumeroMovimentacao As Long, nCodigoProduto As Long, nQuantidade As Integer, nEstoque As Integer, nLojaAtual As Integer, nFilial As Integer) As Boolean
On Error GoTo skdjskdjk

        Dim nEstoqueAtual As Integer
        
        'atualiza estoque atual
        ConsultaTransferencia.cnConnection.Execute ("update itensgradeproduto set estoqueinicial=" & nEstoque & " where chaveunica=" & nCodigoProduto)
        If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
           Exit Function
        End If
        
        ConsultaTransferencia.cnConnection.Execute ("update estoquefilial set estoque=" & nEstoque & " where codigoproduto=" & nCodigoProduto & " and codigofilial=" & nFilial & " and Codigoloja=" & nLojaAtual)
        If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
           Exit Function
        End If
        
                   
        'gera movimentacao de estoque
        ConsultaTransferencia.cnConnection.Execute "insert into itensmovestoque (chaveunica,codigo,codprod,data,quantidade,loja) values (" & GerarNovoCodigoTabela(ConsultaTransferencia.cnConnection.ConnectionString, "itensmovestoque", False) & "," & _
        nNumeroMovimentacao & "," & nCodigoProduto & ",'" & Format(date, "mm/dd/yy") & "'," & _
        Abs(nQuantidade) & "," & nLojaAtual & ")"
               
        If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
           Exit Function
        End If

        GeraMovimentacaoDosItensNoEstoque = True

Exit Function
skdjskdjk:
MsgBox Err.Description

End Function

Function ConfirmarTransferenciaRecebidaTotalmente(nCodigoTransf As Double, nLojaAtual As Integer, cCaminho As String) As Boolean

On Error GoTo dkjsdkjdkdsjk

Dim rst_tmp_detalhes_retorno As New ADODB.Recordset
 
ConsultaTransferencia.cnConnection.CursorLocation = adUseClient
ConsultaTransferencia.cnConnection.BeginTrans
 

Set rst_tmp_detalhes_retorno = XML_Para_Recordset(LerArquivo(cCaminho & "\RETORNO_DETALHE" & nCodigoTransf & ".DIN"))


If Not AtualizaSituacaoTransferencia(nCodigoTransf, 3, rst_tmp_detalhes_retorno!usuariorecebedor, rst_tmp_detalhes_retorno!datarecebimento, rst_tmp_detalhes_retorno!horarecebimento) Then Exit Function


ConsultaTransferencia.cnConnection.Execute ("update itensmovtrans set itensconfirmados=quantidade where codigo=" & nCodigoTransf)


If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
   ConsultaTransferencia.cnConnection.RollbackTrans
   Exit Function
Else
   ConsultaTransferencia.cnConnection.CommitTrans
End If



ConfirmarTransferenciaRecebidaTotalmente = True

Exit Function

dkjsdkjdkdsjk:
MsgBox Err.Description
End Function
Function CodigoDaFilialOrigem(nCodigoTrans As Double) As Integer
On Error GoTo skdjsk
Dim rstTMp As New ADODB.Recordset

Set rstTMp = ConsultaTransferencia.cnConnection.Execute("select LocalEstoqueDestino from dadostransf where codigo=" & nCodigoTrans)
With rstTMp
    If .AbsolutePosition > 0 Then
        CodigoDaFilialOrigem = .Fields("LocalEstoqueDestino").Value
    End If
End With




Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function DevolveItensRecebidosParcialmente(nCodigoTransf As Double, nLojaAtual As Integer, cCaminho As String) As Boolean
On Error GoTo skdjskdjs


Dim rst_tmp_itens_recebidos_parcialmente As New ADODB.Recordset
Dim nNumeroMovimentacao  As Long
Dim nNumeroMovimentacaoSaidaConfirmacao As Double
Dim nQuantTrans As Integer
Dim nQuantRecebida As Integer
Dim nQtADevolver As Integer
Dim nEstoqueAtual As Integer
Dim nFilialOrigem As Integer
nFilialOrigem = CodigoDaFilialOrigem(nCodigoTransf)
'movimentacao de entrada por quantidade transferencia a maior
nNumeroMovimentacao = ReceberEstoqueMatriz.CriaDetalheMovimentacao(ConsultaTransferencia.cnConnection, 3, nCodigoTransf, nLojaAtual, nFilialOrigem)
'movimentacao de saida por quantidade transferencia a menor
nNumeroMovimentacaoSaidaConfirmacao = ReceberEstoqueMatriz.CriaDetalheMovimentacao(ConsultaTransferencia.cnConnection, 15, nCodigoTransf, nLojaAtual, nFilialOrigem)


Set rst_tmp_itens_recebidos_parcialmente = XML_Para_Recordset(LerArquivo(cCaminho & "\RETORNO" & nCodigoTransf & ".DIN"))


With rst_tmp_itens_recebidos_parcialmente
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  
                  nQuantTrans = IIf(IsNull(!QtTransferida), 0, !QtTransferida)
                  nQuantRecebida = IIf(IsNull(!QtRecebida), 0, !QtRecebida)
               
                  nQtADevolver = nQuantTrans - nQuantRecebida
                                     
                  ConsultaTransferencia.cnConnection.Execute "update itensmovtrans set itensconfirmados=" & !QtRecebida & " where codigo=" & nCodigoTransf & " and codprod=" & !chaveunicaprod
                  If nQtADevolver <> 0 Then
                     nEstoqueAtual = ConsultaTransferencia.cnConnection.Execute("select isnull(estoque,0) estoque from estoquefilial where codigoproduto=" & !chaveunicaprod & " and codigofilial=" & nFilialOrigem & " and codigoloja=" & nLojaAtual).Fields("estoque").Value
                     
                     If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then Exit Function
                     
                     If Not GeraMovimentacaoDosItensNoEstoque(IIf(nQtADevolver > 0, nNumeroMovimentacao, nNumeroMovimentacaoSaidaConfirmacao), !chaveunicaprod, nQtADevolver, nEstoqueAtual + nQtADevolver, nLojaAtual, nFilialOrigem) Then
                        Exit Function
                     End If
                     
                  End If
                     
                  .MoveNext
        Wend
     End If
End With

DevolveItensRecebidosParcialmente = True

Exit Function
skdjskdjs:
MsgBox Err.Description

End Function
Function ConfirmarTransferenciaRecebidaParcialmente(nCodigoTransf As Double, nLojaAtual As Integer, cCaminho As String) As Boolean

On Error GoTo dkjsdkjdkdsjk

Dim rst_tmp_detalhes_retorno  As New ADODB.Recordset

ConsultaTransferencia.cnConnection.CursorLocation = adUseClient
ConsultaTransferencia.cnConnection.BeginTrans
 
Set rst_tmp_detalhes_retorno = XML_Para_Recordset(LerArquivo(cCaminho & "\" & "RETORNO_DETALHE" & nCodigoTransf & ".DIN"))

If Not AtualizaSituacaoTransferencia(nCodigoTransf, 4, rst_tmp_detalhes_retorno!usuariorecebedor, rst_tmp_detalhes_retorno!datarecebimento, rst_tmp_detalhes_retorno!horarecebimento) Then Exit Function


If Not DevolveItensRecebidosParcialmente(nCodigoTransf, nLojaAtual, cCaminho) Then
   ConsultaTransferencia.cnConnection.RollbackTrans
   Exit Function
End If

If ConsultaTransferencia.cnConnection.Errors.Count > 0 Then
   ConsultaTransferencia.cnConnection.RollbackTrans
   Exit Function
Else
   ConsultaTransferencia.cnConnection.CommitTrans
End If


ConfirmarTransferenciaRecebidaParcialmente = True

Exit Function

dkjsdkjdkdsjk:
MsgBox Err.Description
End Function


Function ConfirmarTransferencia(nCodigoTransf As Double, cSituacao As String, nLojaAtual As Integer, cCaminho As String) As Boolean
On Error GoTo jskdjskj



If cSituacao Like "*NÃO RECEBIDA*" Then
  If Not CancelarTransferenciaNaoRecebida(nCodigoTransf, nLojaAtual) Then Exit Function
ElseIf cSituacao Like "*REC.TOTAL*" Then
       If Not ConfirmarTransferenciaRecebidaTotalmente(nCodigoTransf, nLojaAtual, cCaminho) Then Exit Function
ElseIf cSituacao Like "*REC.PARCIAL*" Then
       If Not ConfirmarTransferenciaRecebidaParcialmente(nCodigoTransf, nLojaAtual, cCaminho) Then Exit Function
End If



ConfirmarTransferencia = True


Exit Function
jskdjskj:
MsgBox Err.Description
End Function

