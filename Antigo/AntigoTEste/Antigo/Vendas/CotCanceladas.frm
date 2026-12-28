VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form CotCanceladas 
   BackColor       =   &H00D1E0E2&
   Caption         =   "Cotações Canceladas"
   ClientHeight    =   4785
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6480
   Icon            =   "CotCanceladas.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   ScaleHeight     =   4785
   ScaleWidth      =   6480
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btextornarConta 
      Caption         =   "&Extornar"
      Height          =   345
      Left            =   3720
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton btBuscar 
      Caption         =   "&Buscar"
      Height          =   345
      Left            =   5040
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox txNome 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   240
      TabIndex        =   3
      Top             =   2280
      Width           =   3375
   End
   Begin VB.CommandButton btExtornarVeda 
      Caption         =   "&Extornar"
      Height          =   345
      Left            =   3720
      TabIndex        =   4
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btConsultar 
      Caption         =   "&Consultar"
      Height          =   345
      Left            =   5040
      TabIndex        =   5
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txCodVenda 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   3135
   End
   Begin VB.OptionButton apoEscolha 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Extorno de pagamento de conta de Cliente."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   1550
      Width           =   4575
   End
   Begin VB.OptionButton apoEscolha 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Estorno de Vendas Efetivadas."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3255
   End
   Begin MSAdodcLib.Adodc adoAReceber 
      Height          =   330
      Left            =   5880
      Top             =   4560
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"CotCanceladas.frx":1E5A
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "CotCanceladas.frx":1F08
      Height          =   1815
      Left            =   240
      TabIndex        =   8
      Top             =   2760
      Width           =   5985
      _ExtentX        =   10557
      _ExtentY        =   3201
      _Version        =   393216
      BackColor       =   14810879
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "PAGAMENTOS QUITADOS DO CLIENTE "
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "digito"
         Caption         =   "Parc"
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
         DataField       =   "titulo"
         Caption         =   "Doc"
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
         DataField       =   "nome"
         Caption         =   "Nome"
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
         DataField       =   "emissao"
         Caption         =   "Emissão"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   450,142
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   2025,071
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1019,906
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Digite o Nome do cliente ou o Número do Documento."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   120
      TabIndex        =   10
      Top             =   1920
      Width           =   6255
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Digite o código da venda ou clique em CONSULTAR."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   9
      Top             =   480
      Width           =   6255
   End
End
Attribute VB_Name = "CotCanceladas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Activate()
On Error GoTo sdjsajhsjh
    apoEscolha(0).SetFocus
    
    nRet = VerificaAcesso("extornar")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Exit Sub
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btBuscar_Click()
On Error GoTo sdjsajhsjh

    With adoAReceber.Recordset
        adoAReceber.RecordSource = "select *, Detalhe = CASE WHEN situacao = 'Q' THEN 'Quitado' WHEN situacao = 'A' THEN 'Amortizado' WHEN situacao = 'N' THEN 'Pendente' END " & _
                                    "from areceber where nome LIKE '" & txNome.Text & "%' AND situacao='Q'"
        adoAReceber.Refresh
    End With

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btConsultar_Click()
On Error GoTo sdjsajhsjh
    
    txCodVenda.Text = ""
    ConsultaOrc.opcao.Text = "EX"
    ConsultaOrc.Show 1
    If Len(Trim(txCodVenda.Text)) > 0 Then
        btExtornarVeda.SetFocus
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub


Private Sub apoEscolha_Click(Index As Integer)
On Error GoTo sdjsajhsjh

    If apoEscolha(0).Value = True Then
        txCodVenda.Enabled = True
        btExtornarVeda.Enabled = True
        btConsultar.Enabled = True
        txCodVenda.BackColor = &H80000005
        txNome.Enabled = False
        btextornarConta.Enabled = False
        btBuscar.Enabled = False
        DBGRID1.Enabled = False
        txNome.BackColor = &HE7F2F5
    ElseIf apoEscolha(1).Value = True Then
        txCodVenda.Enabled = False
        btExtornarVeda.Enabled = False
        btConsultar.Enabled = False
        txCodVenda.BackColor = &HE7F2F5
        txNome.Enabled = True
        btextornarConta.Enabled = True
        btBuscar.Enabled = True
        DBGRID1.Enabled = True
        txNome.BackColor = &H80000005
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
End Sub

Private Sub apoEscolha_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo sdjsajhsjh

    If apoEscolha(0).Value = True Then
        txCodVenda.Enabled = True
        btExtornarVeda.Enabled = True
        btConsultar.Enabled = True
        txCodVenda.BackColor = &H80000005
        txNome.Enabled = False
        btextornarConta.Enabled = False
        btBuscar.Enabled = False
        DBGRID1.Enabled = False
        txNome.BackColor = &HE7F2F5
    ElseIf apoEscolha(1).Value = True Then
        txCodVenda.Enabled = False
        btExtornarVeda.Enabled = False
        btConsultar.Enabled = False
        txCodVenda.BackColor = &HE7F2F5
        txNome.Enabled = True
        btextornarConta.Enabled = True
        btBuscar.Enabled = True
        DBGRID1.Enabled = True
        txNome.BackColor = &H80000005
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
End Sub

Private Sub btextornarConta_Click()
On Error GoTo Erro

    If adoAReceber.Recordset.RecordCount > 0 And adoAReceber.Recordset.AbsolutePosition > 0 Then
        If EstornoPgamento(adoAReceber.Recordset!Codigo) = False Then
            txNome.SetFocus
            txNome.SelLength = Len(txNome)
            txNome.SelStart = 0
        Else
            txNome.Text = ""
            adoAReceber.Refresh
            DBGRID1.Refresh
            txNome.SetFocus
        End If
    End If
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btExtornarVeda_Click()
On Error GoTo Erro

    If EstornoVenda(txCodVenda.Text) = False Then
        txCodVenda.SetFocus
        txCodVenda.SelLength = Len(txCodVenda)
        txCodVenda.SelStart = 0
    Else
        txCodVenda.Text = ""
        txCodVenda.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodVenda_KeyPress(KeyAscii As Integer)
On Error GoTo sdjsajhsjh

    If KeyAscii = 13 Then
        btExtornarVeda_Click
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
End Sub

Private Sub txNome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdjsajhsjh

    If KeyCode = 13 Then
        btBuscar_Click
    ElseIf KeyCode = vbKeyDown Or KeyCode = vbKeyUp Then
        DBGRID1.SetFocus
        If KeyCode = vbKeyUp Then
            SendKeys "{up}"
        Else
            SendKeys "{down}"
        End If
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
End Sub


Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo sdjsajhsjh

    If KeyAscii = 13 Then
        btextornarConta_Click
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdjsajhsjh
    
    If adoAReceber.Recordset.RecordCount > 0 And adoAReceber.Recordset.AbsolutePosition > 0 Then
        DBGRID1.Caption = "PAGAMENTOS QUITADOS DO CLIENTE " & Trim(IIf(IsNull(adoAReceber.Recordset!nome), "", adoAReceber.Recordset!nome)) & "."
    Else
        DBGRID1.Caption = "PAGAMENTOS QUITADOS."
    End If

Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Function EstornoVenda(Venda As String) As Boolean
Dim cnn As New ADODB.Connection

On Error GoTo eorirk

Dim cmd As New ADODB.Command
Dim rs As New ADODB.Recordset
Dim rsOrc As New ADODB.Recordset
Dim rsItens As New ADODB.Recordset
Dim rsDev As New ADODB.Recordset

    If Len(Trim(Venda)) > 0 Then
        cnn.ConnectionString = adoAReceber.ConnectionString
        cnn.Open
        cnn.BeginTrans
        cmd.ActiveConnection = cnn
        
        If rsOrc.State = 1 Then rsOrc.Close
        rsOrc.CursorLocation = adUseClient
        
        If rsItens.State = 1 Then rsItens.Close
        rsItens.CursorLocation = adUseClient
        
        If rsDev.State = 1 Then rsDev.Close
        rsDev.CursorLocation = adUseClient
        
        If rs.State = 1 Then rs.Close
        rs.CursorLocation = adUseClient
        
        cmd.CommandText = "SELECT * FROM dadosorc WHERE codigo=" & Venda & " and loja=" & Form1.vCodigoLoja
        rsOrc.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        
        If rsOrc.RecordCount <= 0 Then
            MsgBox "Venda não encontrada.", vbInformation, "Automação DinnamuS"
            EstornoVenda = False
            If rsOrc.State = 1 Then rsOrc.Close
            cnn.RollbackTrans
            cnn.Close
            Exit Function
        End If
        
        cRet = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
        If MsgBox("Confirma a estorno do Documento Nº " & Venda & " ?", vbYesNo, "Estorno") = vbNo Then
            EstornoVenda = False
            If rsOrc.State = 1 Then rsOrc.Close
            If rsItens.State = 1 Then rsItens.Close
            If rsDev.State = 1 Then rsDev.Close
            cnn.RollbackTrans
            cnn.Close
            Exit Function
        End If
        
        cmd.CommandText = "SELECT * FROM itensorc WHERE codigo=" & Venda & " and loja=" & Form1.vCodigoLoja
        rsItens.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rsItens.RecordCount > 0 Then
            While BaixaEstoque(cnn.ConnectionString, rsItens, rsOrc!Codigo, 11, "Entrada por Estorno", "E", Form1.vCodigoLoja) = False
                If MsgBox("O EXTORNO NÃO NÃO FOI CONCLUIDO." & vbCrLf & "Você deseja tentarnovamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    EstornoVenda = False
                    If rsOrc.State = 1 Then rsOrc.Close
                    If rsItens.State = 1 Then rsItens.Close
                    cnn.RollbackTrans
                    cnn.Close
                    Exit Function
                End If
            Wend
        End If
            
        cmd.CommandText = "SELECT * FROM itensdevolvidos WHERE codigo=" & Venda & " and loja=" & Form1.vCodigoLoja
        rsDev.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rsDev.RecordCount > 0 Then
            While BaixaEstoque(cnn.ConnectionString, rsDev, rsOrc!Codigo, 14, "Estorno de Troca", "S", Form1.vCodigoLoja) = False
                If MsgBox("O EXTORNO NÃO NÃO FOI CONCLUIDO." & vbCrLf & "Você deseja tentarnovamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    EstornoVenda = False
                    If rsOrc.State = 1 Then rsOrc.Close
                    If rsItens.State = 1 Then rsItens.Close
                    If rsDev.State = 1 Then rsDev.Close
                    cnn.RollbackTrans
                    cnn.Close
                    Exit Function
                End If
            Wend
        End If
        
        cmd.CommandText = "SELECT codigo, codigocotacao FROM dadosorc WHERE codigocotacao=" & rsOrc!Codigo & " and loja=" & Form1.vCodigoLoja
        rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rs.RecordCount > 0 Then
            cmd.CommandText = "DELETE FROM CAIXA WHERE codigoorc = '" & rs!Codigo & "' AND loja=" & Form1.vCodigoLoja
            cmd.Execute
        
            cmd.CommandText = "DELETE FROM cheques WHERE numero = '" & rs!Codigo & "' AND loja=" & Form1.vCodigoLoja
            cmd.Execute
        
            cmd.CommandText = "DELETE FROM vendascartao WHERE doc = '" & rs!Codigo & "' AND loja=" & Form1.vCodigoLoja
            cmd.Execute
            
            cmd.CommandText = "DELETE FROM dadosorc WHERE codigo = '" & rs!Codigo & "' AND loja=" & Form1.vCodigoLoja
            cmd.Execute
        End If
        rs.Close
        
        cmd.CommandText = "DELETE FROM Areceber WHERE titulo = '" & rsOrc!Codigo & "' AND loja=" & Form1.vCodigoLoja
        cmd.Execute
        
        cmd.CommandText = "DELETE FROM CAIXA WHERE codigoorc = '" & rsOrc!Codigo & "' AND loja=" & Form1.vCodigoLoja
        cmd.Execute
    
        cmd.CommandText = "DELETE FROM cheques WHERE numero = '" & rsOrc!Codigo & "' AND loja=" & Form1.vCodigoLoja
        cmd.Execute
    
        cmd.CommandText = "DELETE FROM vendascartao WHERE doc = '" & rsOrc!Codigo & "' AND loja=" & Form1.vCodigoLoja
        cmd.Execute
        
        cmd.CommandText = "SELECT * FROM CANCELAMENTO WHERE (CODIGO IS NULL)"
        rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        With rs
            .AddNew
            !codigocotacao = rsOrc!Codigo
            !vendedor = rsOrc!vendedor
            !usuario = Form1.vNomeUsuario
            !motivo = cRet
            !Data = Date
            !Hora = Time
            !valor = rsOrc!valor
            .Update
        End With
        rs.Close
            
        nRet = Auditar("VENDA", "EXTORNOU VENDA Nº " & Venda & " no valor de " & rsOrc!valor & " - DATA " & Date)
    
        cmd.CommandText = "DELETE FROM dadosorc WHERE codigo = '" & rsOrc!Codigo & "' AND loja=" & Form1.vCodigoLoja
        cmd.Execute
        
        rsOrc.Close
    
        cnn.CommitTrans
        
        cnn.Close
    
    End If
   
    EstornoVenda = True
   
Exit Function
eorirk:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
EstornoVenda = False
If rsOrc.State = 1 Then rsOrc.Close
If rsItens.State = 1 Then rsItens.Close
If rsDev.State = 1 Then rsDev.Close
If cnn.State = 1 Then
    cnn.RollbackTrans
    cnn.Close
End If
End Function


Private Function EstornoPgamento(TITULO As String) As Boolean
Dim cnn As New ADODB.Connection

On Error GoTo eorirk

Dim cmd As New ADODB.Command
Dim rs As New ADODB.Recordset
Dim rsAreceber As New ADODB.Recordset
Dim rsBaixaRec As New ADODB.Recordset

    If Len(Trim(TITULO)) > 0 Then
        cnn.ConnectionString = adoAReceber.ConnectionString
        cnn.Open
        cnn.BeginTrans
        cmd.ActiveConnection = cnn
        
        If rsAreceber.State = 1 Then rsAreceber.Close
        rsAreceber.CursorLocation = adUseClient
        
        If rsBaixaRec.State = 1 Then rsBaixaRec.Close
        rsBaixaRec.CursorLocation = adUseClient
        
        If rs.State = 1 Then rs.Close
        rs.CursorLocation = adUseClient
        
        cmd.CommandText = "SELECT * FROM Areceber WHERE codigo=" & TITULO & " and loja=" & Form1.vCodigoLoja
        rsAreceber.Open cmd, , adOpenStatic, adLockOptimistic
         
        If rsAreceber.RecordCount <= 0 Then
            MsgBox "Pagamento não encontrado.", vbInformation, "Automação DinnamuS"
            EstornoPgamento = False
            If rsAreceber.State = 1 Then rsAreceber.Close
            cnn.RollbackTrans
            cnn.Close
            Exit Function
        End If
        
        cmd.CommandText = "SELECT * FROM BaixaRec WHERE Codigo=" & rsAreceber!Codigo
        rsBaixaRec.Open cmd, , adOpenStatic, adLockOptimistic
        
        If rsBaixaRec.RecordCount > 0 Then
            
            If MsgBox("Confirma a estorno do pagamento da " & rsAreceber!digito & " parcela do documento " & TITULO & " ?", vbYesNo, "Estorno") = vbNo Then
                EstornoPgamento = False
                If rsAreceber.State = 1 Then rsAreceber.Close
                cnn.RollbackTrans
                cnn.Close
                Exit Function
            End If
            
            cmd.CommandText = "SELECT codigo, codigocotacao FROM dadosorc WHERE codigocotacao=" & rsAreceber!TITULO & " and loja=" & Form1.vCodigoLoja
            rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
            If rs.RecordCount > 0 Then
                cmd.CommandText = "DELETE FROM CAIXA WHERE codigoorc = '" & rsAreceber!TITULO & "' AND loja=" & Form1.vCodigoLoja
                cmd.Execute
            
                cmd.CommandText = "DELETE FROM cheques WHERE numero = '" & rsAreceber!TITULO & "' AND loja=" & Form1.vCodigoLoja
                cmd.Execute
            
                cmd.CommandText = "DELETE FROM vendascartao WHERE doc = '" & rsAreceber!TITULO & "' AND loja=" & Form1.vCodigoLoja
                cmd.Execute
                
                cmd.CommandText = "DELETE FROM dadosorc WHERE codigo = '" & rs!Codigo & "' AND loja=" & Form1.vCodigoLoja
                cmd.Execute
            End If
            rs.Close
            
            nRet = Auditar("VENDA", "EXTORNOU O PAGAMENTO DE CLIENTE DE Nº " & TITULO & " no valor de " & rsBaixaRec!valorpago & " - DATA " & Date)
        
            DataRestoPG.Show 1
            While Len(Trim(DataRestoPG.datarp)) <= 0 Or IsDate(DataRestoPG.datarp) = False
                MsgBox "Data inválida.", vbInformation, "DinnamuS"
                DataRestoPG.Show 1
            Wend
            rsAreceber!Situacao = "A"
            rsAreceber!valorrestante = rsAreceber!valorrestante + rsBaixaRec!valorpago
            rsAreceber!dataresto = DataRestoPG.datarp
            rsAreceber.Update
            Unload DataRestoPG
        
        End If
        
        cmd.CommandText = "DELETE FROM BaixaRec WHERE Codigo=" & rsAreceber!Codigo
        cmd.Execute
        
        rsBaixaRec.Close
        
        rsAreceber.Close
    
        cnn.CommitTrans
        
        cnn.Close
    
    End If
   
    EstornoPgamento = True
   
Exit Function
eorirk:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
EstornoPgamento = False
Resume Next
If rsOrc.State = 1 Then rsOrc.Close
If rsItens.State = 1 Then rsItens.Close
If rsDev.State = 1 Then rsDev.Close
If cnn.State = 1 Then
    cnn.RollbackTrans
    cnn.Close
End If
End Function
