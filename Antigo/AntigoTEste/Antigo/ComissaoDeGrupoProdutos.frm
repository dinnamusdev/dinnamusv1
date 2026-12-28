VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form ComissaoDeGrupoProdutos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Comissão de Podutos por Grupo"
   ClientHeight    =   6270
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6930
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   6930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Descontos Limitados por Usuario"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3090
      Left            =   15
      TabIndex        =   1
      Top             =   3120
      Width           =   6795
      Begin VB.CommandButton Command1 
         Caption         =   "Incluir Usuário"
         Height          =   330
         Left            =   5190
         TabIndex        =   3
         Top             =   2205
         Width           =   1410
      End
      Begin VB.Frame Frame2 
         Height          =   75
         Left            =   15
         TabIndex        =   2
         Top             =   2565
         Width           =   6750
      End
      Begin MSDataListLib.DataCombo dcUsuarios 
         Height          =   315
         Left            =   1335
         TabIndex        =   4
         Top             =   2220
         Width           =   3825
         _ExtentX        =   6747
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dbgGrupoDesconto 
         Height          =   1860
         Left            =   195
         TabIndex        =   5
         Top             =   255
         Width           =   6420
         _ExtentX        =   11324
         _ExtentY        =   3281
         _Version        =   393216
         AllowUpdate     =   0   'False
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "nome"
            Caption         =   "Usuario"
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
            DataField       =   "desconto"
            Caption         =   "% Desconto Maximo"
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
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   4020,095
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1725,165
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Usuario"
         Height          =   315
         Left            =   210
         TabIndex        =   8
         Top             =   2220
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "[ Enter ] Altera Desconto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   4395
         TabIndex        =   7
         Top             =   2730
         Width           =   2205
      End
      Begin VB.Label Label3 
         Caption         =   "[ DEL ] Deleta Desconto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   240
         TabIndex        =   6
         Top             =   2715
         Width           =   2205
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ComissaoDeGrupoProdutos.frx":0000
      Height          =   3030
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   6675
      _ExtentX        =   11774
      _ExtentY        =   5345
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Codigo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Descricao"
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
      BeginProperty Column02 
         DataField       =   "comissao"
         Caption         =   "% Comissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   3660,095
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   1425,26
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc AdoGrupos 
      Height          =   330
      Left            =   375
      Top             =   2295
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grupo"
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
   Begin VB.TextBox txtIdGrupo 
      DataField       =   "chaveunica"
      DataSource      =   "AdoGrupos"
      Height          =   300
      Left            =   2790
      TabIndex        =   9
      Top             =   3765
      Visible         =   0   'False
      Width           =   795
   End
End
Attribute VB_Name = "ComissaoDeGrupoProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error Resume Next
Dim nRet As Integer

If Not IsNumeric(dcUsuarios.BoundText) Then
   MsgBox UCase("Informe um usuario para efetuar a inclusão do desconto maximo"), vbInformation
End If

nRet = MsgBox(UCase("Deseja incluir o Usuario [ " & dcUsuarios & " ] em todos os Grupos ?"), vbYesNoCancel + vbInformation, "Inclusão Desconto Maximo")
If nRet <> vbCancel Then
   Dim cPercentual As String
   cPercentual = InputBox("Digite o percentual", "Desconto Maximo")
   If IsNumeric(cPercentual) Then
      If IncluirUsuario(IIf(nRet = vbYes, True, False), dcUsuarios.BoundText, Form1.lojaAtual.ConnectionString, Form1.lojaAtual.Recordset!Codigo, AdoGrupos.Recordset!chaveunica, CCur(cPercentual)) Then
         Set dbgGrupoDesconto.DataSource = AtualizaGridComissao(txtIdGrupo, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString)
         dbgGrupoDesconto.Refresh
         MsgBox "Desconto maximo do usuario Incluido com sucesso !!!!", vbInformation
      Else
         MsgBox "Não foi possivel incluir o desconto maximo do usuario " & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
      End If
   Else
      MsgBox "Informe um valor valido para o desconto maximo !!!", vbInformation
   End If
End If

End Sub

Private Sub Form_Activate()
On Error GoTo dkdsjks
        AdoGrupos.RecordSource = "select * from grupo where loja=" & Form1.lojaAtual.Recordset!Codigo
        AdoGrupos.Refresh
        
        Set dcUsuarios.RowSource = PreecheComboUsuarios(Form1.lojaAtual.ConnectionString)
        dcUsuarios.ListField = "Nome"
        dcUsuarios.BoundColumn = "codigo"

        
Exit Sub
dkdsjks:
MsgBox Err.Description

End Sub


Function AtualizaGridComissao(nCodigoGrupo As Integer, nLoja As Integer, cStringConn As String) As ADODB.Recordset
On Error GoTo fkjdfkjdk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection

cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConn
cStringSQL = "SELECT DescontoGrupoProduto.id, DescontoGrupoProduto.desconto, usuario.nome " & _
             "FROM DescontoGrupoProduto INNER JOIN " & _
             "usuario ON DescontoGrupoProduto.CodigoUsuario = usuario.codigo where codigogrupo=" & nCodigoGrupo
             
             
Set AtualizaGridComissao = cnConexao.Execute(cStringSQL)

 
Exit Function
fkjdfkjdk:
MsgBox Err.Description
End Function

Function PreecheComboUsuarios(cStringConn As String) As ADODB.Recordset
On Error GoTo fkjdfkjdk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection

cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConn
cStringSQL = "SELECT codigo,nome from usuario order by nome"
             
Set PreecheComboUsuarios = cnConexao.Execute(cStringSQL)

 
Exit Function
fkjdfkjdk:
MsgBox Err.Description
End Function


Function IncluirUsuario(bIncluirUsuarioEmTodosOsGrupo As Boolean, nCodigoUsuario As Integer, cStringConn As String, nLoja As Integer, Optional nCodigoGrupo As Integer, Optional nPercentual As Currency) As Boolean
On Error GoTo dfkjdkfjdk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
 
cnConexao.Open cStringConn
cnConexao.BeginTrans

cStringSQL = "insert into DescontoGrupoProduto (codigogrupo,CodigoUsuario,desconto) " & _
"(select chaveunica , " & nCodigoUsuario & " CodigoUsuario, " & _
Replace(CStr(nPercentual), ",", ".") & " desconto from grupo where " & _
IIf(Not bIncluirUsuarioEmTodosOsGrupo, " chaveunica=" & nCodigoGrupo, " 1=1 ") & _
" and not chaveunica in (select chaveunica from grupo inner join DescontoGrupoProduto " & _
" on DescontoGrupoProduto.codigogrupo=grupo.chaveunica " & _
" and DescontoGrupoProduto.codigousuario=" & nCodigoUsuario & ") )"

cnConexao.Execute cStringSQL

If cnConexao.Errors.Count = 0 Then
   cnConexao.CommitTrans
Else
   cnConexao.RollbackTrans
End If
cnConexao.Close

Set cnConexao = Nothing

IncluirUsuario = True

Exit Function
dfkjdkfjdk:
MsgBox Err.Description
End Function

Function RemoveDescontoUsuario(nIdDesconto As Long, cStringConn As String) As Boolean
On Error GoTo skdjskdjsk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
 
cnConexao.Open cStringConn
cnConexao.BeginTrans

cStringSQL = "delete from DescontoGrupoProduto  where id=" & nIdDesconto

cnConexao.Execute cStringSQL

If cnConexao.Errors.Count = 0 Then
   cnConexao.CommitTrans
Else
   cnConexao.RollbackTrans
End If
cnConexao.Close

Set cnConexao = Nothing


RemoveDescontoUsuario = True

Exit Function
skdjskdjsk:
MsgBox Err.Description
End Function
Function AlteraDescontoUsuario(nIdDesconto As Long, nNovoDesconto As Currency, cStringConn As String) As Boolean
On Error GoTo skdjskdjsk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
 
cnConexao.Open cStringConn
cnConexao.BeginTrans

cStringSQL = "update DescontoGrupoProduto  set desconto=" & Replace(CStr(nNovoDesconto), ",", ".") & " where id=" & nIdDesconto

cnConexao.Execute cStringSQL

If cnConexao.Errors.Count = 0 Then
   cnConexao.CommitTrans
Else
   cnConexao.RollbackTrans
End If
cnConexao.Close

Set cnConexao = Nothing


AlteraDescontoUsuario = True

Exit Function
skdjskdjsk:
MsgBox Err.Description
End Function


Private Sub txtIdGrupo_Change()
On Error GoTo dfjdkfjdk

If IsNumeric(txtIdGrupo) Then
   Set dbgGrupoDesconto.DataSource = AtualizaGridComissao(txtIdGrupo, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString)
Else
   Set dbgGrupoDesconto.DataSource = Nothing
   dbgGrupoDesconto.Refresh
End If

Exit Sub
dfjdkfjdk:
MsgBox Err.Description

End Sub

Private Sub dbgGrupoDesconto_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 Then
   Dim rst_Tmp As New ADODB.Recordset
   Set rst_Tmp = dbgGrupoDesconto.DataSource
   If rst_Tmp.RecordCount > 0 And rst_Tmp.AbsolutePosition > 0 Then
      Dim nNovoDesconto As Currency
      nNovoDesconto = InputBox("Digite o novo desconto ", "Alteração Desconto Maximo")
      If IsNumeric(nNovoDesconto) Then
         
         If AlteraDescontoUsuario(rst_Tmp!Id, nNovoDesconto, Form1.lojaAtual.ConnectionString) Then
            
            txtIdGrupo_Change
            
         End If
         
      Else
         MsgBox "Informe uma valor valido !!!", vbInformation
      End If
      txtIdGrupo_Change
   End If
End If
End Sub

Private Sub dbgGrupoDesconto_KeyUp(KeyCode As Integer, Shift As Integer)

On Error Resume Next

If KeyCode = vbKeyDelete Then
  
   Dim rst_Tmp As New ADODB.Recordset
   Set rst_Tmp = dbgGrupoDesconto.DataSource
   If rst_Tmp.RecordCount > 0 And rst_Tmp.AbsolutePosition > 0 Then
      If MsgBox("Confirma a exclusão do desconto maximo do usuario ?", vbInformation + vbYesNo, "Exclusão Grupo Serviço") = vbYes Then
         If RemoveDescontoUsuario(rst_Tmp!Id, Form1.lojaAtual.ConnectionString) Then
            
            txtIdGrupo_Change
             
         End If
      End If
   End If
End If
End Sub

