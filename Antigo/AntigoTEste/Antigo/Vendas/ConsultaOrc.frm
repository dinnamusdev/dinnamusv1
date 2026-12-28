VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaOrc 
   BackColor       =   &H00000000&
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   10185
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "ConsultaOrc.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   Moveable        =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   10185
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton Command2 
      Caption         =   "&Selecionar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6720
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4340
      Width           =   1575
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
      Height          =   405
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4340
      Width           =   1575
   End
   Begin VB.CommandButton btConsultar 
      Caption         =   "&Consultar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4920
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4340
      Width           =   1575
   End
   Begin VB.TextBox opcao 
      Height          =   285
      Left            =   120
      TabIndex        =   8
      Text            =   "O"
      Top             =   120
      Visible         =   0   'False
      Width           =   435
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaOrc.frx":1CFA
      Height          =   3090
      Left            =   135
      TabIndex        =   2
      Top             =   420
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   5450
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
      ForeColor       =   0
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "cliente"
         Caption         =   "Clientes"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "hh:mm:ss"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "data"
         Caption         =   "Data"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "vendedor"
         Caption         =   "Vendedor"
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
         DataField       =   "totalbruto"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "codigo"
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
      BeginProperty Column05 
         DataField       =   "loja"
         Caption         =   "Loja"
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
         BeginProperty Column00 
            ColumnWidth     =   3270,047
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2234,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1275,024
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   494,929
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Vendas 
      Height          =   330
      Left            =   7215
      Top             =   2220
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
      Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select  codigo, codigocotacao, valor, data, codvendedor, vendedor,cliente from dadosorc where codigo=null"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Digite o Nome do Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   620
      Left            =   135
      TabIndex        =   0
      Top             =   3510
      Width           =   4410
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   105
         TabIndex        =   1
         Top             =   220
         Width           =   4170
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      Caption         =   "Periodo de Consulta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   620
      Left            =   135
      TabIndex        =   3
      Top             =   4125
      Width           =   4410
      Begin MSMask.MaskEdBox Datai 
         Height          =   330
         Left            =   645
         TabIndex        =   5
         Top             =   220
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox Dataf 
         Height          =   330
         Left            =   2640
         TabIndex        =   7
         Top             =   220
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "À"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2400
         TabIndex        =   6
         Top             =   288
         Width           =   135
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "De"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   165
         TabIndex        =   4
         Top             =   288
         Width           =   255
      End
   End
   Begin VB.Label TITULO 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   360
      Left            =   135
      TabIndex        =   9
      Top             =   60
      Width           =   9945
   End
End
Attribute VB_Name = "ConsultaOrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Activate()
On Error GoTo SDKJDFKJ
    vInicioCompra = False
    If opcao.Text <> "U" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" Then
        Text1.SetFocus
        TITULO.Caption = IIf(opcao = "O", "CONSULTA DE ORÇAMENTO CONFIRMADOS", "CONSULTA DE COTAÇÕES PENDENTES")
        cCriterioAdicional = ""
        If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
           cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.Txtfields(3) & "'"
        End If
    
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE VENDAS EFETIVADAS"
        cCriterioAdicional = ""
        Vendas.RecordSource = "SELECT  codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "CK", "S", "N") & "'  and  data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "P" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE PEDIDOS LANÇADOS NO DIA " & Format(Date, "dd/mm/yyyy")
        cCriterioAdicional = ""
        DataGrid1.Columns(1).Caption = "Data Prev."
        DataGrid1.Columns(1).DataField = "dataprevdevol"
        Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='N' and  data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        DataGrid1.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "PR" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE COMPRAS"
        cCriterioAdicional = ""
        Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='S' and  data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    Else
        TITULO.Caption = "CONSULTA DE ORÇAMENTOS PARA UNIFICAÇÃO"
        With unificacao.notaunificadas
            unificacao.notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(unificacao.docgerado)
            unificacao.notaunificadas.Refresh
            cCriterioAdicional = ""
            If .Recordset.RecordCount > 0 Then
                .Recordset.MoveFirst
                While Not .Recordset.EOF
                    cCriterioAdicional = cCriterioAdicional & " and codigo <> " & .Recordset!nota
                    .Recordset.MoveNext
                Wend
                .Recordset.MoveFirst
            End If
        End With
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(Date, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            Datai.SetFocus
            Exit Sub
        End If
    End If
    DataGrid1.SetFocus
Exit Sub
SDKJDFKJ:
MsgBox Err.Description
Resume Next
End Sub
Private Sub btConsultar_Click()
On Error GoTo sjkdfkjsd

If IsDate(Datai) And IsDate(Dataf) Then
    If opcao.Text <> "U" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" Then
        cCriterioAdicional = ""
        If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
           cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.Txtfields(3) & "'"
        End If
        Vendas.RecordSource = "SELECT  codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO='S'  and  data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           Datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "P" Then
        cCriterioAdicional = ""
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cCriterioAdicional & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
            
        Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        
        If Vendas.Recordset.RecordCount = 0 Then
            Datai.SetFocus
            Exit Sub
        End If
    ElseIf opcao.Text = "PR" Then
        cCriterioAdicional = ""
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cCriterioAdicional & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
            
        Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='S' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        
        If Vendas.Recordset.RecordCount = 0 Then
            Datai.SetFocus
            Exit Sub
        End If
    Else
        cCriterioAdicional = ""
        With unificacao.notaunificadas
            unificacao.notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(unificacao.docgerado)
            unificacao.notaunificadas.Refresh
            cCriterioAdicional = ""
            If .Recordset.RecordCount > 0 Then
                .Recordset.MoveFirst
                While Not .Recordset.EOF
                    cCriterioAdicional = cCriterioAdicional & " and codigo <> " & .Recordset!nota
                    .Recordset.MoveNext
                Wend
                .Recordset.MoveFirst
            End If
        End With
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cCriterioAdicional & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            Datai.SetFocus
            Exit Sub
        End If
    End If
    DataGrid1.SetFocus
Else
   MsgBox "Informe datas válidas", vbInformation, "Datas Incorretas"
   Datai.SetFocus
End If

Exit Sub
sjkdfkjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
            Unload Me
End Sub

Private Sub Command2_Click()
On Error GoTo SDKJDFKJ
   If opcao.Text <> "U" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" Then
            Orcamento.codorc = Vendas.Recordset!Codigo
            Orcamento.NAOSAI = "sim"
            Orcamento.naofaz = "S"
            Unload Me
   ElseIf opcao.Text = "CK" Then
            CheckOut.codorc = Vendas.Recordset!Codigo
            Unload Me
   ElseIf opcao.Text = "EX" Then
            CotCanceladas.txCodVenda = Vendas.Recordset!Codigo
            Unload Me
   ElseIf opcao.Text = "P" Then
            PedidoRegistrar.Cotacao.Text = ""
            PedidoRegistrar.Cotacao.Text = CStr(Vendas.Recordset!Codigo)
            PedidoRegistrar.Cotacao.Refresh
            Unload Me
   ElseIf opcao.Text = "PR" Then
            PedidoRegistrar.vCodPed = ""
            PedidoRegistrar.vCodPed = CStr(Vendas.Recordset!Codigo)
            Unload Me
   Else
            unificacao.Cotacao = ""
            unificacao.Cotacao = CStr(Vendas.Recordset!Codigo)
            unificacao.Cotacao.Refresh
            Unload Me
   End If
Exit Sub
SDKJDFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_DblClick()
Command1_Click
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Command2_Click
            End If
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then
    Command2_Click
 End If
 If KeyCode = 27 Then
     Unload Me
 End If
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
 End If
End Sub

Private Sub dataf_GotFocus()
Dataf.SelStart = 0
Dataf.SelLength = Len(Dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   btConsultar.SetFocus
End If
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Command2.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
Datai.SelStart = 0
Datai.SelLength = Len(Datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Dataf.SetFocus
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               Unload Me
            ElseIf KeyAscii = 13 Then
               Datai.SetFocus
            End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo kjskdjsk

    If opcao.Text <> "U" And opcao.Text <> "P" And opcao.Text <> "PR" Then
        cCriterioAdicional = ""
        If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
           cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.Txtfields(3) & "'"
        End If
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
    ElseIf opcao.Text = "P" Then
        cCriterioAdicional = ""
        If IsDate(Trim(Datai)) = True And IsDate(Trim(Dataf)) = True Then
            Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               Datai.SetFocus
               Exit Sub
            End If
        Else
            Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='N' and  data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               Datai.SetFocus
               Exit Sub
            End If
        End If
    ElseIf opcao.Text = "PR" Then
        cCriterioAdicional = ""
        If IsDate(Trim(Datai)) = True And IsDate(Trim(Dataf)) = True Then
            Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='S' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               Datai.SetFocus
               Exit Sub
            End If
        Else
            Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='S' and  data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               Datai.SetFocus
               Exit Sub
            End If
        End If
    
    Else
        With unificacao.notaunificadas
            unificacao.notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(unificacao.docgerado)
            unificacao.notaunificadas.Refresh
            cCriterioAdicional = ""
            If .Recordset.RecordCount > 0 Then
                .Recordset.MoveFirst
                While Not .Recordset.EOF
                    cCriterioAdicional = cCriterioAdicional & " and codigo <> " & .Recordset!nota
                    .Recordset.MoveNext
                Wend
                .Recordset.MoveFirst
            End If
        End With
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            If IsDate(Trim(Datai)) = True And IsDate(Trim(Dataf)) = True Then
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
                Vendas.Refresh
            Else
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
                Vendas.Refresh
            End If
        Else
            If IsDate(Trim(Datai)) = True And IsDate(Trim(Dataf)) = True Then
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'" & cCriterioAdicional
                Vendas.Refresh
            Else
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(Date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'" & cCriterioAdicional
                Vendas.Refresh
            End If
        End If
    End If

Exit Sub
kjskdjsk:
MsgBox Err.Description
Resume Next
End Sub
