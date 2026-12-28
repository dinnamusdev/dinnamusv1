VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaOrc 
   BackColor       =   &H00DDEEF2&
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   10605
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "ConsultaOrc.frx":0000
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   10605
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
      Left            =   165
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4185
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
      Left            =   1740
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4185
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
      Left            =   9030
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3690
      Width           =   945
   End
   Begin VB.TextBox opcao 
      Height          =   285
      Left            =   1335
      TabIndex        =   8
      Text            =   "O"
      Top             =   1440
      Visible         =   0   'False
      Width           =   435
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaOrc.frx":1CFA
      Height          =   2955
      Left            =   0
      TabIndex        =   2
      Top             =   555
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   5212
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14544626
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
      ColumnCount     =   7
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
         DataField       =   "valor"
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
         DataField       =   "Sequencial"
         Caption         =   "Sequencial"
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
      BeginProperty Column06 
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
            ColumnWidth     =   2624,882
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2039,811
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1260,284
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1260,284
         EndProperty
         BeginProperty Column06 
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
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
      BackColor       =   &H00DDEEF2&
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
      ForeColor       =   &H00000000&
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
      BackColor       =   &H00DDEEF2&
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
      ForeColor       =   &H00000000&
      Height          =   620
      Left            =   4590
      TabIndex        =   3
      Top             =   3510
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
         ForeColor       =   &H00000000&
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   4
         Top             =   288
         Width           =   255
      End
   End
   Begin VB.Label Label3 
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
      Height          =   165
      Left            =   -15
      TabIndex        =   13
      Top             =   4785
      Width           =   11130
   End
   Begin VB.Label TITULO 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   600
      Left            =   -885
      TabIndex        =   9
      Top             =   0
      Width           =   11520
   End
End
Attribute VB_Name = "ConsultaOrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cNotasUnificadas As String
Private Sub Form_Activate()
On Error GoTo SDKJDFKJ
    vInicioCompra = False
    Dim cStringSQLAdicional As String
    cStringSQLAdicional = ",rtrim(ltrim(cast(dadosorc.codigocotacao as varchar)))+ '-'+ rtrim(ltrim(cast(dadosorc.CodigoOrcamento as varchar))) Sequencial"
    If opcao.Text = "Condicional" Then
         Text1.SetFocus
         TITULO.Caption = "CONSULTA DE ORÇAMENTO EM SITUAÇÃO CONDICIONAL"
         Vendas.RecordSource = "SELECT DISTINCT DADOSORC.codigo, DADOSORC.cliente, DADOSORC.codigocotacao, DADOSORC.valor, DADOSORC.data, DADOSORC.codvendedor, DADOSORC.vendedor, DADOSORC.totalbruto, DADOSORC.Loja " & cStringSQLAdicional & "  FROM DADOSORC" & _
         " WHERE DADOSORC.RECEBIDO='S' and  DADOSORC.loja=" & Form1.lojaAtual.Recordset!Codigo & _
         " AND dadosorc.VendaCondicional=1"
         Vendas.Refresh
         If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
    ElseIf opcao.Text = "Caucao" Then
         Text1.SetFocus
         TITULO.Caption = "CONSULTA DE OPERAÇÕES DE CAUÇÃO"
         Vendas.RecordSource = "SELECT DISTINCT DADOSORC.codigo, DADOSORC.cliente, DADOSORC.codigocotacao, DADOSORC.valor, DADOSORC.data, DADOSORC.codvendedor, DADOSORC.vendedor, DADOSORC.totalbruto, DADOSORC.Loja " & cStringSQLAdicional & " FROM DADOSORC" & _
         " WHERE DADOSORC.RECEBIDO='S' and  DADOSORC.loja=" & Form1.lojaAtual.Recordset!Codigo & _
         " AND dadosorc.CAUCAO=1"
         Vendas.Refresh
         If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
    ElseIf opcao.Text <> "U" And opcao.Text <> "UN" And opcao.Text <> "PP" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" And opcao.Text <> "EN" And opcao.Text <> "ET" Then
        Text1.SetFocus
        TITULO.Caption = IIf(opcao = "O" Or opcao = "NFE", "CONSULTA DE ORÇAMENTO CONFIRMADOS", "CONSULTA DE COTAÇÕES PENDENTES")
        cCriterioAdicional = ""
        If opcao.Text <> "NFE" Then
            If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
               If Len(Trim(Orcamento.txtFields(3))) > 0 Then
                  cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.txtFields(3) & "'"
               End If
            End If
        End If
    
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja " & cStringSQLAdicional & "  FROM DADOSORC WHERE RECEBIDO IN " & IIf(Trim(opcao) = "O" Or Trim(opcao) = "NFE", "('S','O')", "('N')") & "  and  data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE VENDAS EFETIVADAS"
        cCriterioAdicional = ""
        Vendas.RecordSource = "SELECT  codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja, " & cStringSQLAdicional & " FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "CK", "S", "N") & "'  and  data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "EN" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE ENCOMENDAS"
        cCriterioAdicional = ""
        Vendas.RecordSource = "SELECT  distinct DO.codigo, DO.cliente, DO.codigocotacao, DO.valor, DO.data, DO.codvendedor, DO.vendedor, DO.totalbruto, DO.Loja " & Replace(cStringSQLAdicional, "dadosorc", "do") & " FROM DADOSORC do INNER JOIN ITENSORC IO ON IO.CODIGO=DO.CODIGO WHERE not IO.situacaoencomenda is null and do.recebido='S' and DO.loja=" & Form1.lojaAtual.Recordset!Codigo & " and (select isnull(io.codigo,0) from itensorc io where io.codigo=do.codigo  group by io.codigo having count(io.situacaoencomenda) <>  count(io.encomenda_encerrada) )>0"
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "P" Or opcao.Text = "PP" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE PEDIDOS LANÇADOS NO DIA " & Format(date, "dd/mm/yyyy")
        cCriterioAdicional = ""
        DataGrid1.Columns(1).Caption = "Data Prev."
        DataGrid1.Columns(1).DataField = "dataprevdevol"
        Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        DataGrid1.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "PR" Or opcao.Text = "ET" Then
        Text1.SetFocus
        TITULO.Caption = "CONSULTA DE COMPRAS"
        cCriterioAdicional = ""
        Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='S' and  data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "UN" Then
    
        TITULO.Caption = "CONSULTA DE ORÇAMENTOS PARA UNIFICAÇÃO"
        'If Len(Trim(cNotasUnificadas)) = 0 Then
           
         cCriterioAdicional = cNotasUnificadas
        'End If
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            Vendas.RecordSource = "SELECT loja,cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, codigo, cliente, codigocotacao,valor  ,valor totalbruto, data, codvendedor, vendedor  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor ,valor totalbruto, data, codvendedor, vendedor FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
    
    
    Else
        TITULO.Caption = "CONSULTA DE ORÇAMENTOS PARA UNIFICAÇÃO"
        If Len(Trim(cNotasUnificadas)) = 0 Then
            With unificacao.notaunificadas
                unificacao.notaunificadas.RecordSource = "select notasunificadas.* from notasunificadas inner join DADOSUNIFICACAO on DADOSUNIFICACAO.docgerado=notasunificadas.docgerado  where isnull(dadosunificacao.feito,'')='N' and notasunificadas.docgerado=" & Val(unificacao.docgerado)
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
        Else
            cCriterioAdicional = cNotasUnificadas
        End If
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            Vendas.RecordSource = "SELECT loja,cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, codigo, cliente, codigocotacao, valor totalbruto, data, codvendedor, vendedor  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor totalbruto, data, codvendedor, vendedor FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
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

If IsDate(datai) And IsDate(dataf) Then
    If opcao.Text <> "U" And opcao.Text <> "UN" And opcao.Text <> "PP" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" And opcao.Text <> "ET" Then
        cCriterioAdicional = ""
        If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
           If Len(Trim(Orcamento.txtFields(3))) > 0 Then
              cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.txtFields(3) & "'"
           End If
        End If
        Vendas.RecordSource = "SELECT  codigo, cliente, cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO in " & IIf(Trim(opcao) = "O" Or opcao = "NFE", "('S','O')", "('N')") & "  and  data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja FROM DADOSORC WHERE RECEBIDO='S'  and  data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        Vendas.Refresh
        If Vendas.Recordset.RecordCount = 0 Then
           datai.SetFocus
           Exit Sub
        End If
    ElseIf opcao.Text = "P" Or opcao.Text = "PP" Then
        cCriterioAdicional = ""
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cCriterioAdicional & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
            
        Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
    ElseIf opcao.Text = "PR" Or opcao.Text = "ET" Then
        cCriterioAdicional = ""
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cCriterioAdicional & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
            
        Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='S' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
        
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
        
    ElseIf opcao = "UN" Then
        cCriterioAdicional = ""
        
        If Len(Trim(Text1.Text)) > 0 Then
            cCriterioAdicional = cNotasUnificadas & " AND cliente LIKE '" & Trim(Text1.Text) & "%'"
        End If
        If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
            Vendas.RecordSource = "SELECT codigo, cliente, cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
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
            Vendas.RecordSource = "SELECT codigo, cliente, cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
            Vendas.Refresh
        Else
            Vendas.RecordSource = "SELECT codigo, cliente, cast(codigocotacao as varchar)+'-' + cast(codigoorcamento as varchar) sequencial, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "'" & cCriterioAdicional
            Vendas.Refresh
        End If
        If Vendas.Recordset.RecordCount = 0 Then
            datai.SetFocus
            Exit Sub
        End If
    End If
    DataGrid1.SetFocus
Else
   MsgBox "Informe datas válidas", vbInformation, "Datas Incorretas"
   datai.SetFocus
End If

Exit Sub
sjkdfkjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo dfkjdfjk
        If opcao.Text <> "U" And opcao.Text <> "ET" And opcao.Text <> "PP" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" Then
            If opcao.Text <> "NFE" Then
               Orcamento.codorc = ""
            Else
               frmNotaFiscalEletronica.nCodigoNotaConsulta = 0
            End If
         End If
            Unload Me
Exit Sub
dfkjdfjk:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()
On Error GoTo SDKJDFKJ
   If Vendas.Recordset.AbsolutePosition <= 0 Then
      MsgBox "Você precisa selecionar um registro", vbInformation, "Consulta"
      Exit Sub
   End If
   If opcao.Text = "Condicional" Then
      Orcamento.codorc = Vendas.Recordset!Codigo
      Orcamento.NAOSAI = "sim"
      Orcamento.naofaz = "S"
      Orcamento.bOrcamentoCondicional = True
      Unload Me
   ElseIf opcao.Text = "EN" Then
      Orcamento.codorc = Vendas.Recordset!Codigo
      Orcamento.NAOSAI = "sim"
      Orcamento.naofaz = "S"
      Unload Me
   ElseIf opcao.Text = "NFE" Then
          frmNotaFiscalEletronica.nCodigoNotaConsulta = Vendas.Recordset.Fields("codigo").Value
          Unload Me
   ElseIf opcao.Text <> "U" And opcao.Text <> "UN" And opcao.Text <> "PP" And opcao.Text <> "ET" And opcao.Text <> "P" And opcao.Text <> "PR" And opcao.Text <> "CK" And opcao.Text <> "EX" Then
            Orcamento.codorc = Vendas.Recordset!Codigo
            Orcamento.NAOSAI = "sim"
            Orcamento.naofaz = "S"
            Unload Me
   ElseIf opcao.Text = "CK" Then
            CheckOut.codorc = Vendas.Recordset!Codigo
            Unload Me
   ElseIf opcao.Text = "EX" Then
            'CotCanceladas.txCodVenda = Vendas.Recordset!codigo
            Unload Me
   ElseIf opcao.Text = "P" Or opcao.Text = "PP" Then
            PedidoRegistrar.Cotacao.Text = ""
            PedidoRegistrar.Cotacao.Text = CStr(Vendas.Recordset!Codigo)
            PedidoRegistrar.Cotacao.Refresh
            Unload Me
    ElseIf opcao.Text = "ET" Then
            
            etiqueta.nCodigoNota = CStr(Vendas.Recordset!Codigo)
            Unload Me
   ElseIf opcao.Text = "PR" Then
            
            PedidoRegistrar.vCodPed = ""
            PedidoRegistrar.vCodPed = CStr(Vendas.Recordset!Codigo)
            Unload Me
   ElseIf opcao.Text = "UN" Then
            frmNovaUnificacao.nCodigoOrcamentoConsulta = 0
            frmNovaUnificacao.nCodigoOrcamentoConsulta = Vendas.Recordset!Codigo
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

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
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
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dataf.SetFocus
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               Unload Me
            ElseIf KeyAscii = 13 Then
               datai.SetFocus
            End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo kjskdjsk

    If opcao.Text <> "U" And opcao.Text <> "P" And opcao.Text <> "PR" Then
        cCriterioAdicional = ""
        If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao And Orcamento.tipodocumento = "Cotação" Then
           cCriterioAdicional = " and dadosorc.codvendedor='" & Orcamento.txtFields(3) & "'"
        End If
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
    ElseIf opcao.Text = "CK" Or opcao.Text = "EX" Then
        Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='" & IIf(Trim(opcao) = "O", "S", "N") & "'  and  data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
        Vendas.Refresh
    ElseIf opcao.Text = "P" Then
        cCriterioAdicional = ""
        If IsDate(Trim(datai)) = True And IsDate(Trim(dataf)) = True Then
            Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               datai.SetFocus
               Exit Sub
            End If
        Else
            Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='N' and  data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               datai.SetFocus
               Exit Sub
            End If
        End If
    ElseIf opcao.Text = "PR" Then
        cCriterioAdicional = ""
        If IsDate(Trim(datai)) = True And IsDate(Trim(dataf)) = True Then
            Vendas.RecordSource = "SELECT * FROM dadosped WHERE RECEBIDO='S' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               datai.SetFocus
               Exit Sub
            End If
        Else
            Vendas.RecordSource = "SELECT * FROM DADOSPED WHERE RECEBIDO='S' and  data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Vendas.Refresh
            If Vendas.Recordset.RecordCount = 0 Then
               datai.SetFocus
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
            If IsDate(Trim(datai)) = True And IsDate(Trim(dataf)) = True Then
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
                Vendas.Refresh
            Else
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & cCriterioAdicional
                Vendas.Refresh
            End If
        Else
            If IsDate(Trim(datai)) = True And IsDate(Trim(dataf)) = True Then
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data>='" & Format(datai, "m/d/yy") & "' and  data<='" & Format(dataf, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'" & cCriterioAdicional
                Vendas.Refresh
            Else
                Vendas.RecordSource = "SELECT codigo, cliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' and data='" & Format(date, "m/d/yy") & "' and cliente LIKE '" & Trim(Text1.Text) & "%'" & cCriterioAdicional
                Vendas.Refresh
            End If
        End If
    End If

Exit Sub
kjskdjsk:
MsgBox Err.Description
Resume Next
End Sub
