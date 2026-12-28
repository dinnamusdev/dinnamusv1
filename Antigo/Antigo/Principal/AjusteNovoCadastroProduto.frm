VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form AjusteNovoCadastroProduto 
   BackColor       =   &H00DDEEF2&
   Caption         =   "Parâmetros para o ajuste do novo caixa."
   ClientHeight    =   4275
   ClientLeft      =   4965
   ClientTop       =   3210
   ClientWidth     =   6645
   Icon            =   "AjusteNovoCadastroProduto.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4275
   ScaleWidth      =   6645
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txLoja 
      Height          =   285
      Left            =   1800
      TabIndex        =   16
      Top             =   2520
      Width           =   735
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Carrga &Unidades"
      Height          =   375
      Left            =   4590
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1320
      Width           =   1935
   End
   Begin VB.CommandButton btAlterar 
      BackColor       =   &H00DDEEF2&
      Caption         =   "&Criar Unidades Padrões"
      Height          =   375
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1320
      Width           =   1935
   End
   Begin MSComctlLib.ProgressBar pbDias 
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   3000
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDEEF2&
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   3240
      Width           =   6375
      Begin VB.CommandButton Command1 
         Caption         =   "&Processar"
         Height          =   765
         Left            =   1080
         Picture         =   "AjusteNovoCadastroProduto.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   120
         Width           =   1210
      End
      Begin VB.CommandButton Command2 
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
         Height          =   765
         Left            =   3480
         Picture         =   "AjusteNovoCadastroProduto.frx":2C0F
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   1
         Top             =   120
         Width           =   6300
      End
   End
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   0
      Top             =   3840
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosorc WHERE codigo IS NULL"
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "AjusteNovoCadastroProduto.frx":3811
      Height          =   1200
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   6405
      _ExtentX        =   11298
      _ExtentY        =   2117
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14680062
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
      Caption         =   "UNIDADES PADRÕES"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Código"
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
         DataField       =   "Nome"
         Caption         =   "Descrição"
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
         DataField       =   "Simbolo"
         Caption         =   "Símbolo"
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
         DataField       =   "Destino"
         Caption         =   "Venda/Compra"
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
         MarqueeStyle    =   4
         BeginProperty Column00 
            Alignment       =   2
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   2580,095
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc adoUnidade 
      Height          =   330
      Left            =   0
      Top             =   240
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
      EOFAction       =   2
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TabUnidades where idunico=null"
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
      Caption         =   "Unidades Padrões"
      Height          =   735
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   6405
      Begin VB.TextBox txNomeCompra 
         Height          =   285
         Left            =   4215
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   315
         Width           =   2040
      End
      Begin VB.TextBox txCodCompra 
         Height          =   285
         Left            =   3840
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   315
         Width           =   375
      End
      Begin VB.TextBox txNomeVenda 
         Height          =   285
         Left            =   1095
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   315
         Width           =   2040
      End
      Begin VB.TextBox txCodVenda 
         Height          =   285
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   315
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E2EBED&
         BackStyle       =   0  'Transparent
         Caption         =   "Compra:"
         Height          =   195
         Left            =   3240
         TabIndex        =   11
         Top             =   360
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E2EBED&
         BackStyle       =   0  'Transparent
         Caption         =   "Venda:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   510
      End
   End
   Begin MSAdodcLib.Adodc adoPrecoUnidade 
      Height          =   330
      Left            =   0
      Top             =   3120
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"AjusteNovoCadastroProduto.frx":382A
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
   Begin MSAdodcLib.Adodc dtprod1 
      Height          =   390
      Left            =   0
      Top             =   3480
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   688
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null order by codigo"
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
   Begin MSAdodcLib.Adodc adoProdutoUnidade 
      Height          =   330
      Left            =   0
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"AjusteNovoCadastroProduto.frx":38EC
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
   Begin MSAdodcLib.Adodc adoProdutoUnidadeCompra 
      Height          =   330
      Left            =   0
      Top             =   720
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"AjusteNovoCadastroProduto.frx":39AE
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   330
      Left            =   0
      Top             =   960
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc TABELAPRECO 
      Height          =   330
      Left            =   0
      Top             =   4080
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from PRECOS_DE_VENDA where IDProduto=null"
      Caption         =   "dtgrupo"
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
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loja para Conversão:"
      Height          =   195
      Left            =   240
      TabIndex        =   15
      Top             =   2565
      Width           =   1515
   End
End
Attribute VB_Name = "AjusteNovoCadastroProduto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btAlterar_Click()
On Error GoTo skjfjd
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            .AddNew
            !Loja = Trim(txLoja.Text)
            !criacao = "S"
            !nome = "Unidade"
            !Simbolo = "UND"
            !Destino = "V"
            .Update
            .AddNew
            !Loja = Trim(txLoja.Text)
            !criacao = "S"
            !nome = "Unidade"
            !Simbolo = "UND"
            !Destino = "C"
            .Update
        End If
        adoUnidade.Refresh
    End With

Exit Sub
skjfjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo skjfjd
Dim codigoproduto As Double
Dim CodigoProdutoGrade As Double
Dim CodigotabelaPreco As Double
Dim CodigoVendaProduto As Double
Dim CodigoCompraProduto As Double

    dtprod1.RecordSource = "SELECT * FROM cadproduto WHERE Loja=" & Trim(txLoja.Text)
    dtprod1.Refresh
    
    TABELAPRECO.RecordSource = "SELECT * FROM Tabeladepreco"
    TABELAPRECO.Refresh
    
    pbDias.Min = 0
    pbDias.Max = dtprod1.Recordset.RecordCount
    
    If dtprod1.Recordset.RecordCount > 0 Then
        dtprod1.Recordset.MoveFirst
        While Not dtprod1.Recordset.EOF
            pbDias.Value = pbDias.Value + 1
            codigoproduto = dtprod1.Recordset!CHAVEUNICA
            adoConsulta.RecordSource = "SELECT * FROM ProdutoUnidade WHERE idunico is null"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount <= 0 Then
                adoConsulta.Recordset.AddNew
                adoConsulta.Recordset!CodProduto = codigoproduto
                adoConsulta.Recordset!codunidade = Trim(txCodVenda.Text)
                adoConsulta.Recordset!qtd = 1
                adoConsulta.Recordset!Controle = "P"
                adoConsulta.Recordset!Loja = Trim(txLoja.Text)
                adoConsulta.Recordset!DestinoProduto = "V"
                adoConsulta.Recordset.Update
            End If
            adoConsulta.RecordSource = "SELECT * FROM ProdutoUnidade WHERE idunico=" & adoConsulta.Recordset!idunico
            adoConsulta.Refresh
            CodigoVendaProduto = adoConsulta.Recordset!Codigo
            dtprod1.Recordset!Unidade = CodigoVendaProduto
            
            adoConsulta.RecordSource = "SELECT * FROM ProdutoUnidade WHERE idunico is null"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount <= 0 Then
                adoConsulta.Recordset.AddNew
                adoConsulta.Recordset!CodProduto = codigoproduto
                adoConsulta.Recordset!codunidade = Trim(txCodCompra.Text)
                adoConsulta.Recordset!qtd = 1
                adoConsulta.Recordset!Controle = "P"
                adoConsulta.Recordset!Loja = Trim(txLoja.Text)
                adoConsulta.Recordset!DestinoProduto = "C"
                adoConsulta.Recordset.Update
            End If
            adoConsulta.RecordSource = "SELECT * FROM ProdutoUnidade WHERE idunico=" & adoConsulta.Recordset!idunico
            adoConsulta.Refresh
            CodigoCompraProduto = adoConsulta.Recordset!Codigo
            dtprod1.Recordset!precodecompra = CodigoCompraProduto
            dtprod1.Recordset.Update
    
            tabeladegrades.RecordSource = "select * from itensgradeproduto WHERE CODIGO=" & codigoproduto
            tabeladegrades.Refresh
            
            With tabeladegrades.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                        CodigoProdutoGrade = tabeladegrades.Recordset!CHAVEUNICA
                        If TABELAPRECO.Recordset.RecordCount > 0 Then
                            TABELAPRECO.Recordset.MoveFirst
                            While Not TABELAPRECO.Recordset.EOF
                                Dim Controle As Boolean
                                Controle = False
                                CodigotabelaPreco = TABELAPRECO.Recordset!CHAVEUNICA
                                adoConsulta.RecordSource = "SELECT * FROM Itenstabelapreco WHERE Codigoproduto=" & CodigoProdutoGrade & " AND Codigo=" & CodigotabelaPreco
                                adoConsulta.Refresh
                                If adoConsulta.Recordset.RecordCount > 0 Then
                                    adoConsulta.Recordset.MoveFirst
                                    While Not adoConsulta.Recordset.EOF
                                        adoConsulta.Recordset!codunidade = CodigoVendaProduto
                                        adoConsulta.Recordset.Update
                                        adoConsulta.Recordset.MoveNext
                                        Controle = True
                                    Wend
                                    If Controle = True Then
                                        adoConsulta.Recordset.AddNew
                                        adoConsulta.Recordset!Codigo = CodigotabelaPreco
                                        adoConsulta.Recordset!codigoproduto = tabeladegrades.Recordset!CHAVEUNICA
                                        adoConsulta.Recordset!codunidade = CodigoCompraProduto
                                        adoConsulta.Recordset!PrecoVenda = 0
                                        adoConsulta.Recordset.Update
                                    End If
                                End If
                                TABELAPRECO.Recordset.MoveNext
                            Wend
                        End If
                        .MoveNext
                    Wend
                End If
            End With
            dtprod1.Recordset.MoveNext
        Wend
    End If

    MsgBox "Ajusto feito com sucesso!", vbInformation, "DinnamuS"

Exit Sub
skjfjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
On Error GoTo skjfjd

If Len(Trim(txLoja.Text)) > 0 Then
    adoConsulta.RecordSource = "select * from TabUnidades where criacao = 'S' AND Destino = 'V' AND Loja=" & Trim(txLoja.Text)
    adoConsulta.Refresh
    With adoConsulta.Recordset
        txCodVenda.Text = !Codigo
        txNomeVenda.Text = !nome
    End With
    adoConsulta.RecordSource = "select * from TabUnidades where criacao = 'S' AND Destino = 'C' AND Loja=" & Trim(txLoja.Text)
    adoConsulta.Refresh
    With adoConsulta.Recordset
        txCodCompra.Text = !Codigo
        txNomeCompra.Text = !nome
    End With
    adoUnidade.RecordSource = "select * from TabUnidades where Loja=" & Trim(txLoja.Text)
    adoUnidade.Refresh
Else
    MsgBox "Informe o CÓDIGO DA LOJA.", vbCritical, "Automação DinnamuS"
    txLoja.SetFocus
End If

Exit Sub
skjfjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txLoja_Change()
On Error GoTo skjfjd
    
    adoUnidade.RecordSource = "select * from TabUnidades where Loja=" & Trim(txLoja.Text)
    adoUnidade.Refresh

Exit Sub
skjfjd:
MsgBox Err.Description
Resume Next
End Sub
