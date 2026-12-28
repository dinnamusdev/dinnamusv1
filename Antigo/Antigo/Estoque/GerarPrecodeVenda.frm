VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form GerarPrecodeVenda 
   Caption         =   "Calculo do Preço de Venda"
   ClientHeight    =   7395
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12270
   LinkTopic       =   "Form6"
   LockControls    =   -1  'True
   ScaleHeight     =   7395
   ScaleWidth      =   12270
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command2 
      Caption         =   "Reajustar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      Caption         =   "Grava Preço de Custo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   3960
      TabIndex        =   21
      Top             =   6480
      Width           =   1935
      Begin VB.CommandButton btPrecoCusto 
         Caption         =   "Gerar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         TabIndex        =   22
         Top             =   280
         Width           =   1695
      End
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Usar somente Preço sugerido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   8820
      TabIndex        =   19
      Top             =   510
      Width           =   2970
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados do Produto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   285
      TabIndex        =   14
      Top             =   6480
      Width           =   3570
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "PRECOVENDA"
         DataSource      =   "itenspreco"
         Height          =   360
         Left            =   1860
         TabIndex        =   15
         Top             =   300
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   635
         _Version        =   393216
         BackColor       =   255
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         Caption         =   "Preço de Venda Atual"
         Height          =   180
         Left            =   150
         TabIndex        =   16
         Top             =   375
         Width           =   1800
      End
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Exibir Calculo Detalhado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   8835
      TabIndex        =   11
      Top             =   225
      Value           =   1  'Checked
      Width           =   2580
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Reajustar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   10
      Top             =   6810
      Width           =   1335
   End
   Begin VB.TextBox percentual2 
      Height          =   330
      Left            =   8280
      MaxLength       =   3
      TabIndex        =   9
      Top             =   6810
      Width           =   1035
   End
   Begin VB.TextBox fornecedor 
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
      Left            =   2010
      TabIndex        =   4
      Top             =   330
      Width           =   5115
   End
   Begin VB.TextBox nota 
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
      Left            =   270
      TabIndex        =   2
      Top             =   330
      Width           =   1725
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "GerarPrecodeVenda.frx":0000
      Height          =   5490
      Left            =   225
      TabIndex        =   0
      Top             =   885
      Width           =   11970
      _ExtentX        =   21114
      _ExtentY        =   9684
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   18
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
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   12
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
         DataField       =   "descricao"
         Caption         =   "descricao"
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
         DataField       =   "Preco de Compra"
         Caption         =   "Preco de Compra"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "ICM"
         Caption         =   "ICM"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "IPI"
         Caption         =   "IPI"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "Frete"
         Caption         =   "Frete"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "Seguro"
         Caption         =   "Seguro"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "Outras Despesas"
         Caption         =   "Outras Despesas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "Lucro"
         Caption         =   "Lucro"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "Preco de Custo"
         Caption         =   "Preco de Custo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "Preço de Venda Sugerido"
         Caption         =   "Preço Sugerido"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "Preço Final"
         Caption         =   "Preço Final"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00 "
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
            Alignment       =   1
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3270,047
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   1544,882
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   945,071
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnWidth     =   1604,976
         EndProperty
         BeginProperty Column08 
            Alignment       =   1
            ColumnWidth     =   810,142
         EndProperty
         BeginProperty Column09 
            Alignment       =   1
            ColumnWidth     =   1425,26
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnWidth     =   1484,787
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   1200,189
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc PrecoCalculados 
      Height          =   345
      Left            =   420
      Top             =   5520
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from calculo_preco_venda where codigo=null"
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
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "GerarPrecodeVenda.frx":001E
      Height          =   315
      Left            =   8730
      TabIndex        =   6
      Top             =   6465
      Width           =   2000
      _ExtentX        =   3519
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   4545
      Top             =   3525
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from TabeladePreco"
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
   Begin VB.TextBox codigoregistrar 
      Height          =   330
      Left            =   2115
      TabIndex        =   12
      Top             =   3210
      Visible         =   0   'False
      Width           =   1725
   End
   Begin MSAdodcLib.Adodc itenspreco 
      Height          =   345
      Left            =   2685
      Top             =   3510
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
   Begin VB.TextBox TABELAATIVA 
      Height          =   285
      Left            =   2685
      TabIndex        =   13
      Top             =   3510
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc precofinal 
      Height          =   345
      Left            =   2655
      Top             =   2400
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from calculo_preco_venda where codigo=null"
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
   Begin VB.TextBox Text1 
      DataField       =   "chaveunica"
      DataSource      =   "PrecoCalculados"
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
      Left            =   4110
      TabIndex        =   17
      Top             =   3195
      Visible         =   0   'False
      Width           =   1725
   End
   Begin MSMask.MaskEdBox valor 
      Height          =   360
      Left            =   7110
      TabIndex        =   18
      Top             =   330
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   635
      _Version        =   393216
      BackColor       =   255
      ForeColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox tipo_calculo 
      Height          =   285
      Left            =   3915
      TabIndex        =   20
      Top             =   2640
      Visible         =   0   'False
      Width           =   150
   End
   Begin MSAdodcLib.Adodc adoGenerico 
      Height          =   345
      Left            =   3045
      Top             =   3075
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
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
   Begin VB.Label Label4 
      BackColor       =   &H00000000&
      Caption         =   "Percentual Opcional"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   6000
      TabIndex        =   8
      Top             =   6840
      Width           =   2340
   End
   Begin VB.Label Label12 
      BackColor       =   &H00000000&
      Caption         =   "Tabela Preço Atual"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   6000
      TabIndex        =   7
      Top             =   6480
      Width           =   2745
   End
   Begin VB.Label Label3 
      Caption         =   "Valor da Nota"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   7110
      TabIndex        =   5
      Top             =   90
      Width           =   1680
   End
   Begin VB.Label Label2 
      Caption         =   "Fornecedor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2010
      TabIndex        =   3
      Top             =   105
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Nota"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   285
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "GerarPrecodeVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btPrecoCusto_Click()
On Error GoTo skjdskdj
If MsgBox("Confirma a gravação do Preço de Custo dos itens acima ?", vbYesNo + vbInformation, "DinnamuS - Preço de Custo") = vbYes Then
    PrecoCalculados.Refresh
    With PrecoCalculados.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      AtualizaPrecoDeCusto !codigo, ![Preco de Custo], !CodigoItemNota
                      .MoveNext
            Wend
         End If
    End With
    MsgBox "Reajuste de Preço efetivado !!!!", vbInformation, "Calculo de Preço"
End If
Exit Sub
skjdskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check1_Click()
On Error GoTo kdjfdkjf
    For i = 3 To 8
    DataGrid1.Columns(i).Visible = IIf(Check1.Value = 1, True, False)
    Next
Exit Sub
kdjfdkjf:

MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()


On Error GoTo skjdskdj

If MsgBox("Confirma o reajuste de preço dos itens acima ?", vbYesNo + vbInformation, "Reajuste de Preço") = vbNo Then
   Exit Sub
End If

With PrecoCalculados.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        
        While Not .EOF
                  AtualizaPrecoProdutos !codigo, ![Preco de Compra], ![Preco de Custo], !CodigoItemNota
                  itenspreco.RecordSource = "select * from itenstabelapreco where codigoproduto=" & !chaveunica & " and codigo=" & TABELAATIVA
                  itenspreco.Refresh
                  If itenspreco.Recordset.RecordCount > 0 Then
                     If IsNull(![Preço Final]) Or Check2.Value = 1 Then
                        If Len(Trim(percentual2)) > 0 Then
                           itenspreco.Recordset!PrecoVenda = ![Preço de Venda Sugerido] * (1 + CCur(percentual2) / 100)
                        Else
                           itenspreco.Recordset!PrecoVenda = ![Preço de Venda Sugerido]
                        End If
                        
                     Else
                        If Len(Trim(percentual2)) > 0 Then
                           itenspreco.Recordset!PrecoVenda = ![Preço Final] * (1 + CCur(percentual2) / 100)
                        Else
                           itenspreco.Recordset!PrecoVenda = ![Preço Final]
                        End If
                     End If
                     itenspreco.Recordset.Update
                  End If
                  .MoveNext
        Wend
     End If
End With
    MsgBox "Reajuste de Preço efetivado !!!!", vbInformation, "Calculo de Preço"

Exit Sub
skjdskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_DblClick()
On Error GoTo skshsdjhsj

nIDRegistroAtual = PrecoCalculados.Recordset!chaveunica
  
nValor = Format(PrecoCalculados.Recordset![Preço de Venda Sugerido], "###,##0.00")
nNovoPreco = InputBox("Informe o preço final ", "Preco de Venda", nValor)
If Len(Trim(nNovoPreco)) > 0 Then
   precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!chaveunica
   precofinal.Refresh
   With precofinal.Recordset
        If .RecordCount = 0 Then
          .AddNew
        End If
        !nota = codigoregistrar
        !CodigoProduto = PrecoCalculados.Recordset!chaveunica
        !Preco = nNovoPreco
        .Update
   End With
   PrecoCalculados.Refresh
   
   With PrecoCalculados.Recordset
        .Find ("chaveunica=" & nIDRegistroAtual)
   End With
         
   
     
End If
Exit Sub
skshsdjhsj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
DataGrid1_DblClick
End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjaskj
tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
tabeladepreco.Refresh
If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
    
   tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
   TABELAATIVA = tabeladepreco.Recordset!chaveunica
   
End If


      If tipo_calculo = "Nota" Then
         PrecoCalculados.RecordSource = "select * from calculo_preco_venda where numeronota='" & nota & "'"
         PrecoCalculados.Refresh
      Else
         PrecoCalculados.RecordSource = "select * from calculo_preco_venda_pelo_pedido where numeronota='" & nota & "'"
         PrecoCalculados.Refresh
      End If
      
       precofinal.RecordSource = "select * from precofinal where nota=null"
       precofinal.Refresh

Exit Sub
skdjaskj:
MsgBox Err.Description
Resume Next
End Sub

 

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            tabeladepreco.Refresh
        End If
        
        DataGrid1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  Resume Next

End Sub

Private Sub Text1_Change()
On Error GoTo dkjfdkfjk

         If PrecoCalculados.Recordset.AbsolutePosition > 0 Then
            itenspreco.RecordSource = "select * from itenstabelapreco where codigoproduto = " & PrecoCalculados.Recordset!chaveunica & " and codigo=" & TABELAATIVA
            itenspreco.Refresh
         End If
            
            
Exit Sub
dkjfdkfjk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub AtualizaPrecoDeCusto(nCodigoProduto As Integer, nPrecoCusto As Currency, nIdItemPedido As Integer)
On Error GoTo skdjskjk

adoGenerico.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & Form1.lojaAtual.Recordset!codigo
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !ultimopreco = Round(nPrecoCusto, 2)
        .Update
     End If
End With

adoGenerico.RecordSource = "select * from itensped where idunico=" & nIdItemPedido
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !precocusto = Round(nPrecoCusto, 2) * !quantidade
        If IsNull(!totalped) Then
           !totalped = !total
           !precoped = !Preco
        End If
        .Update
     End If
End With
Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub AtualizaPrecoProdutos(nCodigoProduto As Integer, nPrecoDeCompra As Currency, nPrecoCusto As Currency, nIdItemPedido As Integer)
On Error GoTo skdjskjk

adoGenerico.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & Form1.lojaAtual.Recordset!codigo
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !ultimopreco = Round(nPrecoCusto, 2)
        !precodecompra = Round(nPrecoDeCompra, 2)
        .Update
     End If
End With

adoGenerico.RecordSource = "select * from itensped where idunico=" & nIdItemPedido
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !precocusto = Round(nPrecoCusto, 2) * !quantidade
        If IsNull(!totalped) Then
           !totalped = !total
           !precoped = !Preco
        End If
        .Update
     End If
End With
Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next

End Sub
