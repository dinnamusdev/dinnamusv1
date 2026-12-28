VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form GerarPrecodeVenda 
   BackColor       =   &H00DEEBEF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Calculo do Preço de Venda"
   ClientHeight    =   7335
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12270
   Icon            =   "GerarPrecodeVenda.frx":0000
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7335
   ScaleWidth      =   12270
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Gravar Preços de Vendas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9480
      TabIndex        =   8
      Top             =   6810
      Width           =   2655
   End
   Begin VB.CommandButton btPrecoCusto 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   4440
      TabIndex        =   19
      Top             =   6735
      Width           =   1725
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00D1E0E2&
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
      Left            =   6465
      TabIndex        =   17
      Top             =   6780
      Width           =   2970
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Dados do Produto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   120
      TabIndex        =   12
      Top             =   6360
      Width           =   4170
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "PRECOVENDA"
         DataSource      =   "itenspreco"
         Height          =   330
         Left            =   120
         TabIndex        =   13
         Top             =   450
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   15400445
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "GerarPrecodeVenda.frx":1E5A
         Height          =   330
         Left            =   2040
         TabIndex        =   22
         Top             =   450
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   15400445
         ListField       =   "Descricao"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         BackStyle       =   0  'Transparent
         Caption         =   "Tabela Preço Atual"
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
         Height          =   210
         Left            =   2272
         TabIndex        =   23
         Top             =   225
         Width           =   1530
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Preço de Venda Atual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   172
         TabIndex        =   14
         Top             =   225
         Width           =   1770
      End
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00DEEBEF&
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
      Left            =   9360
      TabIndex        =   9
      Top             =   405
      Value           =   1  'Checked
      Width           =   2580
   End
   Begin VB.TextBox percentual2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   11160
      MaxLength       =   3
      TabIndex        =   7
      Top             =   6465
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
      Height          =   360
      Left            =   1920
      TabIndex        =   4
      Top             =   360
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
      Left            =   120
      TabIndex        =   2
      Top             =   360
      Width           =   1725
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "GerarPrecodeVenda.frx":1E76
      Height          =   5370
      Left            =   90
      TabIndex        =   0
      Top             =   915
      Width           =   12090
      _ExtentX        =   21325
      _ExtentY        =   9472
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      ColumnCount     =   15
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Cod."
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
         Caption         =   "Vl. Compra"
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
         Caption         =   "ICM(+)"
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
         Caption         =   "IPI(+)"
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
         Caption         =   "Frete(+)"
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
         Caption         =   "Seguro(+)"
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
         Caption         =   "Outras(+)"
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
         DataField       =   "DescontoNota"
         Caption         =   "Desc.Nota(-)"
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
         DataField       =   "PercLucroInformado"
         Caption         =   "%Lucro"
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
      BeginProperty Column10 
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
      BeginProperty Column11 
         DataField       =   "Preco de Custo"
         Caption         =   "Custo"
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
      BeginProperty Column12 
         DataField       =   "Preço de Venda Sugerido"
         Caption         =   "Sugestão"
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
      BeginProperty Column13 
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
      BeginProperty Column14 
         DataField       =   "atualizar"
         Caption         =   "Atualizar?"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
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
            ColumnWidth     =   585,071
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3270,047
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column12 
            Alignment       =   1
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column13 
            Alignment       =   1
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   959,811
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc PrecoCalculados 
      Height          =   345
      Left            =   3240
      Top             =   3000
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   5865
      Top             =   2925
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
      TabIndex        =   10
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
      TabIndex        =   11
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
      TabIndex        =   15
      Top             =   3195
      Visible         =   0   'False
      Width           =   1725
   End
   Begin MSMask.MaskEdBox valor 
      Height          =   360
      Left            =   7110
      TabIndex        =   16
      Top             =   360
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   635
      _Version        =   393216
      BackColor       =   15400445
      ForeColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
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
      TabIndex        =   18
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
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Grava Preço de Custo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4440
      TabIndex        =   20
      Top             =   6530
      Width           =   1785
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Percentual Opcional"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   9600
      TabIndex        =   6
      Top             =   6525
      Width           =   1440
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Valor da Nota"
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
      Left            =   7110
      TabIndex        =   5
      Top             =   90
      Width           =   1305
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Fornecedor"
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
      Left            =   1920
      TabIndex        =   3
      Top             =   105
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Nota"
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
      Left            =   165
      TabIndex        =   1
      Top             =   120
      Width           =   435
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "   Grava Preço de Venda"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   6480
      TabIndex        =   24
      Top             =   6465
      Width           =   5685
   End
   Begin VB.Label Label7 
      BackColor       =   &H00D1E0E2&
      BorderStyle     =   1  'Fixed Single
      Height          =   825
      Left            =   4320
      TabIndex        =   21
      Top             =   6465
      Width           =   7890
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
                      AtualizaPrecoDeCusto !codigo, IIf(IsNull(![Preco de Custo]), 0, ![Preco de Custo]), !CodigoItemNota, IIf(IsNull(!PercLucroInformado), 0, !PercLucroInformado)
                      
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
    For i = 3 To 7
    DataGrid1.Columns(i).Visible = IIf(Check1.Value = 1, True, False)
    Next
Exit Sub
kdjfdkjf:

MsgBox Err.Description
Resume Next
End Sub

Private Sub Check2_Click()

'chkMargemLucroSobrePreco.Value = 0
End Sub

Private Sub Check3_Click()

End Sub

Private Sub chkMargemLucroSobrePreco_Click()
Check2.Value = 0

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
            itenspreco.RecordSource = "select * from itenstabelapreco where codigoproduto=" & !CHAVEUNICA & " and codigo=" & TABELAATIVA
            itenspreco.Refresh
            If itenspreco.Recordset.RecordCount > 0 Then
                    If !ATUALIZAR = "SIM" Then
                        If IsNull(![Preço Final]) Or Check2.Value = 1 Then
                           If Len(Trim(percentual2)) > 0 Then
                              itenspreco.Recordset!precovenda = ![Preço de Venda Sugerido] * (1 + CCur(percentual2) / 100)
                           Else
                              itenspreco.Recordset!precovenda = ![Preço de Venda Sugerido]
                           End If
                           
                        Else
                           If Len(Trim(percentual2)) > 0 Then
                              itenspreco.Recordset!precovenda = ![Preço Final] * (1 + CCur(percentual2) / 100)
                           Else
                              itenspreco.Recordset!precovenda = ![Preço Final]
                           End If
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

Private Sub Command2_Click()

End Sub
Function AtualizarPercLucroVariado()
On Error GoTo skjsdkjk


With PrecoCalculados.Recordset
  
    If .RecordCount > 0 Then
        While Not .EOF
                nIDRegistroAtual = PrecoCalculados.Recordset!CHAVEUNICA
                precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!CHAVEUNICA
                precofinal.Refresh
                With precofinal.Recordset
                     If .RecordCount > 0 Then
                        .Delete
                     End If
                    .AddNew
                    !nota = codigoregistrar
                    !CodigoProduto = PrecoCalculados.Recordset!CHAVEUNICA
                    !PercLucro = PrecoCalculados.Recordset!Percentual_Margem_Lucro
                    If IIf(IsNull(PrecoCalculados.Recordset!Percentual_Margem_Lucro), 0, PrecoCalculados.Recordset!Percentual_Margem_Lucro) > 0 Then
                       !ATUALIZAR = "SIM"
                    Else
                       !ATUALIZAR = "NÃO"
                    End If
                    'If Not IsNull(PrecoCalculados.Recordset!Percentual_Margem_Lucro) Then
                    '    If PrecoCalculados.Recordset!Percentual_Margem_Lucro > 0 Then
                    '       !preco = Round(PrecoCalculados.Recordset![Preco de Compra] * (1 + (nNovoPreco) / 100), 2)
                    '    End If
                    'End If
                    .Update

                End With
                .MoveNext
        Wend
   End If
End With
Exit Function
skjsdkjk:
MsgBox Err.Description
End Function
Private Sub AtualizarMargemDeLucro()
On Error GoTo skshsdjhsj

nIDRegistroAtual = PrecoCalculados.Recordset!CHAVEUNICA

  
nValor = Format(PrecoCalculados.Recordset![PercLucroInformado], "###,##0.00")
nNovoPreco = InputBox("Informe a Margem de Lucro substituta sobre o Preco de Compra ", "%Margem de Lucro", nValor)

If Len(Trim(nNovoPreco)) > 0 Then
   Dim bUsarEmTodosOsProdutos As Boolean
   Dim nRetorno As Integer
   
   If PrecoCalculados.Recordset.RecordCount > 1 Then
        nRetorno = MsgBox("Deseja usar este percentual em todos os produtos da nota?", vbInformation + vbYesNoCancel)
        
        If nRetorno = vbYes Then
           bUsarEmTodosOsProdutos = True
        ElseIf nRetorno = vbNo Then
              bUsarEmTodosOsProdutos = False
        Else
             Exit Sub
        End If
   End If
   With PrecoCalculados.Recordset
        If bUsarEmTodosOsProdutos Then
          .MoveFirst
        End If
         While Not .EOF
            
            precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!CHAVEUNICA
            precofinal.Refresh
            With precofinal.Recordset
                 If precofinal.Recordset.RecordCount = 0 Then
                   .AddNew
                 End If
                 !nota = codigoregistrar
                 !CodigoProduto = PrecoCalculados.Recordset!CHAVEUNICA
                 !PercLucro = nNovoPreco
                 !preco = Round(PrecoCalculados.Recordset![Preco de Custo] * (1 + (nNovoPreco) / 100), 2)
                 .Update
  
             End With
             If bUsarEmTodosOsProdutos Then
                .MoveNext
             Else
                 .MoveLast
                 .MoveNext
             End If
                 
          Wend
   End With
   'AtualizarPrecoFinalBaseLucroInformado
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

Private Sub AtualizarPrecoFinal()
On Error GoTo skshsdjhsj


nIDRegistroAtual = PrecoCalculados.Recordset!CHAVEUNICA
  
nValor = Format(PrecoCalculados.Recordset![Preço de Venda Sugerido], "###,##0.00")
nNovoPreco = InputBox("Informe o preço final ", "Preco de Venda", nValor)
If Len(Trim(nNovoPreco)) > 0 Then
   precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!CHAVEUNICA
   precofinal.Refresh
   With precofinal.Recordset
        If .RecordCount = 0 Then
          .AddNew
        End If
        !nota = codigoregistrar
        !CodigoProduto = PrecoCalculados.Recordset!CHAVEUNICA
        !preco = nNovoPreco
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

Private Sub DataGrid1_DblClick()
On Error GoTo skshsdjhsj

If DataGrid1.Col >= 0 Then
If UCase(DataGrid1.Columns(DataGrid1.Col).DataField) = "PREÇO FINAL" Then
   AtualizarPrecoFinal
ElseIf UCase(DataGrid1.Columns(DataGrid1.Col).DataField) = "PERCLUCROINFORMADO" Then
        AtualizarMargemDeLucro
End If
End If




Exit Sub
skshsdjhsj:
MsgBox Err.Description

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DataGrid1_DblClick
            
    End If
    If UCase(DataGrid1.Columns(DataGrid1.Col).DataField) = "ATUALIZAR" Then
        If UCase(Chr(KeyAscii)) = "N" Or UCase(Chr(KeyAscii)) = "S" Then
           MudarColunaAtualizar (IIf(UCase(Chr(KeyAscii)) = "N", "NÃO", "SIM"))
        End If
    End If
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkjfdkfjk
If DataGrid1.Col < 0 Then
DataGrid1.Col = 0
End If
    If PrecoCalculados.Recordset.AbsolutePosition > 0 Then
        itenspreco.RecordSource = "select * from itenstabelapreco where codigoproduto = " & PrecoCalculados.Recordset!CHAVEUNICA & " and codigo=" & TABELAATIVA
        itenspreco.Refresh
    End If
    If UCase(DataGrid1.Columns(DataGrid1.Col).DataField) = "ATUALIZAR" Then
       DataGrid1.ToolTipText = "Pressione (S)IM/(N)ÃO para mudar o campo"
    Else
        DataGrid1.ToolTipText = ""
    End If

Exit Sub
dkjfdkfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skdjaskj
    
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & RetornaCodigoLojaMatriz
    tabeladepreco.Refresh
    If tabeladepreco.Recordset.RecordCount = 0 Then
       MsgBox "Não existe tabela de Preço.", vbCritical
       Unload Me
       Exit Sub
    Else
        
       tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
       TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
       
    End If

    If tipo_calculo = "Nota" Then
        PrecoCalculados.RecordSource = "select * from calculo_preco_venda where numeronota='" & nota & "'"
        PrecoCalculados.Refresh
    Else
        PrecoCalculados.RecordSource = "select * from calculo_preco_venda_pelo_pedido where numeronota='" & nota & "'"
        PrecoCalculados.Refresh
    End If
    
    AtualizarPercLucroVariado
    
    PrecoCalculados.Refresh
    
    precofinal.RecordSource = "select * from precofinal where nota=null"
    precofinal.Refresh
    
    DataGrid1.Refresh
    DataGrid1.SetFocus
    If PrecoCalculados.Recordset.RecordCount > 0 Then
        DataGrid1_RowColChange 1, 1
    End If
    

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
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & RetornaCodigoLojaMatriz
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
            tabeladepreco.Refresh
        End If
        
        DataGrid1.SetFocus
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub AtualizaPrecoDeCusto(nCodigoProduto As Integer, nPrecoCusto As Currency, nIdItemPedido As Integer, nMargemDeLucro As Currency)
On Error GoTo skdjskjk

adoGenerico.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & RetornaCodigoLojaMatriz
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !ultimopreco = Round(nPrecoCusto, 2)
        !margemdelucro = nMargemDeLucro
        .Update
     End If
End With

adoGenerico.RecordSource = "select * from itensped where idunico=" & nIdItemPedido
adoGenerico.Refresh
With adoGenerico.Recordset
     If .RecordCount > 0 Then
        !precocusto = Round(nPrecoCusto, 2) * !Quantidade
        If IsNull(!totalped) Then
           !totalped = !Total
           !precoped = !preco
        End If
        .Update
     End If
End With
Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub AtualizaPrecoProdutos(nCodigoProduto As Long, nPrecoDeCompra As Currency, nPrecoCusto As Currency, nIdItemPedido As Long)
On Error GoTo skdjskjk

adoGenerico.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & RetornaCodigoLojaMatriz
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
        !precocusto = Round(nPrecoCusto, 2) * !Quantidade
        If IsNull(!totalped) Then
           !totalped = !Total
           !precoped = !preco
        End If
        .Update
     End If
End With
Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next

End Sub

Function AtualizarPrecoFinalBaseLucroInformado() As Boolean
On Error GoTo dkjfdkj

With PrecoCalculados.Recordset
      If .RecordCount > 0 Then
         .MoveFirst
        While Not .EOF
                  precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!CHAVEUNICA
                  precofinal.Refresh
                  With precofinal.Recordset
                        
                        .Update
                  End With
                    
                  .MoveNext
        Wend
      End If
End With


Exit Function
dkjfdkj:
MsgBox Err.Description
End Function

Function MudarColunaAtualizar(cValor As String)
On Error GoTo smdnamsn

If PrecoCalculados.Recordset.AbsolutePosition > 0 Then
    nIDRegistroAtual = PrecoCalculados.Recordset!CHAVEUNICA
    precofinal.RecordSource = "select * from precofinal where nota=" & codigoregistrar & " and codigoproduto=" & PrecoCalculados.Recordset!CHAVEUNICA
    precofinal.Refresh
    precofinal.Recordset!ATUALIZAR = cValor
    precofinal.Recordset.Update
    PrecoCalculados.Refresh
    PrecoCalculados.Recordset.Find ("chaveunica=" & nIDRegistroAtual)
    
End If
Exit Function
smdnamsn:
MsgBox Err.Description
End Function
