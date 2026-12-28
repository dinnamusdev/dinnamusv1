VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form Consignacao 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9000
   ClientLeft      =   1755
   ClientTop       =   1365
   ClientWidth     =   12000
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSMask.MaskEdBox vlinformado 
      Height          =   300
      Left            =   5820
      TabIndex        =   61
      Top             =   7995
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox codpg 
      BackColor       =   &H00FFFFFF&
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
      Height          =   285
      Left            =   9855
      TabIndex        =   58
      Top             =   4740
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "Consignacao.frx":0000
      Height          =   2520
      Left            =   6825
      TabIndex        =   53
      Top             =   4740
      Visible         =   0   'False
      Width           =   4485
      _ExtentX        =   7911
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
      Caption         =   "Opções de Pagamento                "
      ColumnCount     =   2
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
         DataField       =   "Descricao"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3390,236
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigocotacao"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   1350
      TabIndex        =   57
      Top             =   570
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Cadastro - < F8 >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4470
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   1305
      Width           =   1635
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigocotacao"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   1365
      TabIndex        =   54
      Top             =   585
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "Consignacao.frx":0015
      Height          =   3825
      Left            =   6120
      TabIndex        =   40
      Top             =   1320
      Visible         =   0   'False
      Width           =   5475
      _ExtentX        =   9657
      _ExtentY        =   6747
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "Listagem de Clientes"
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
            ColumnWidth     =   4860,284
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Consignacao.frx":0029
      Height          =   2445
      Left            =   240
      TabIndex        =   39
      Top             =   1710
      Width           =   11370
      _ExtentX        =   20055
      _ExtentY        =   4313
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Produto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nomecor"
         Caption         =   "Cor"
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
         DataField       =   "codtam"
         Caption         =   "Tam"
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
         DataField       =   "unidade"
         Caption         =   "U.V."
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
         DataField       =   "quantidade"
         Caption         =   "Quant."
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
      BeginProperty Column05 
         DataField       =   "qtdevolve"
         Caption         =   "Qt.Devol."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "total"
         Caption         =   "Total"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4305,26
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   540,284
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1154,835
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Novo - F2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6675
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   8655
      Width           =   1245
   End
   Begin VB.TextBox Cotacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   11115
      TabIndex        =   50
      Top             =   45
      Width           =   750
   End
   Begin VB.TextBox TECLAENTER 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2775
      TabIndex        =   48
      Text            =   "S"
      Top             =   2760
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   2820
      Top             =   2400
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin MSDataListLib.DataCombo dbcombo3 
      Bindings        =   "Consignacao.frx":003D
      DataField       =   "vendedor"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   2025
      TabIndex        =   47
      Top             =   990
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
      Locked          =   -1  'True
      ListField       =   "nome"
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
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   240
      TabIndex        =   34
      Top             =   8010
      Visible         =   0   'False
      Width           =   5550
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "Consignacao.frx":0051
      Height          =   3855
      Left            =   240
      TabIndex        =   41
      Top             =   4140
      Visible         =   0   'False
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   6800
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
         DataField       =   "nome"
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
         DataField       =   "loja"
         Caption         =   "U.V."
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
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3539,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   615,118
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "Consignacao.frx":0066
      Height          =   3135
      Left            =   5775
      TabIndex        =   42
      Top             =   4155
      Visible         =   0   'False
      Width           =   5850
      _ExtentX        =   10319
      _ExtentY        =   5530
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "Consignacao.frx":0083
      Height          =   1800
      Left            =   255
      TabIndex        =   45
      Top             =   6195
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   3175
      _Version        =   393216
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
         DataField       =   "parcela"
         Caption         =   "Parcela"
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
         DataField       =   "Data"
         Caption         =   "Data"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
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
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2505,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2970,142
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "Consignacao.frx":0097
      Height          =   1275
      Left            =   255
      TabIndex        =   44
      Top             =   4590
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codforma"
         Caption         =   "Cod"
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
         DataField       =   "grupoforma"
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
         DataField       =   "dias"
         Caption         =   "(+) Dias"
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
            Format          =   "#,##0.00"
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
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   2865,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column03 
         EndProperty
      EndProperty
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10590
      Top             =   6405
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "buletas.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrinterDriver   =   "Citizen GSX-190"
      PrinterName     =   "Citizen GSX-190"
      PrinterPort     =   "Lpt1"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox consultacliente 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3600
      TabIndex        =   35
      Top             =   2835
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   10425
      Top             =   2970
   End
   Begin VB.TextBox estoque 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2700
      TabIndex        =   33
      Top             =   3000
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Estoque F12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   9405
      Picture         =   "Consignacao.frx":00AB
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   6315
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox dbcombo1 
      DataField       =   "cliente"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6780
      TabIndex        =   31
      Top             =   975
      Width           =   4770
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codcliente"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   2
      Left            =   6105
      TabIndex        =   30
      Top             =   975
      Width           =   660
   End
   Begin VB.TextBox cPermiteDesconto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3015
      TabIndex        =   29
      Text            =   "Text1"
      Top             =   2415
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox Text2 
      DataField       =   "ENTREGA"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2670
      TabIndex        =   28
      Text            =   "Text2"
      Top             =   2985
      Visible         =   0   'False
      Width           =   2580
   End
   Begin VB.CommandButton Command10 
      Caption         =   "<F9>- End.Entrega"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   840
      TabIndex        =   27
      Top             =   2970
      Visible         =   0   'False
      Width           =   1830
   End
   Begin VB.CommandButton Command9 
      Caption         =   " Clientes F8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   8355
      Picture         =   "Consignacao.frx":04ED
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   6480
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.CommandButton Command5 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   7020
      Picture         =   "Consignacao.frx":092F
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   5865
      Width           =   360
   End
   Begin VB.CommandButton Command2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7035
      Picture         =   "Consignacao.frx":0A31
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   4260
      Width           =   345
   End
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10125
      TabIndex        =   18
      Top             =   5535
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command8 
      Caption         =   "<F7>- Lista formas de Pgto "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   255
      TabIndex        =   16
      Top             =   8025
      Width           =   2580
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codvendedor"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   3
      Left            =   1350
      TabIndex        =   7
      Top             =   975
      Width           =   660
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Apagar - F4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   9165
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   8655
      Width           =   1245
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   8415
      TabIndex        =   49
      Top             =   7635
      Width           =   3270
      _ExtentX        =   5768
      _ExtentY        =   1693
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Apaga Item - <F11>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   7470
      TabIndex        =   5
      Top             =   4170
      Width           =   2400
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Gravar - F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7905
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8655
      Width           =   1245
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10410
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   8655
      Width           =   1245
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigoorcamento"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   5
      Left            =   1350
      TabIndex        =   1
      Top             =   585
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   4650
      TabIndex        =   3
      Top             =   75
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "hora"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   6735
      TabIndex        =   11
      Top             =   90
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "hh:mm"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10140
      TabIndex        =   19
      Top             =   5970
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox totalbruto 
      DataField       =   "totalbruto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10095
      TabIndex        =   21
      Top             =   5085
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox DescC 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5400
      TabIndex        =   36
      Text            =   "Text3"
      Top             =   2985
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox DescD 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5445
      TabIndex        =   37
      Text            =   "Text3"
      Top             =   2715
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   4905
      Top             =   2190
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
      RecordSource    =   "select * from itensconsig where codigo is null"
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   3090
      Top             =   4965
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   3960
      Top             =   2910
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from clientes where codigo = null order by nome "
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   3510
      Top             =   2760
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
      RecordSource    =   "select * from dadosconsig where codigo=null"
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
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   0
      Left            =   2535
      TabIndex        =   43
      Top             =   2835
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   345
      Left            =   4260
      Top             =   3420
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
      RecordSource    =   "select * from pagtoconsig where codigo is null"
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   3375
      Top             =   3465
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
      RecordSource    =   "select * from parcorconsig where codigo is null"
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
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4155
      TabIndex        =   46
      Top             =   2445
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   3150
      Top             =   1800
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from vendedor order by nome"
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
   Begin MSAdodcLib.Adodc tabela 
      Height          =   360
      Left            =   3060
      Top             =   1875
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from itensconsig where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   345
      Left            =   2520
      Top             =   2850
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
      RecordSource    =   "select * from dadosconsig where codigo=null"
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
   Begin MSAdodcLib.Adodc data11 
      Height          =   345
      Left            =   2010
      Top             =   2610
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
      RecordSource    =   "select * from [TiposdePagamentos]"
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
   Begin MSAdodcLib.Adodc DadosMov 
      Height          =   360
      Left            =   2970
      Top             =   2790
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from dadosmoviEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMoviEstoque 
      Height          =   360
      Left            =   2475
      Top             =   2715
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from ItensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   360
      Left            =   2235
      Top             =   3000
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   360
      Left            =   2385
      Top             =   3960
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from ARECEBER where codigo=null"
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   360
      Left            =   3090
      Top             =   2460
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin MSAdodcLib.Adodc historico 
      Height          =   360
      Left            =   2715
      Top             =   2775
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from moviSituCH where chaveunica=null"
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   345
      Left            =   2220
      Top             =   2325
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
      RecordSource    =   "select * from cartoes"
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
   Begin MSAdodcLib.Adodc DadosCartao 
      Height          =   345
      Left            =   2580
      Top             =   2745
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
      RecordSource    =   "select * from VendaCartao where idunico=null"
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
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   345
      Left            =   2985
      Top             =   2895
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
      RecordSource    =   "select * from ParcVendaCartao where CodigoId=null"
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   2880
      Top             =   2490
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
      RecordSource    =   "select * from feriados dataferiado=null"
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   2655
      Top             =   2775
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
      RecordSource    =   "select * from TabParcPagto where idunico=null"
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
   Begin VB.TextBox naofaz 
      DataField       =   "codvendedor"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2925
      TabIndex        =   55
      Top             =   2655
      Visible         =   0   'False
      Width           =   660
   End
   Begin MSMask.MaskEdBox vlAreceber 
      Height          =   300
      Left            =   5805
      TabIndex        =   62
      Top             =   8310
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   7995
      Top             =   1800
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
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "Consignacao.frx":0B33
      Height          =   315
      Left            =   9795
      TabIndex        =   63
      Top             =   1365
      Width           =   1770
      _ExtentX        =   3122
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
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   8070
      TabIndex        =   65
      Top             =   2025
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   4170
      Top             =   2955
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   360
      Left            =   3510
      Top             =   2520
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from abrircaixa where codigo=null"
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
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "dataprevdevol"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   6840
      TabIndex        =   66
      Top             =   570
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox4 
      DataField       =   "datadevolucao"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   10125
      TabIndex        =   68
      Top             =   570
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Data Devolução:"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   6
      Left            =   8325
      TabIndex        =   69
      Top             =   615
      Width           =   3090
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Data Prev. da Devolução:"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   3
      Left            =   4125
      TabIndex        =   67
      Top             =   585
      Width           =   3090
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Tabela de Preço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   7710
      TabIndex        =   64
      Top             =   1365
      Width           =   2085
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Saldo A Receber"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4185
      TabIndex        =   60
      Top             =   8340
      Width           =   1620
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Valor Informado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4200
      TabIndex        =   59
      Top             =   8025
      Width           =   1620
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      Caption         =   " <F12> Ler Consignação Nº"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   8070
      TabIndex        =   51
      Top             =   75
      Width           =   3015
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   15
      Top             =   8670
      Width           =   12345
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   9075
      Left            =   11775
      Top             =   495
      Width           =   690
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8445
      Left            =   -840
      Top             =   510
      Width           =   1035
   End
   Begin VB.Label tipodocumento 
      BackStyle       =   0  'Transparent
      Caption         =   "Consignação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   420
      Left            =   195
      TabIndex        =   38
      Top             =   0
      Width           =   3615
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      Caption         =   "Descrição das Parcelas"
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   255
      TabIndex        =   23
      Top             =   5865
      Width           =   7140
   End
   Begin VB.Label Label6 
      BackColor       =   &H00000000&
      Caption         =   "Total Bruto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8760
      TabIndex        =   22
      Top             =   5100
      Width           =   2175
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "Vlr. Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8580
      TabIndex        =   20
      Top             =   5985
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "<F6> % Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8025
      TabIndex        =   17
      Top             =   5550
      Width           =   2520
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Itens Escolhidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   240
      TabIndex        =   15
      Top             =   1380
      Width           =   3255
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente - <F10>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   4680
      TabIndex        =   13
      Top             =   1020
      Width           =   1380
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Index           =   2
      Left            =   6090
      TabIndex        =   12
      Top             =   120
      Width           =   660
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      Height          =   255
      Index           =   4
      Left            =   225
      TabIndex        =   9
      Top             =   1020
      Width           =   1125
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8430
      TabIndex        =   4
      Top             =   7365
      Width           =   3240
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Index           =   1
      Left            =   3930
      TabIndex        =   2
      Top             =   105
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      Height          =   255
      Index           =   0
      Left            =   255
      TabIndex        =   0
      Top             =   615
      Width           =   1815
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   630
      Left            =   -315
      Top             =   -120
      Width           =   12345
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H80000012&
      Caption         =   "Forma de Pagamento"
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   270
      TabIndex        =   14
      Top             =   4290
      Width           =   7125
   End
End
Attribute VB_Name = "Consignacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private saidagrade As Integer
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer

 
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                    Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
 

End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
               'tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Data10.Recordset!CHAVEUNICA & " and loja=" & Form1.lojaAtual.Recordset!Codigo
               'tabeladegrades.Refresh
                
               tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
               tabeladegrades.Refresh
                Gradedeprodutos.Columns(0).Visible = False
                Gradedeprodutos.Columns(1).Visible = False
                Gradedeprodutos.Columns(2).Visible = False
                Gradedeprodutos.Columns(3).Visible = False
                Gradedeprodutos.Columns(4).Width = 1200
                Gradedeprodutos.Columns(5).Width = 1000
                Gradedeprodutos.Columns(6).Width = 1200
               
                Gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                Gradedeprodutos.Columns(6).Alignment = dbgRight
                 Gradedeprodutos.Columns(7).Width = 1200

                
                
                
               
               Exit Sub
erkjek:
               MsgBox Err.Description
               
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

 

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        data11.Recordset.Find ("codigo='" & codpg & "'")
        If Not .EOF Then
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With
End If
Exit Sub
sshsh:
MsgBox Err.Description
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
If KeyCode = 27 Then
    grdDataGrid.Visible = False
    dbgrid1.SetFocus
    codpg.Visible = False
    Exit Sub
End If
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   If data11.Recordset.RecordCount > 0 Then
      data11.Recordset.MoveFirst
   End If
   grdDataGrid.SetFocus
End If


Exit Sub
skjkdfkjdf:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
Command9_Click

End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command11_Click()
        With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .BOF Then
            If .AbsolutePosition + 1 > 0 Then
                 cFeito = !feito
              Else
                 cFeito = "S"
              End If
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
           If .AbsolutePosition + 1 <> 1 Then
           .MovePrevious
           End If
           End If
           Else
              .MoveFirst
           End If
        End If
        End With
End Sub

Private Sub Command11_KeyUp(KeyCode As Integer, Shift As Integer)
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

Private Sub Command12_Click()
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveFirst
                    End If
                 End If
            End With
End Sub

Private Sub Command12_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command13_Click()
With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveLast
                    End If
                 End If
            End With

End Sub

Private Sub Command13_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command14_Click()
 With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .EOF Then
              If .AbsolutePosition + 1 > 0 Then
                 cFeito = !feito
              Else
                 cFeito = "S"
              End If
              
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
            If .RecordCount <> .AbsolutePosition + 1 Then
             .MoveNext
             End If
           End If
           Else
              .MoveLast
           End If
        End If
        End With
End Sub

Private Sub Command14_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd
             If data5.Recordset.AbsolutePosition > 0 Then
                
                
                With data7.Recordset
                     If data7.Recordset.AbsolutePosition > 0 Then
                     .MoveFirst
                     While Not .EOF
                     If !controle = data5.Recordset!controle Then
                        If data7.Recordset!destino = "Cheques Recebidos" Then
                          ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Consignacao.txtFields(0) & "'"
                          ChequesOrc.datPrimaryRs.Refresh
                          If ChequesOrc.datPrimaryRs.Recordset.RecordCount > 0 Then
                           
                             ChequesOrc.datPrimaryRs.Recordset.MoveFirst
                             While Not ChequesOrc.datPrimaryRs.Recordset.EOF
                                   ChequesOrc.datPrimaryRs.Recordset.Delete
                                   ChequesOrc.datPrimaryRs.Recordset.MoveNext
                             Wend
                          End If
                        End If
                        .Delete
                     End If
                     .MoveNext
                     Wend
                     
                     If .RecordCount > 0 Then
                        .MoveFirst
                     End If
                     End If
                End With
                data5.Recordset.Delete
                data5.Recordset.MoveNext
                
             End If
             Exit Sub
sjksjkd:
             MsgBox Err.Description
             
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub Command3_Click()
On Error GoTo skjsdjksd
            If tipodocumento <> "Consignação" Then
               Exit Sub
             End If
            
          
              
                  
                  
                  
                  
                  
                  With data1.Recordset
                        If Len(!idunico) > 0 Then
                          .Delete
                          
                          
                             data1.Refresh

                             If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(txtFields(0))
                                .Update
                                data1.Refresh
                                
                             End If
                      
                        End If
                     ' If .RecordCount = 0 Then
                     '     .AddNew
                     '     !Codigo = txtFields(0)
                     '     .Update
                     '     Data1.Refresh
                     '     .MoveFirst
                     ' End If
                     ' End If
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         
                         totalbruto = totalmov
                         
                         
                         End If
                     End With
            
Exit Sub
skjsdjksd:
MsgBox Err.Description
            
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command4_Click()
        If tipodocumento = "Orçamento" Then
          Cotacao.SetFocus
          Cotacao.SelStart = 0
          Cotacao.SelLength = Len(Cotacao)
        End If
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                 cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
 

End Sub

Private Sub Command5_Click()
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command6_Click()
        MonthView1.Visible = True
        MonthView1.SetFocus
End Sub

Private Sub Command7_Click()
            cadclientes.Show 1
End Sub

Private Sub Command8_Click()
If CCur(totalmov) > 0 Then
            If dbcombo1 = "** Consumidor **" Then
               data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(DESCRICAO)='AVISTA'"
            Else
                data11.RecordSource = "select * from [TiposdePagamentos]"
            End If
            data11.Refresh
  grdDataGrid.Visible = True
   codpg.Visible = True
   codpg.SetFocus
    
    'grdDataGrid.SetFocus
Else
   MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If
End Sub

Private Sub Command9_Click()
            'cNomeCliAtual = dbcombo1
            'nCodCliAtual = Trim(txtFields(2))
            'UltimasCompras.Show 1
            'MsgBox "Pressione qualquer tecla"
            'consultacliente = "teste"
            naofaz = "S"
            cadclientes.codconsulta = txtFields(2)
            cadclientes.Show 1
            
            
            'If nCodCliAtual <> 0 Then
            '   dbcombo1 = cNomeCliAtual
            '
            'End If
            
            
End Sub

Private Sub Command9_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub Data10_Reposition()
             'If tabeladegrades.Recordset.RecordCount > 0 Then
             If data10.Recordset.AbsolutePosition + 1 > 0 Then
           
             End If
             'End If
              naoletecla = 0

End Sub

Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then
    
   datPrimaryRs.RecordSource = "select * from dadosconsig where codigocotacao=" & Val(Cotacao)
   datPrimaryRs.Refresh
   With datPrimaryRs.Recordset
        If .RecordCount = 0 Then
           MsgBox "Remessa de Consignação não cadastrada !!!!!"
           Cotacao = ""
        Else
        dbgrid1.SetFocus
        End If
        
   End With
End If
Exit Sub

errork:
MsgBox Err.Description
End Sub

Private Sub Cotacao_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub Data9_Reposition()
 'GRADEPRODUTOS.RecordSource = "select * from itensgradeproduto where codigo='" & Data9.Recordset!Codigo & "'"
 '              GRADEPRODUTOS.Refresh
End Sub

Private Sub datPrimaryRs_Reposition()
 
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               
                    
                 

               
               data7.RecordSource = "select * from parcorc where codigo='" & txtFields(0) & "'"
               data7.Refresh
               
               data5.RecordSource = "select * from pagtoorc where codigo='" & txtFields(0) & "'"
               data5.Refresh
               With data1.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                                
                             totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                             .MoveNext
                       Wend
                       
                       If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                         If Len(Trim(DescNota)) = 0 Then
                           
                               DescNota = 0
                          
                         End If
                         totalmov = totalmov - DescNota
                       End If
                   Else
                        totalmov = 0
                   End If
               End With
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            

End Sub

 

Private Sub dbcombo1_GotFocus()
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(txtFields(3))) = 0 Then
                  MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                  txtFields(3).SetFocus
               End If
            End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)

   
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
          On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                     dbgrid1.Refresh
                     
                     dbcombo1 = data4.Recordset!Nome
                     txtFields(2) = data4.Recordset!Codigo
                     dbgrid4.Visible = False
                     
            
                     dbgrid1.SetFocus
                     
                      SendKeys "{home}" + "{right}" + "{left}"
                  End If
               Else
                  If Len(Trim(dbcombo1)) = 0 Then
                     dbcombo1 = "** Consumidor **"
                     txtFields(2) = 0
                     dbgrid1.SetFocus
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                     
                  Else
                     dbgrid1.SetFocus
                     dbgrid1.Col = 0
                     SendKeys "{right}" + "{left}"
                  End If
               End If
               
            
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errodbcombo1keyup
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If Len(Trim(dbcombo1)) = 1 Then
   data4.Refresh
End If
            If KeyCode > 40 Then
               
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               'With data4.Recordset
                  
                   data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' ORDER BY NOME"
                   data4.Refresh
                   
                   '.Find ("nome LIKE '" & dbcombo1 & "*'")
                   'If .EOF Then
                   '   MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   'End If
               'End With
              
               
               
            End If
            If KeyCode = vbKeyDown Then
               dbgrid4.SetFocus
            
            End If
            Exit Sub
            
errodbcombo1keyup:
            MsgBox Err.Description

End Sub

Private Sub DBCombo1_LostFocus()
    
   'If Len(DBCombo1) > 0 Then
   '            Data4.Recordset.FindFirst ("nome='" & DBCombo1 & "'")
   ''            If Data4.Recordset.NoMatch Then
   '               MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
   '            Else
   '               txtFields(2) = Data4.Recordset!codigo
   '            End If
   '         End If
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(3).SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            
            If Len(dbcombo2) > 0 Then
               data2.Recordset.FindFirst ("nome='" & dbcombo2 & "'")
               If data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(1) = data2.Recordset!sigla
               End If
            End If
           
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  dbgrid1.SetFocus
               Else
                  txtFields(2).SetFocus
                  txtFields(2).SelLength = Len(txtFields(2))
               End If
            End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub DBCombo3_LostFocus()
            
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(3) = data3.Recordset!Codigo
               End If
            End If
           
End Sub

 
Private Sub DBGrid1_Click()
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)
If DataError = 16389 Then
   Response = 0
End If


End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
With data1.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !Codigo = Val(txtFields(0))
        .Update
        .MoveFirst
     End If
End With

Exit Sub

kjdjkdkj:
MsgBox Err.Description

End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
'On Error GoTo errocampo
            If tipodocumento = "Baixa Consignação" Then
              
            
               If dbgrid1.Col <> 5 Then
                  
                  If KeyAscii >= 32 Then
                     KeyAscii = 0
                     Exit Sub
                  End If
               End If
               If KeyAscii = 13 Then
                  If dbgrid1.Col = 0 Then
                      SendKeys "{right}"
                      Exit Sub
                  End If
               End If
               
            End If
            If KeyAscii = 27 Then
               KeyAscii = 0
               cmdClose_Click
               Exit Sub
            End If
            
            If (dbgrid1.Col >= 5) And KeyAscii = 13 Then
               
               'With data1.Recordset
           '
           '   '          If dbgrid1.Col = 6 Then
              '          If Not IsNull(!precooriginal) Then
              '             nPrecoProduto = !precooriginal
              '             nTotalSemDesconto = nPrecoProduto * !Quantidade
              '             nPerc = !descp / 100
               '            nDesconto = Round(nTotalSemDesconto * nPerc, 2)
               '            !descv = nDesconto
               '            !total = nDesconto
               '            .Update
               '         End If
               '         End If
            '            If dbgrid1.Col >= 5 Then
            '                  'nPrecoProduto = !precooriginal
                              ''nTotalSemDesconto = nPrecoProduto * !Quantidade
                              'nPercv = Round((100 * !descv) / nTotalSemDesconto, 2)
               
                             '!descp = nPercv
             '                If tipodocumento = "Baixa Consignação" Then
             '                   data1.Recordset!total = ((data1.Recordset!Quantidade) - (data1.Recordset!Qtdevolve)) * data1.Recordset!preco ' - IIf(IsNull(!descv), 0, !descv)
             '                Else
             '                   data1.Recordset!total = (data1.Recordset!Quantidade * data1.Recordset!preco) ' - IIf(IsNull(!descv), 0, !descv)
             '                End If
             '                data1.Recordset.Update
             '                Exit Sub
              '          End If
                   
              ' End With
            
            End If
            
            
            
            If dbgrid1.Col = 3 And KeyAscii = 13 Then
               
               'tabeladegrades.RecordSource = "select * from itensgradeproduto"
               'tabeladegrades.Refresh
               'tabeladegrades.Recordset.FindFirst ("REFERENCIA='" & data1.Recordset!ref & "'")
               
             
               'data1.UpdateRecord
               'If tabeladegrades.Recordset!estoqueinicial < data1.Recordset!Quantidade Then
               '   MsgBox "Quantidade em estoque insuficiente para transação", vbCritical, "Orçamento"
               '   data1.Recordset.Edit
               '   data1.Recordset!Quantidade = 0
               '   data1.Recordset.Update
              '
              '    Exit Sub
              ' Else
              '    SendKeys "{RIGHT}"
              ' End If
            End If
            
            If dbgrid1.Col >= 5 And KeyAscii = 13 Then
               
               
               nPrecoOriginal = data1.Recordset!precooriginal
               nPrecoAtual = data1.Recordset!Preco
               'If nPrecoAtual < nPrecoOriginal Then
               '   MsgBox "Preço de Venda não pode ser inferior ao do Cadastro", vbCritical, "Orçamento"
               '
               '   Data1.Recordset!preco = nPrecoOriginal
               '   Data1.Recordset.Update
               'Else
                           With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                             .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
               
               
                  If data1.Recordset.AbsolutePosition + 1 > 0 Then
                     If tipodocumento = "Baixa Consignação" Then
                        If data1.Recordset!qtdevolve > data1.Recordset!quantidade Then
                           MsgBox "Quantidade Superior a retirada", vbInformation
                           SendKeys "{0}" + "{enter}"
                           Exit Sub
                        Else
                           data1.Recordset!Total = ((data1.Recordset!quantidade) - (data1.Recordset!qtdevolve)) * data1.Recordset!Preco ' - IIf(IsNull(!descv), 0, !descv)
                        End If
                     Else
                        data1.Recordset!Total = (data1.Recordset!quantidade * data1.Recordset!Preco) ' - IIf(IsNull(!descv), 0, !descv)
                     End If
                     'data1.Recordset!total = data1.Recordset!Quantidade * data1.Recordset!preco
                     data1.Recordset.Update
                  End If
               
                    tabela.RecordSource = "Select * from itensconsig where codigo=" & Val(txtFields(0))
                    tabela.Refresh
                    
                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         totalbruto = totalmov
                         End If
                     End With
                      
                     
                     
                  'SendKeys "{left}" & "{left}" & "{left}" & "{left}" + "{down}"
               'End If
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 0) Then
              
                        
              
               
               'If data1.Recordset.AbsolutePosition + 1 = 0 Then
               '   data1.Recordset.MoveLast
               'End If
               
               
            
              
               cCodBarra = data1.Recordset!descricao
                          With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                           
                           
                          
                           If IsNull(data1.Recordset!descricao) Then
                              SendKeys "{right}"
                              Exit Sub
                           End If
                           If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              SendKeys "{right}"
                              Exit Sub
                           End If
               ' Procura pelo codigo de barra interno
                          
               
   
                          If Trim(data1.Recordset!descricao) Like "*#*" Then
                             
                             
                         
                                
                         
                                nCodProduto = 0
                                
                                
                                'tabeladegrades.RecordSource = "select * from itensgradeproduto WHERE REFERENCIA ='" & Data1.Recordset!Descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                'tabeladegrades.Refresh
                                 
                                
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                If tabeladegrades.Recordset.RecordCount > 0 Then
                                   nCodProduto = tabeladegrades.Recordset!Codigo
                                Else
                                   If tabeladegrades.Recordset.RecordCount = 0 Then
                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE CODBARRAINT ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                     tabeladegrades.Refresh
                                       
                                      If tabeladegrades.Recordset.RecordCount > 0 Then
                                         nCodProduto = tabeladegrades.Recordset!Codigo
                                      Else
                                         If tabeladegrades.Recordset.RecordCount = 0 Then
                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                            tabeladegrades.Refresh
                                            
                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                               nCodProduto = tabeladegrades.Recordset!Codigo
                                            Else
                                               If tabeladegrades.Recordset.RecordCount = 0 Then
                                                  If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                  
                                                   '  data10.RecordSource = "select * from cadproduto where codigo=null"
                                                   '  data10.Refresh
                                                     
                                                     data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(data1.Recordset!descricao) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                                     data10.Refresh
                                                     With data10.Recordset
                                                         If .RecordCount = 0 Then
                                                            MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                                            Exit Sub
                                                          End If
                                                          
                                                          tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                          tabeladegrades.Refresh
                                                          
                                                          Gradedeprodutos.Columns(0).Visible = False
                                                          Gradedeprodutos.Columns(1).Visible = False
                                                          Gradedeprodutos.Columns(2).Visible = False
                                                          Gradedeprodutos.Columns(3).Visible = False
                                                          Gradedeprodutos.Columns(4).Width = 1200
                                                          Gradedeprodutos.Columns(5).Width = 1000
                                                          Gradedeprodutos.Columns(6).Width = 1200
                                                          Gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                                                          Gradedeprodutos.Columns(6).Alignment = dbgRight
                                                          Gradedeprodutos.Columns(7).Width = 1200
                                                          
                                                          Gradedeprodutos.Visible = True
                                                          Gradedeprodutos.SetFocus
                                                          Gradedeprodutos.Caption = "<< " & !Nome & " >>"
                                                          TECLAENTER = "N"
                                                           SendKeys "{DOWN}"
                                                           Exit Sub
                                                        End With
                                                     Else
                                                         MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                                         Exit Sub
                                                     End If
                                                  End If
                                               End If
                                         Else
                                         
                                         End If
                                       End If
                                   End If
                               
                                End If
                                
                                      
                                      
                                      
                                      'ccodcorp = tabeladegrades.Recordset!codicorprod
                                      cnomecorp = tabeladegrades.Recordset!COR
                                      ccodtamp = tabeladegrades.Recordset!Tamanho
                                      ncodChaveid = tabeladegrades.Recordset!CHAVEUNICA
                                      
                                         
                                      
                                      nprecop = tabeladegrades.Recordset!venda
                                      nprecooriginalp = tabeladegrades.Recordset!venda
                                      crefp = tabeladegrades.Recordset!codbarraint
                                      ntotalp = tabeladegrades.Recordset!venda
                                      
                                      data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & nCodProduto '& " and and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                      data10.Refresh
                                      data10.Recordset.MoveFirst
                                      
                                      'If EmpresaAtiva.Recordset!tipoali = 1 Then
                                      '   cicmsp = data10.Recordset!ICMS & "00"
                                      'Else
                                      '   cicmsp = data10.Recordset!codaliquota
                                      'End If
                                      
                                      
                                      If Not IsNull(data10.Recordset!Unidade) Then
                                         nunidadep = data10.Recordset!Unidade
                                      End If
                                      
                            
                                
                                 'If tabeladegrades.Recordset!estoqueinici <= 0 Then
                                    'MsgBox "Estoque zerado . Produto nao pode ser vendido"
                                    
                                    'data1.Recordset.MovePrevious
                                    'Exit Sub
                                 'End If
                           
                                 With data1.Recordset
                                      'data10.Refresh
                                      'data10.Recordset.MoveFirst
                                      'data10.Recordset.Find ("codigo=" & nCodProduto)
                                      'data10.RecordSource = "select * from cadproduto where chaveunica=" & nCodProduto
                                      'data10.Refresh
                                      .Update
                                      
                                      !codprod = ncodChaveid
                                      !descricao = data10.Recordset!Nome '& " " & IIf(IsNull(cnomecorp), "", cnomecorp) & "  " & IIf(IsNull(ccodtamp), "", ccodtamp)
                                     
                                      
                                      !codcor = ccodcorp
                                      !nomecor = cnomecorp
                                      !codtam = ccodtamp
                                      
                                      !Preco = nprecop
                                      !precooriginal = nprecooriginalp
                                      !ref = crefp
                                       
                                      
                                      'If EmpresaAtiva.Recordset!tipoali = 1 Then
                                      '   !ICMS = cicmsp
                                      'Else
                                      '   !ICMS = cicmsp
                                      'End If
                                      
                                      !quantidade = 1
                                      If Not IsNull(cunidadep) Then
                                         !Unidade = cunidadep
                                      End If
                                      !Total = ntotalp
                                      data1.Recordset.Update
                                      
                                      
                                      
                                      'DBGrid1.Col = 5
                                      SendKeys "{right}" + "{right}"
                                 End With
                             
                          Else
                              'SeleProdOrc.RecordsetType = 1
                              'SeleOrcProd.datPrimaryRs.Recordset.Index = "innompr"
                              'SeleOrcProd.datPrimaryRs.Recordset.Seek ">=", Data1.Recordset!Descricao
                         
                              KeyAscii = 0
                              estoque = "S"
                              DBGRID5.Visible = True
                              Text1.Visible = True
                              Text1 = Consignacao.data1.Recordset!descricao
                             
                              data10.RecordSource = "select codigo,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                              data10.Refresh

                              Gradedeprodutos.Visible = True
                              NumRegSele = 0
                              
                              Text1.SetFocus
                              
                              SendKeys "{end}"
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                Gradedeprodutos.Columns(0).Visible = False
                                Gradedeprodutos.Columns(1).Visible = False
                                Gradedeprodutos.Columns(2).Visible = False
                                Gradedeprodutos.Columns(3).Visible = False
                                Gradedeprodutos.Columns(4).Width = 1200
                                Gradedeprodutos.Columns(5).Width = 1000
                                Gradedeprodutos.Columns(6).Width = 1200
                                Gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                                Gradedeprodutos.Columns(6).Alignment = dbgRight
                                Gradedeprodutos.Columns(7).Width = 1200

                          End If
                    
               End If
               If KeyAscii = 13 Then
                 If dbgrid1.Col > 6 Then
                        If IsNull(data1.Recordset!descricao) Then
                              
                            SendKeys "{home}"
                            Exit Sub
                        End If
                        If Len(Trim(data1.Recordset!descricao)) = 0 Then
                            MsgBox data1.Recordset.RecordCount
                            data1.Recordset.Delete
                            data1.Recordset.MoveNext
                            Exit Sub
                        End If
                        
                        
                        SendKeys "{home}" + "{down}"
                     ElseIf dbgrid1.Col > 0 Then
                          
                        If tipodocumento = "Baixa Consignação" And Len(Trim(data1.Recordset!descricao)) > 0 Then
                           SendKeys "{down}"
                        Else
                           SendKeys "{right}"
                        End If
                     End If
                End If
Exit Sub

errocampo:
  MsgBox Err.Description
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
End If
 
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF11 Then
                  
                    Command3_Click
                   
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Consignação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Consignação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Consignação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Consignação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Consignação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Consignação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Consignação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   
            End If
Else
   naoletecla = 0
End If



                   
 
           
             'if KeyCode = 13 Then
             '   If dbgrid1.Col = 5 Then
             '      tabeladegrades.RecordSource = "select * from itensgradeproduto"
             '      tabeladegrades.Refresh
            '       tabeladegrades.Recordset.Find ("REFERENCIA='" & data1.Recordset!ref & "'")
             '      data1.Recordset.Update
           '        If tabeladegrades.Recordset!estoqueinicial < data1.Recordset!Quantidade Then
           '           MsgBox "Quantidade em estoque insuficiente para transação", vbCritical, "Orçamento"
           '
            '          data1.Recordset!Quantidade = 0
            '          data1.Recordset.Update
            '          Exit Sub
            '       Else
            '        '  SendKeys "{RIGHT}"
            '       End If
            '    End If
              If KeyCode = 13 Then
               With data1.Recordset
                    If dbgrid1.Col >= 2 Then
                    If .AbsolutePosition + 1 > 0 Then
                        
                        If Not IsNull(!quantidade) And Not IsNull(!Preco) Then
                           If tipodocumento = "Baixa Consignação" Then
                              data1.Recordset!Total = ((data1.Recordset!quantidade) - (data1.Recordset!qtdevolve)) * data1.Recordset!Preco ' - IIf(IsNull(!descv), 0, !descv)
                           Else
                              data1.Recordset!Total = (data1.Recordset!quantidade * data1.Recordset!Preco) ' - IIf(IsNull(!descv), 0, !descv)
                           End If
                        
                          .Update
                        End If
                    End If
                    
                    End If
               End With
            End If
            '

                    tabela.RecordSource = "Select * from itensconsig where codigo=" & Val(txtFields(0))
                    tabela.Refresh
            
                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                        totalbruto = totalmov
                         End If
                    End With
                         
           '              data4.Refresh
           '              If data4.Recordset.RecordCount = 0 Then
            '                Exit Sub
             '            End If
             '            data4.Recordset.MoveFirst
             '
             '            data4.Recordset.Find ("codigo='" & txtFields(2) & "'")
             '            If Not data4.Recordset.EOF Then
             '               nSalarioAtual = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
              '              If Val(totalmov) > nSalarioAtual Then
              '                 MsgBox "Ultrapassou o limite de compra"
               '                data1.Recordset.Delete
                '               If .AbsolutePosition + 1 > 0 Then
                '                  .Edit
                '                  !Total = !Quantidade * !preco
                '               End If
                '               data1.Recordset.Update
                '
                '               tabela.RecordSource = "Select * from itensorc where codigo='" & txtFields(0) & "'"
                '               tabela.Refresh
                '               totalmov = 0
                '               With tabela.Recordset
                '                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                 '                      .MoveFirst
                 '                      While Not .EOF
                 '                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                 '                               .MoveNext
                 '                      Wend
                '                       totalbruto = totalmov
                 '                   End If
                '
                  '              End With
                  '          End If
                  '
                  '        End If
                  '    End With
              ' End With
              ' End If
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
Else
   MsgBox Err.Number & " - " & Err.Description
End If

End Sub

Private Sub DBGrid1_OnAddNew()
        data1.Recordset!Codigo = txtFields(0)
End Sub

Private Sub DBGrid2_GotFocus()
 If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

 
Private Sub DBGrid2_OnAddNew()
 data7.Recordset!Codigo = txtFields(0)
End Sub

Private Sub DBGrid3_dblClick()
            If data5.Recordset.AbsolutePosition > 0 Then
               
               If data5.Recordset!destino = "Cheques Recebidos" Then
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
            
End Sub

Private Sub DBGrid3_GotFocus()
'On Error GoTo EOROIRK
' If DatPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
'            If Len(Trim(txtFields(3))) = 0 Then
'               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
'               txtFields(3).SetFocus
'            Else
'                If CCur(totalmov) = 0 Then
'                   MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
'                   dbgrid1.SetFocus
'                End If
'            End If
'
'            End If
'            Exit Sub
'EOROIRK:
'            MsgBox Err.Description

End Sub
 
Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
            On Error GoTo msgErroGrades
            If KeyAscii = 13 Then
               If dbgrid3.Col < 3 Then
                  SendKeys "{right}"
               Else
                  SendKeys "{home}" + "{down}"
               End If
            End If
              If KeyAscii = 13 And dbgrid3.Col = 3 Then
                     
                    ntotalavista = 0
                    data5.Recordset.Update
                    data5.Recordset.Requery
                    If data5.Recordset.RecordCount > 0 Then
                       data5.Recordset.MoveLast
                    End If
                 
                    
                    If data5.Recordset.AbsolutePosition + 1 > 0 Then
                       nDias = data5.Recordset!dias
                    Else
                       nDias = 0
                    End If
                    If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
                       Exit Sub
                    End If
                    data7.Recordset.MoveFirst
                    data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                    If data7.Recordset.EOF Then
                    If data7.Recordset.RecordCount > 0 Then
                        data7.Recordset.MoveLast
                        nParc = data7.Recordset!parcela + 1
               
                    Else
                        nParc = 1
                    End If
                    Else
                       nParc = data7.Recordset!parcela
                    End If
                    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                    tabparcelas.Refresh
                    
                    While Not tabparcelas.Recordset.EOF
                   
                      With data7.Recordset
                           .MoveFirst
                            data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                             cTipoDoc = !tipodoc
                             cDestino = !destino
                             If .EOF Then
                               .AddNew
                               
                             Else
                                .Delete
                                .AddNew
                             
                             End If
                             nValorParcelado = data5.Recordset!VALOR
                             
                             nDias = Val(tabparcelas.Recordset!dias)
                             If nDias = 0 Then
                                nDias = data5.Recordset!dias
                             End If
                             nPerc = tabparcelas.Recordset!percentual
                             
                             !Codigo = Consignacao.txtFields(0)
                             !parcela = nParc
                             
                             !Data = DateAdd("d", Val(nDias), Consignacao.MaskEdBox1)
                             
                             !VALOR = nValorParcelado * Val(nPerc) / 100
                             !tipodoc = cTipoDoc
                             !destino = cDestino
                             
                             '!valor = Data5.Recordset!valor
                             !controle = data5.Recordset!controle
                             nParc = nParc + 1
                             data7.Recordset.Update
                        End With
                        tabparcelas.Recordset.MoveNext
                     Wend
                  End If
             
            If KeyAscii = 13 And dbgrid3.Col = 0 Then
               
               With ConsPagamentos.datPrimaryRs.Recordset
                    
                    data5.Recordset.Update
                   
                   
                    
                    
                    If Not IsNull(data5.Recordset!controle) Then
                      
                    End If
                    ntotalavista = 0
                    
                    If data5.Recordset.RecordCount > 0 Then
                       
                       
                       data5.Recordset.MoveFirst
                    While Not data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!VALOR), 0, data5.Recordset!VALOR)
                          
                          data5.Recordset.MoveNext
                    Wend
                      .MoveLast
               
                    
                    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                       data5.Recordset.MoveLast
                     End If
                     
                     .MoveFirst
                    .Find ("codigo='" & data5.Recordset!codforma & "'")
                
                    If .EOF Then
                       MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                       
                       data5.Recordset!forma = " "
                       data5.Recordset!dias = 0
                       data5.Recordset.Update
                    Else
                       data11.Recordset.Find ("codigo='" & data5.Recordset!codforma & "'")
                       grdDataGrid.Visible = True
                       SendKeys "{enter}"
                       grdDataGrid.Visible = False
                       Exit Sub
                       
                       data5.Recordset!grupoforma = !descricao
                       data5.Recordset!forma = !grupoforma
                       data5.Recordset!dias = 0
                       data5.Recordset!VALOR = totalmov - ntotalavista
                       data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                       data5.Recordset!controle = cControle
                       data5.Recordset.Update
                       ConsPagamentos.tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                       ConsPagamentos.tabparcelas.Refresh
                       nValorParcelado = totalmov - ntotalavista
                       If data7.Recordset.RecordCount > 0 Then
                          data7.Recordset.MoveLast
                          nParc = data7.Recordset!parcela + 1
                       Else
                          nParc = 1
                       End If

                       cFoiCheque = IIf(IsNull(ConsPagamentos.datPrimaryRs.Recordset!utilizacheque) = True, "N", ConsPagamentos.datPrimaryRs.Recordset!utilizacheque)
                       With ConsPagamentos.tabparcelas.Recordset
                            If .RecordCount > 0 Then
                               ConsPagamentos.tabparcelas.Recordset.MoveFirst
                               While Not .EOF
                                   'f SemTemPrazoDefinido() = True Then
                                       nDias = Val(!dias)
                                   
                                       nPerc = !percentual
                                       cTipo = "" ' Duplicata normal
                                       If IsNull(ConsPagamentos.datPrimaryRs.Recordset!contaclient) = False Then
                                          If ConsPagamentos.datPrimaryRs.Recordset!contaclient = "S" Then
                                              cTipo = "CC"
                                          End If
                                       End If
                                       If IsNull(ConsPagamentos.datPrimaryRs.Recordset!utilizacheque) = False Then
                                          If ConsPagamentos.datPrimaryRs.Recordset!utilizacheque = "S" Then
                                              cTipo = "CH"
                                          End If
                                       End If
                                        
                                     
                                        
                                        With data7.Recordset
                                            .AddNew
                                            
                                            
                                            !Codigo = Consignacao.txtFields(0)
                                            !parcela = nParc
                                            !Data = DateAdd("d", Val(nDias), Consignacao.MaskEdBox1)
                                            !VALOR = nValorParcelado * Val(nPerc) / 100
                                            !controle = data5.Recordset!controle
                                            !tipo = cTipo
                                            data7.Recordset.Update
                                        End With
                                     
                                     If cTipo = "CH" Then
                                           cFoiCheque = "S"
                                           ChequesOrc.datPrimaryRs.Recordset.AddNew
                                           
                                           ChequesOrc.datPrimaryRs.Recordset!orc = Consignacao.txtFields(0)
                                           ChequesOrc.datPrimaryRs.Recordset!parcela = nParc
                                           ChequesOrc.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), Consignacao.MaskEdBox1)
                                           ChequesOrc.datPrimaryRs.Recordset!emissao = Date
                                           ChequesOrc.datPrimaryRs.Recordset!VALOR = nValorParcelado * Val(nPerc) / 100
                                           ChequesOrc.datPrimaryRs.Recordset.Update
                                        
                                         
                                     End If
                                     'End If
                                     .MoveNext
                                     nParc = nParc + 1
                               Wend
                               If cFoiCheque = "S" Then
                                  ChequesOrc.Show 1
                               End If
                            End If
                       End With
                       
                       End If
                    End If
               End With
            End If
            Exit Sub
msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   'Data5.Recordset.MoveLast
   'Data5.UpdateRecord

End If

End Sub

Private Sub DBGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error GoTo ekrkjrjk
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If KeyCode = 13 Then
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    nvlinf = nvlinf + !VALOR
                    .MoveNext
           Wend
           vlinformado = nvlinf
           vlAreceber = CCur(totalmov) - nvlinf
        End If
   End With
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description
End Sub

Private Sub DBGrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErroGrid4_Keyup
            If KeyCode = vbKeyF10 Then
               dbcombo1.SetFocus
               dbcombo1.SelLength = Len(dbcombo1)
               Exit Sub
            End If

            If KeyCode > 40 Then
               
               dbcombo1 = dbcombo1 & IIf(KeyCode = 190, ".", Chr(KeyCode))
               SendKeys "{end}"
               dbcombo1.SetFocus
               With data4.Recordset
                   .Find ("nome LIKE '" & dbcombo1 & "*'")
                   If .EOF Then
                      MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   End If
               End With
            End If
            If KeyCode = 8 Then
               dbcombo1.SetFocus
               SendKeys "{backspace}"
            End If
            If KeyCode = 13 Then
               If Not IsNull(data4.Recordset!Nome) Then
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)

                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                     datPrimaryRs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbcombo1 = data4.Recordset!Nome
                     txtFields(2) = data4.Recordset!Codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     dbgrid1.SetFocus
                     SendKeys "{HOME}"
                     SendKeys "{right}" + "{left}"

                  End If
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
            Exit Sub
            
ErroGrid4_Keyup:
            MsgBox Err.Description
End Sub

Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
   
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 If KeyCode = vbKeyRight Then
    
    If DBGRID5.Col = 2 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
        
       Gradedeprodutos.SetFocus
    End If
End If
 If KeyCode = 13 And saidagrade = 0 Then
    Text1_KeyPress (13)
    Exit Sub
 Else
    saidagrade = 0
 End If
            
 If KeyCode = 27 And saidagrade = 0 Then
     
     
     DBGRID5.Visible = False
     Text1.Visible = False
     Gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 Else
     saidagrade = 0
 End If
 
End Sub

Private Sub DescNota_GotFocus()
  If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 DescNota.SelLength = Len(DescNota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
End Sub

Private Sub DescNota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Orçamento" Then
                  If dbcombo1 = "** Consumidor **" Then
                      cmdUpdate.SetFocus
                  Else
                      dbgrid3.SetFocus
                  End If
               Else
                 cmdUpdate.SetFocus
                  
               End If
            End If
End Sub

Private Sub DescNota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto
            If data1.Recordset.RecordCount > 0 Then
            If Len(totalbruto) = 0 Then
               totalbruto = 0
            Else
               totalbruto = CCur(totalbruto)
            End If
            If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
               nPercDesconto = (100 * CCur(DescNota)) / totalbruto
            Else
               Exit Sub
            End If
            
            
            cPermiteDesconto = "S"
            'If nPercDesconto > 10 Then
            '   senhadesconto.Show 1
            'End If
            'If cPermiteDesconto = "N" Then
            '   DescNota = 0
            '   Exit Sub
            'End If
            If cPermiteDesconto = "S" Then
               totalmov = totalbruto - DescNota
               
               With data7.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               With data5.Recordset
                    
                    
                    
                    
                      If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               
            End If
            End If
            
            Exit Sub
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "consignacao"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If

End Sub

Private Sub Form_Activate()
If tipodocumento = "Consignação" Then
   nRet = VerificaAcesso("Remessa")
Else
   nRet = VerificaAcesso("BaixaRemessa")
End If

            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

abrir.RecordSource = "select * from abrircaixa where data='" & Format(Date, "m/d/yy") & "' and confirmado='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
abrir.Refresh
If abrir.Recordset.RecordCount = 0 Then
    MsgBox "Caixa do dia ainda não esta aberto", vbCritical
    Unload Me
    Exit Sub
End If

On Error GoTo ErroBloqueio
If naofaz = "S" Then
   naofaz = ""
   Exit Sub
End If
If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
   tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
   tabelaativa = tabeladepreco.Recordset!CHAVEUNICA
   
End If

If tipodocumento = "Consignação" Then



    Label4.Visible = False
    Label7.Visible = False
    dbgrid3.Visible = False
    dbgrid2.Visible = False
    Command2.Visible = False
    Command5.Visible = False
    Command8.Visible = False
    Label8.Visible = False
    Text2.Visible = False
    Cotacao.Visible = False
    Command10.Visible = False
    txtFields(1).Visible = True
    Label9.Visible = False
    Label10.Visible = False
    vlinformado.Visible = False
    vlAreceber.Visible = False
    
    txtFields(5).Visible = False

    txtFields(4).Visible = False
    dbgrid1.Columns(5).Visible = False
    
ElseIf tipodocumento = "Orçamento" Then
    txtFields(5).Visible = True
    txtFields(1).Visible = False
    txtFields(4).Visible = False
ElseIf tipodocumento = "Baixa Consignação" Then
        txtFields(5).Visible = False
        txtFields(4).Visible = True
        txtFields(1).Visible = False
       
End If

  

  
  With datPrimaryRs.Recordset
                 datPrimaryRs.RecordSource = "select * from dadosconsig where codigo=null"
                 datPrimaryRs.Refresh
                 
                 'If .RecordCount > 0 Then
                 '   .MoveLast4
                 '   nCodseq = !Codigo + 1
                 'Else
                 '   nCodseq = 1
                 'End If

                 .AddNew

                 
                 
                 !feito = "N"
                 !Data = Date
                 !Hora = str(Time)
                 !codmov = "2"
                 !Loja = Form1.lojaAtual.Recordset!Codigo
                 !nomemov = "Saída por Venda"
                 !tipomov = "S"
                 !codcliente = 0
                 !cliente = "** Consumidor **"
                 .Update
                 txtFields(5) = !Codigo
                 
                 .Requery
                
                 
            End With
            If tipodocumento = "Consignação" Then
               MaskEdBox3.SetFocus
            Else
               txtFields(3).SetFocus
            End If
            
            datPrimaryRs.RecordSource = "select * from dadosconsig where codigo=" & Val(txtFields(5))
            datPrimaryRs.Refresh
            
  
 
 data7.RecordSource = "select * from parcorconsig where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
 data7.Refresh
     
        data1.RecordSource = "select * from Itensconsig where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
        data1.Refresh
               
                 With data1.Recordset
                    If .AbsolutePosition + 1 > 0 Then
                   .MoveFirst
                      totalmov = 0
                   While Not .EOF
                            
                         totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                         .MoveNext
                   Wend
                   
                   If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                      If Len(Trim(DescNota)) = 0 Then
                         DescNota = 0
                      End If
              
                      totalmov = totalmov - DescNota
                   End If
                   End If
               End With
               
               
           
               
               
data5.RecordSource = "select * from pagtoconsig where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data5.Refresh
'With EmpresaAtiva.Recordset
'If .RecordCount > 0 Then
'   .MoveFirst
'   If !ativagrade = "N" Then
   
 '  End If
'End If
'End With

If tipodocumento = "Venda" Then
        If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
           Set CTV3 = CreateObject("CTV3.PosDLLCorisco")
           Dim cMens  As String
           Dim status As String
           cStatus = CTV3.abrecomunicacao("2", "19200,n,8,1", "OFF", "400", cMens)
           cStatus = CTV3.AbrirECF(cMens)
        End If
End If
 
Exit Sub

ErroBloqueio:
     
  MsgBox Err.Description
    
    
   

End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio

If datPrimaryRs.Recordset.RecordCount > 0 Then
   If Len(txtFields(3)) = 0 Then
     'MsgBox "Informe o VENDEDOR", vbCritical, "Orçamento"
     'Exit Sub
   End If
  'If Data5.Recordset.RecordCount = 0 And datPrimaryRs.Recordset.RecordCount > 0 Then
  '   MsgBox "É necessário FECHAR A FATURA antes de criar outra", vbCritical, "Vendas"
  '   Exit Sub
  'End If
End If
   
With datPrimaryRs.Recordset
                 datPrimaryRs.RecordSource = "select * from dadosconsig where codigo=null"
                 datPrimaryRs.Refresh
                 
                 'If .RecordCount > 0 Then
                 '   .MoveLast4
                 '   nCodseq = !Codigo + 1
                 'Else
                 '   nCodseq = 1
                 'End If

                 .AddNew

                 
                 
                 !feito = "N"
                 !Data = Date
                 !Hora = str(Time)
                 !codmov = "2"
                 !Loja = Form1.lojaAtual.Recordset!Codigo
                 !nomemov = "Saída por Venda"
                 !tipomov = "S"
                 !codcliente = 0
                 !cliente = "** Consumidor **"
                 .Update
                 txtFields(5) = !Codigo
                 
                 .Requery
                  txtFields(3).SetFocus
                 
            End With
            datPrimaryRs.RecordSource = "select * from dadosconsig where codigo=" & Val(txtFields(5))
            datPrimaryRs.Refresh
            
  
 
 'Data7.RecordSource = "select * from parcorc where codigo='" & txtFields(0) & "'"
 'Data7.Refresh
     
        data1.RecordSource = "select * from Itensconsig where codigo=" & Val(txtFields(0)) & " ORDER BY IDUNICO"
        data1.Refresh
        
               totalmov = 0
               
                 

Exit Sub

ErroBloqueio:
    MsgBox Err.Description
 
 End Sub

Private Sub cmdDelete_Click()
  'On Error GoTo DeleteErr

With datPrimaryRs.Recordset
        
 If .RecordCount > 0 And .AbsolutePosition > 0 Then

 nRet = MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo)
 If nRet = 6 Then
    
   datPrimaryRs.Refresh
    .Delete
    
  datPrimaryRs.Refresh
  
  
  
  
  cmdAdd_Click
 End If
  
 End If

  End With
 
  
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub FechaVenda()
'On Error GoTo UpdateErr:


   If data5.Recordset.RecordCount = 0 Then
      MsgBox "É necessário informar uma forma de pagamento", vbYesNo, "Venda"
      Exit Sub
   End If
   ctiponota = "O"
   datPrimaryRs.Recordset!feito = "S"
   datPrimaryRs.Recordset!recebido = "S"
   datPrimaryRs.Recordset!totalbruto = totalmov
   datPrimaryRs.Recordset.Update
   cNomeCli = dbcombo1

   If data5.Recordset.RecordCount = 0 Then
     With data5.Recordset
          .AddNew
          !Codigo = txtFields(0)
          !codforma = "1"
          !grupoforma = "Avista"
          !forma = "1.1"
          !datafat = Date
          !VALOR = totalmov
          !dias = 0
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
   End If
   
     
  
 
  With data1.Recordset
       If .AbsolutePosition + 1 > 0 Then
          data1.Recordset.Update
       End If
  End With
  With Form1.lojaAtual.Recordset
        .MoveFirst
        nJuros = IIf(IsNull(!juros), 0, !juros)
        nIncidencia = IIf(IsNull(!incidencia), 0, !incidencia)
        nTipo = IIf(IsNull(!tipo), 0, !tipo)
  End With


 
  With datPrimaryRs.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                If data5.Recordset!destino = "A Receber & Crediario" Then
                   data7.Recordset.MoveFirst
                   DATA8.Refresh
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!TITULO = datPrimaryRs.Recordset!Codigo
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            DATA8.Recordset!codcliente = txtFields(2)
                            DATA8.Recordset!Nome = dbcombo1
                            DATA8.Recordset!codforma = data5.Recordset!codforma
                            DATA8.Recordset!forma = data5.Recordset!forma
                            DATA8.Recordset!VALOR = data7.Recordset!VALOR
                            DATA8.Recordset!valorrestante = data7.Recordset!VALOR
                            DATA8.Recordset!emissao = Date
                            DATA8.Recordset!vencimento = data7.Recordset!Data
                            DATA8.Recordset!dataresto = data7.Recordset!Data
                            DATA8.Recordset!tipojuros = nTipo
                            DATA8.Recordset!incidencia = nIncidencia
                            DATA8.Recordset!juros = nJuros
                            DATA8.Recordset!Situacao = "N"
                            DATA8.Recordset.Update
                            
                            baixarec.Recordset.AddNew
                            baixarec.Recordset!Codigo = DATA8.Recordset!Codigo
                            baixarec.Recordset.Update
                            
                            'data7.Recordset.MoveNext
                          End If
                          data7.Recordset.MoveNext
                    Wend
                ElseIf data5.Recordset!destino = "Cartao de Credito" Then
                        
                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & datPrimaryRs.Recordset!Codigo
                                    !tipo = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !inicio = "P"
                                    !Data = Date
                                    !Loja = Form1.lojaAtual.Recordset!Codigo
                                    !VALOR = data5.Recordset!VALOR
                                    !CODIGOORC = datPrimaryRs.Recordset!Codigo
                                    .Update
                                End With
                       GeraCartao
                ElseIf data5.Recordset!destino = "Cheques Recebidos" Then

                                data6.Refresh
                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Doc Nº " & datPrimaryRs.Recordset!Codigo
                                    !tipo = "Entrada"
                                    !conta = data5.Recordset!forma
                                    !Data = Date
                                    !inicio = "P"
                                    !VALOR = data5.Recordset!VALOR
                                    !Loja = Form1.lojaAtual.Recordset!Codigo
                                    !CODIGOORC = dadosorc.Recordset!Codigo
                                    .Update
                                End With
                            
                            
                               cheques.Refresh
                               historico.Refresh
                               With cheques.Recordset
                                    ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & txtFields(0) & "' and controle ='" & data5.Recordset!controle & "'"
                                    ChequesOrc.datPrimaryRs.Refresh
                                    data7.Recordset.MoveFirst
                                    While Not data7.Recordset.EOF
                                         If data7.Recordset!controle = data5.Recordset!controle Then
                                            .AddNew
                                            !numero = datPrimaryRs.Recordset!Codigo
                                            !orc = ChequesOrc.datPrimaryRs.Recordset!orc
                                            !parcela = ChequesOrc.datPrimaryRs.Recordset!parcela
                                            !depositar = data7.Recordset!Data
                                            !emissao = Date
                                            !VALOR = data7.Recordset!VALOR
                                            !Banco = ChequesOrc.datPrimaryRs.Recordset!Banco
                                            !conta = ChequesOrc.datPrimaryRs.Recordset!conta
                                            !agencia1 = ChequesOrc.datPrimaryRs.Recordset!agencia1
                                            !numerocheque = ChequesOrc.datPrimaryRs.Recordset!numerocheque
                                            !CODSITUACAO = "0"
                                            !Situacao = "A DEPOSITAR"
                                            !DATAMOV = data7.Recordset!Data
                                            
                                            !codcliente = txtFields(2)
                                            '!titular = ChequesOrc.datPrimaryRs.Recordset!titular
                                            !CPFCLIENTE = ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE
                                            !nomecliente = dbcombo1
                                            cheques.Recordset.Update
                                            nChaveCheque = !chaveid
                                            With historico.Recordset
                                                .AddNew
                                                !Num = nChaveCheque
                                                !codsituacao1 = "0"
                                                !nomesituacao = "A Depositar"
                                                !Data = data7.Recordset!Data
                                                !VALOR = ChequesOrc.datPrimaryRs.Recordset!VALOR
                                                .Update
                                            End With
                                            ChequesOrc.datPrimaryRs.Recordset.MoveNext
                                        End If
                                        data7.Recordset.MoveNext
                                   Wend
                                End With
                                
                ElseIf data5.Recordset!destino = "Caixa" Then
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date Then
                                NVALOR = data7.Recordset!VALOR
                                data6.Refresh

                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Orçamento Nº " & datPrimaryRs.Recordset!Codigo
                                    !tipo = "Entrada"
                                    !inicio = "P"
                                    !conta = data5.Recordset!forma
                                    !Loja = Form1.lojaAtual.Recordset!Codigo
                                    !Data = data7.Recordset!Data
                                    !VALOR = NVALOR
                                    !CODIGOORC = txtFields(5)
                                    .Update
                                End With
                             End If
                             data7.Recordset.MoveNext
                        Wend
                              
                End If
           
           data5.Recordset.MoveNext
       Wend
          'Efetuar movimentação de estoque
          nRet = VoltaEstoque()
  End With

dbcombo1 = cNomeCli

datPrimaryRs.Recordset.Update

  
  



  Exit Sub
UpdateErr:
  MsgBox Err.Description

End Sub
Sub GeraCartao()
Cartoes.Refresh
With Cartoes.Recordset
              DadosCartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
              DadosCartao.Refresh
              DadosCartao.Recordset.MoveFirst
              nCodigoVenda = DadosCartao.Recordset!EXPR1 + 1
              DadosCartao.RecordSource = "select * from vendascartao where codigovenda=null"
              DadosCartao.Refresh
              If .RecordCount > 0 Then
                 .MoveFirst
                 .Find ("codigocartao=" & data5.Recordset!Cartao)
                 
                 
                 If .EOF Then
                    Exit Sub
                 Else
                    If data5.Recordset!avista = "S" Then
                       nPerc = !PercAvista
                    Else
                       nPerc = !PercAprazo
                    End If
                    
                    perc = nPerc
                    interv = !intervalo
                    
                    nTotalParcelas = 0
                     
                    
                    With data7.Recordset
                         If .RecordCount > 0 Then
                            .MoveFirst
                            While Not .EOF
                                  If !destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                     nTotalParcelas = nTotalParcelas + 1
                                  End If
                                  .MoveNext
                            Wend
                         End If
                    End With
                    
                    With DadosCartao.Recordset
                         .AddNew
                         !codigovenda = nCodigoVenda
                         !doc = datPrimaryRs.Recordset!Codigo
                         !emissao = Date
                         !nomecartao = Cartoes.Recordset!Nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = data5.Recordset!VALOR
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !percentual = nPerc
                         !nomecliente = dbcombo1
                         !Loja = 1
                         .Update
                         nCodId = !idunico
                    End With
                    
                    If data5.Recordset!avista = "S" Then
                       nPerc = !PercAvista
                    Else
                       nPerc = !PercAprazo
                    End If
                    
                    perc = nPerc
                    interv = !intervalo
                    nTotPar = nTotalParcelas
                    nParcela = 1
                    nParcelaNominal = CCur(data5.Recordset!VALOR) / nTotPar
                    dDataBase = Date
                    nDiasInt = Cartoes.Recordset!intervalo
                    
                    data7.Recordset.MoveFirst
                    dtParcelas.Refresh
                    
                    While Not data7.Recordset.EOF
                          If data7.Recordset!controle = data5.Recordset!controle Then
                          With dtParcelas.Recordset
                                .AddNew
                                !codigovenda = nCodigoVenda
                                !parcela = nParcela
                                dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                                DiaUtil = "N"
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                                While DiaUtil = "N"
                                       
                                           Feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "mm/dd/yyyy") & "'"
                                           Feriados.Refresh
                                           With Feriados.Recordset
                                           If .RecordCount > 0 Then
                                              .MoveFirst
                                           End If
                                                                                      
                                         
                                           
                                           
                                           If .RecordCount > 0 Then
                                              EFeriado = "S"
                                              dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                           Else
                                              EFeriado = "N"
                                           End If
                                           
                                       End With
                                       If Weekday(dDiaVencimento) = 7 Then
                                          dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                          ESabado = "S"
                                       Else
                                          ESabado = "N"
                                       End If
                                       If Weekday(dDiaVencimento) = 1 Then
                                          dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                          EDomingo = "S"
                                       Else
                                          EDomingo = "N"
                                       End If
                                       If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                           DiaUtil = "S"
                                        
                                       End If
                                       ESabado = "N"
                                       EDomingo = "N"
                                       EFeriado = "N"
                                Wend
                                
                                
                                !vencimento = dDiaVencimento
                                !VALOR = nParcelaNominal
                                !credito = nParcelaNominal - nParcelaNominal * Val(nPerc) / 100
                                .Update
                                nDiasInt = nDiasInt + Cartoes.Recordset!intervalo
                                
                          End With
                           
                          nParcela = nParcela + 1
                          End If
                          data7.Recordset.MoveNext
                    Wend
                 End If
              End If
         End With
End Sub
Function AtualizaEstoque() As Integer

On Error GoTo eorirk
        
        DadosMov.Refresh
        
        ItensMoviEstoque.Refresh
        With DadosMov.Recordset
              
             .AddNew
             !codmov = "9"
             !nomemov = "Saida de Consignação"
             !tipomov = "S"
             !Data = Date
             !Loja = Form1.lojaAtual.Recordset!Codigo
             !VALOR = totalmov
             !feito = "S"
             !codigovenda = Val(txtFields(0))
             .Update
             nCodigoMovEstoque = !Codigo
        End With
        
        With data1.Recordset
             
  
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
             
                nQuantMov = !quantidade
                nCodProdMov = !codprod
                nCodprod = !codprod
                cDescricao = !descricao
                nQuant = !quantidade
                nPreco = !Preco
                nTotal = !Total
                cCodCor = !codcor
                CCodTam = !codtam
                cNomeCor = !nomecor
                cUnidade = !Unidade
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodProdMov
                tabeladegrades.Refresh
                
                With tabeladegrades.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           If IsNull(!estoqueinicial) = True Then
                              !estoqueinicial = -nQuantMov
                           Else
                              !estoqueinicial = !estoqueinicial - nQuantMov
                           End If
                          .Update
                          
                          With ItensMoviEstoque.Recordset
                               .AddNew
                               !Codigo = nCodigoMovEstoque
                               !codprod = nCodprod
                               !descricao = cDescricao
                               !codmov = "9"
                               !nomemov = "Saida de Consignação"
                               !tipomov = "S"
                               !Data = Date
                               !quantidade = nQuant
                               !Preco = nPreco
                               !Total = nTotal
                               !codcor = cCodCor
                               !codtam = CCodTam
                               !Loja = Form1.lojaAtual.Recordset!Codigo
                               '!nomecor = cNomeCor
                               .Update
                          End With
                        End If
                  End With
                  .MoveNext
            Wend
        End If
   End With
   AtualizaEstoque = 1
   
   Exit Function
   
eorirk:

   MsgBox Err.Description
   
End Function


Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
  If Len(txtFields(3)) = 0 Then
     MsgBox "Informe o VENDEDOR", vbCritical, "Orçamento"
     Exit Sub
   End If
  If data1.Recordset.RecordCount = 0 Then
     MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Orçamento"
     Exit Sub
  End If
 
 If tipodocumento = "Baixa Consignação" Then
    If Not IsDate(MaskEdBox4) Then
       MsgBox "É para finalizar a BAIXA DA CONSIGNAÇÃO é preciso digitar a DATA DA DEVOLUÇÃO", vbInformation
       MaskEdBox4 = Date
       MaskEdBox4.SetFocus
       Exit Sub
       
    Else
       datPrimaryRs.Recordset!datadevolucao = Date
    End If
  End If
       
       
  
  cNomeCli = dbcombo1
  If tipodocumento = "Consignação" Then
    dadosorc.RecordSource = "SELECT MAX(codigocotacao)  AS Expr1 From dadosconsig"
    dadosorc.Refresh
    If IsNull(dadosorc.Recordset!EXPR1) Then
       nCodigoCotacao = 1
    Else
       nCodigoCotacao = dadosorc.Recordset!EXPR1 + 1
    End If
    txtFields(1) = nCodigoCotacao
  ElseIf tipodocumento = "Orçamento" Then
    dadosorc.RecordSource = "SELECT MAX(codigoorcamento)  AS Expr1 From dadosconsig"
    dadosorc.Refresh
    If IsNull(dadosorc.Recordset!EXPR1) Then
       nCodigoOrcamento = 1
    Else
       nCodigoOrcamento = dadosorc.Recordset!EXPR1 + 1
    End If
    txtFields(5) = nCodigoOrcamento
  ElseIf tipodocumento = "Venda" Then
    dadosorc.RecordSource = "SELECT MAX(codigovenda)  AS Expr1 From dadosconsig"
    dadosorc.Refresh
    If IsNull(dadosorc.Recordset!EXPR1) Then
       nCodigoVenda = 1
    Else
       nCodigoVenda = dadosorc.Recordset!EXPR1 + 1
    End If
    txtFields(4) = nCodigoVenda
  End If
  
  
  datPrimaryRs.Recordset!recebido = "N"
  datPrimaryRs.Recordset!feito = "S"
  datPrimaryRs.Recordset.Update
 If data5.Recordset.RecordCount = 0 And tipodocumento <> "Consignação" Then
   datPrimaryRs.Recordset!recebido = "S"
   datPrimaryRs.Recordset.Update
    naofaz = "S"
    If totalmov > 0 Then
    trococonsig.Show 1
    
     With data5.Recordset
          .AddNew
          
          !Codigo = txtFields(0)
          !codforma = "1"
          !forma = "1.1"
          !grupoforma = "Avista"
          !datafat = Date
          !VALOR = totalmov
          !controle = 1
          !dias = 0
          !destino = "Caixa"
          
          data5.Recordset.Update
          dbgrid3.SetFocus
          
     End With
     With Consignacao.data7.Recordset
          .AddNew
          
          !Codigo = Consignacao.txtFields(0)
          !parcela = 1
          !Data = Date
          !VALOR = totalmov
          !destino = "Caixa"
          !tipodoc = "Cupom Fiscal"
          !controle = 1
          Consignacao.data7.Recordset.Update
      End With
     End If
  Else
     With data5.Recordset
          'data5.Recordset.Update
            
       If .RecordCount > 0 Then
           nInformado = 0
           
            .MoveFirst
          While Not .EOF
                nInformado = nInformado + !VALOR
                .MoveNext
          Wend
          .MoveFirst
          If nInformado < CCur(totalmov) Then
             MsgBox "O valor informado e MENOR do que o(a) " & UCase(tipodocumento)
             Exit Sub
          End If
       End If
      
     End With
  End If
  
  'CrystalReport1.ReportFileName = Form1.sistema.Recordset!caminho & "\Orcamento.rpt"
  dbcombo1 = cNomeCli


  
  datPrimaryRs.Recordset!VALOR = totalmov
  datPrimaryRs.Recordset.Update
  
  With data1.Recordset
       .Update
       .Requery
       If .RecordCount > o Then
          .MoveFirst
          While Not .EOF
                If IsNull(!descricao) Then
                   .Delete
                Else
                    If Len(Trim(!descricao)) = 0 Then
                       .Delete
                    End If
                End If
                
                .MoveNext
          Wend
       End If
  End With
  
  
  'data5.UpdateRecord
  'data7.UpdateRecord
  If tipodocumento = "Consignação" Then
     
    AtualizaEstoque
  Else
     If totalmov = 0 Then
        VoltaEstoque
     Else
        FechaVenda
     End If
  End If
  
  nRet = MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Orçamento")
  If nRet = 6 Then
      nRet = ImprimeOrcamentoModoTexto(1)
  End If
  If tipodocumento = "Venda" Then
     nRet = MsgBox("Deseja Imprimir CUPOM FISCAL ? ", vbYesNo, "Cupom Fiscal")
     If nRet = 6 Then
        If Form1.lojaAtual.Recordset!impressorafiscal = "Bematech" Then
           nRet = CupomBematech()
        Else
          nRet = CupomCorisco()
        End If
     End If
  End If
  
  cmdAdd_Click
  
  Exit Sub
UpdateErr:
  MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Dim cStatus, T As String
If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
  cStatus = CTV3.FechaComunicacao(T)
End If
'If datPrimaryRs.Recordset!feito = "N" Then
'
'  datPrimaryRs.Recordset!recebido = "N"
'  datPrimaryRs.Recordset!feito = "S"
'  datPrimaryRs.Recordset.Update
'End If
'SendKeys "{right}"
'If MsgBox("Confirma saida do Orçamento ?", vbYesNo, "Orçamento") = vbYes Then
'  If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
'
'  If data5.Recordset.RecordCount = 0 Then
'     MsgBox "Seu ORÇAMENTO será CANCELADO por falta de informação", vbCritical, "Orçamento"
'  With datPrimaryRs.Recordset
 'If data1.Recordset.RecordCount > 0 Then
 '   With data1.Recordset
 '        .MoveFirst
 '        While Not .EOF
 '              .Delete
 '              .MoveNext
 '        Wend
 '   End With
' End If
'    With data5.Recordset
 '        If .RecordCount > 0 Then
'            .MoveFirst
'            While Not .EOF
'                 .Delete
'                 .MoveNext
'            Wend
'         End If
'    End With
'
 '     With data7.Recordset
 '        If .RecordCount > 0 Then
 '           .MoveFirst
 '           While Not .EOF
'                 .Delete
 '                .MoveNext
 '           Wend
 '        End If
 '   End With
    
  '  .Delete
  '  If .AbsolutePosition + 1 > 0 Then
  '  .MovePrevious
  '  End If

  'End With
    
  'End If
  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo) = vbYes Then
     Unload Me
  End If

'  End If
'
'End If
End Sub

Private Sub Image1_Click()

End Sub

Private Sub Form_Load()
 GeraPrimeiro = 0
 
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    
    
    'If TECLAENTER = "S" Then
       Text1_KeyPress (13)
       
    'Else
    '    TECLAENTER = "S"
    'End If
    
 End If

End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 27 Then

     DBGRID5.Visible = False
     Text1.Visible = False
     Gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 End If
 
      If KeyCode = vbKeyLeft Then
        If DBGRID5.Visible = True Then
           DBGRID5.SetFocus
           Exit Sub
        End If
      End If
 
End Sub

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If
If KeyCode = 13 Then
       ntotalavista = 0
                  
                    If Consignacao.data5.Recordset.RecordCount > 0 Then
                       Consignacao.data5.Recordset.MoveFirst
                    While Not Consignacao.data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(Consignacao.data5.Recordset!VALOR), 0, Consignacao.data5.Recordset!VALOR)
                          
                          Consignacao.data5.Recordset.MoveNext
                    Wend
                    End If
            With Consignacao.data5.Recordset
                 .AddNew

                 !Codigo = Consignacao.txtFields(0)
                 
                 !codforma = data11.Recordset!Codigo
                 
                 !forma = data11.Recordset!grupoforma
                 !grupoforma = data11.Recordset!descricao
                 !VALOR = Consignacao.totalmov
                 !datafat = Date
                 !destino = data11.Recordset!destino
                 !Cartao = data11.Recordset!Cartao
                 !avista = data11.Recordset!avista
                 Consignacao.data5.Recordset.Update
                 nIdUnicoPgto = !idunico
                 
                 cTipoDoc = data11.Recordset!tipodoc
                 cDestino = data11.Recordset!destino
                 ncartao = data11.Recordset!Cartao
                 cAvista = data11.Recordset!avista
                 
                 
                 
            End With
            
            '   With ConsPagamentos.datPrimaryRs.Recordset
                    Consignacao.data5.Recordset.Update
                    If Consignacao.data5.Recordset.RecordCount > 0 And Consignacao.data5.Recordset.AbsolutePosition + 1 = 0 Then
                       Consignacao.data5.Recordset.MoveLast
                    End If
                    
                    'If .EOF Then
                    '   MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                    '   Orcamento.data5.Recordset!forma = " "
                    '   Orcamento.data5.Recordset!dias = 0
                    '   Orcamento.data5.Recordset.Update
                    'Else
                       Consignacao.data5.Recordset!forma = data11.Recordset!grupoforma
                       Consignacao.data5.Recordset!grupoforma = data11.Recordset!descricao
                       Consignacao.data5.Recordset!dias = 0
                       Consignacao.data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                       Consignacao.data5.Recordset!controle = cControle
                       Consignacao.data5.Recordset!VALOR = Consignacao.totalmov - ntotalavista
                       Consignacao.data5.Recordset.Update
                       
                       tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & Consignacao.data5.Recordset!codforma & "'"
                       tabparcelas.Refresh
                       nValorParcelado = Consignacao.totalmov - ntotalavista
                       If Consignacao.data7.Recordset.RecordCount > 0 Then
                          Consignacao.data7.Recordset.MoveLast
                          nParc = Consignacao.data7.Recordset!parcela + 1
                       Else
                          nParc = 1
                       End If
                       With tabparcelas.Recordset
                            If .RecordCount > 0 Then
                               .MoveFirst
                                While Not .EOF
                                          nDias = Val(!dias)
                                          nPerc = !percentual
                                          cTipo = "" ' Duplicata normal
                                          
                                          If cDestino = "Cheques Recebidos" Then
                                             data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                                             data4.Refresh
                                             data4.Recordset.MoveFirst
                                             If Not IsNull(data4.Recordset!CPF) Then
                                                cCpf = data4.Recordset!CPF
                                             Else
                                                cCpf = ""
                                             End If
                                              
                                             ChequesOrc.datPrimaryRs.Recordset.AddNew
                                             ChequesOrc.datPrimaryRs.Recordset!orc = Consignacao.txtFields(0)
                                             ChequesOrc.datPrimaryRs.Recordset!parcela = nParc
                                             ChequesOrc.datPrimaryRs.Recordset!depositar = emissao
                                             ChequesOrc.datPrimaryRs.Recordset!depositar = DateAdd("d", Val(nDias), Consignacao.MaskEdBox1)
                                             ChequesOrc.datPrimaryRs.Recordset!VALOR = nValorParcelado * Val(nPerc) / 100
                                             ChequesOrc.datPrimaryRs.Recordset!nomecliente = dbcombo1
                                             ChequesOrc.datPrimaryRs.Recordset!titular = dbcombo1
                                             ChequesOrc.datPrimaryRs.Recordset!cpftitular = cCpf
                                             ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE = cCpf
                                             ChequesOrc.datPrimaryRs.Recordset!codcliente = txtFields(2)
                                             ChequesOrc.datPrimaryRs.Recordset!controle = cControle
                                             ChequesOrc.datPrimaryRs.Recordset.Update
                                                                                          naofaz = "S"
                                          End If
                                          With Consignacao.data7.Recordset
                                               .AddNew
                                                !Codigo = Consignacao.txtFields(0)
                                                !parcela = nParc
                                                !Data = DateAdd("d", Val(nDias), Consignacao.MaskEdBox1)
                                                !VALOR = nValorParcelado * Val(nPerc) / 100
                                                !controle = cControle
                                                !tipo = cTipo
                                                !tipodoc = cTipoDoc
                                                !destino = cDestino
                                                !Cartao = ncartao
                                                !avista = cAvista
                                                Consignacao.data7.Recordset.Update
                                          End With
                        
                                          nParc = nParc + 1
                                         .MoveNext
                     
                                Wend
                                If cDestino = "Cheques Recebidos" Then
                                    ChequesOrc.Show 1
                                 End If
                   'End If
            'End With

                    End If
               End With
          

grdDataGrid.Visible = False
codpg.Visible = False
If KeyCode = 13 Then
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    nvlinf = nvlinf + !VALOR
                    .MoveNext
           Wend
           vlinformado = nvlinf
           vlAreceber = CCur(totalmov) - nvlinf
        End If
        .MoveFirst
        .Find ("idunico=" & nIdUnicoPgto)
   End With
End If

dbgrid3.SetFocus
SendKeys "{right}" + "{right}" + "{right}"

Exit Sub
End If
If KeyCode = 27 Then

grdDataGrid.Visible = False
dbgrid1.SetFocus
codpg.Visible = False
Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description


End Sub

Private Sub MaskEdBox1_GotFocus()
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If datPrimaryRs.Recordset!feito = "N" Then
            MaskEdBox1.Mask = "99/99/99"
            Else
              
            End If
            End If
             If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            txtFields(1).SetFocus
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
           
            MonthView1.Visible = False
            MaskEdBox1 = DateClicked
End Sub

Private Sub MonthView1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               MonthView1.Visible = False
            End If
End Sub

Private Sub MonthView1_LostFocus()
            MonthView1.Visible = False
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.Mask = "99/99/99"
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(MaskEdBox3)

End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtFields(3).SetFocus
End If
End Sub

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.Mask = ""
End Sub

Private Sub MaskEdBox4_GotFocus()
MaskEdBox4.Mask = "99/99/99"
MaskEdBox4.SelStart = 0
MaskEdBox4.SelLength = Len(MaskEdBox4)
End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdUpdate_Click
End If
End Sub

Private Sub MaskEdBox4_LostFocus()
MaskEdBox4.Mask = ""
End Sub

Private Sub Perdescnota_GotFocus()
            If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 Perdescnota.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
            
End Sub

Private Sub Perdescnota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DescNota.SetFocus
               DescNota.SelLength = Len(DescNota)
            End If
            
            
End Sub

Private Sub Perdescnota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
            If Val(Perdescnota) > 10 Then
                'Rotina de verificacao de permissao
            End If
            If Len(totalbruto) > 0 And Len(Perdescnota) Then
            DescNota = (CCur(totalbruto) * CCur(Perdescnota)) / 100
            'totalmov = totalmov - DescNota
            End If
            Exit Sub
            
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "consignacao"
   Perdescnota = 0
   Perdescnota.SetFocus
   Perdescnota.SelLength = Len(Perdescnota)
Else
   MsgBox Err.Description
End If

End Sub

 

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            tabelaativa = tabeladepreco.Recordset!CHAVEUNICA
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            tabelaativa = tabeladepreco.Recordset!CHAVEUNICA
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
        End If
        dbgrid1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
'On Error GoTo ErroText1Press
If KeyAscii = 13 Then
  If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
     Exit Sub
  End If
  'If tabeladegrades.Recordset!estoque <= 0 Then
'     MsgBox "Estoque zerado. Produto não pode ser vendido", vbCritical, "Orçamento"
  '   saidagrade = 1
 '    Exit Sub
 ' End If
  
  With Consignacao.data1.Recordset
                 'If NumRegSele > 0 Then
                 '   .AddNew
                    ''Orcamento.data1.UpdateRecord


                   ' NumRegSele = 1
                 'Else
                 '    NumRegSele = NumRegSele + 1

                 'End If
                 If IsNull(tabeladegrades.Recordset!venda) Then
                    nPrecoVenda = 0
                 Else
                    nPrecoVenda = tabeladegrades.Recordset!venda
                 End If
                 .Update
                 !Codigo = Consignacao.txtFields(0)
                 !codprod = tabeladegrades.Recordset!CHAVEUNICA
                 '!codcor = tabeladegrades.Recordset!codicorprod
                 !nomecor = tabeladegrades.Recordset!COR
                 !codtam = tabeladegrades.Recordset!Tamanho
                 !descricao = data10.Recordset!Nome '& "  " & tabeladegrades.Recordset!cor & "  " & tabeladegrades.Recordset!tamanho
                  
                 'If EmpresaAtiva.Recordset!tipoali = 1 Then
                    !ICMS = data10.Recordset!ICMS & "00"
                ' Else
                    !ICMS = data10.Recordset!codaliquota
                ' End If
                 '!icms = Data10.Recordset!CODALIQUOTA
                 !quantidade = 1
                 !Preco = nPrecoVenda
                 !precooriginal = nPrecoVenda
                 !Total = nPrecoVenda
              
                 If Not IsNull(data10.Recordset!Unidade) Then
                    !Unidade = data10.Recordset!Unidade
                 End If
                 cCodMerc = ""
                 If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
                    cCodMerc = tabeladegrades.Recordset!codbarraint
                 End If
                 If IsNull(tabeladegrades.Recordset!Referencia) = False Then
                    cCodMerc = tabeladegrades.Recordset!Referencia
                 End If
                 
                 !ref = cCodMerc
                 If Len(Consignacao.totalmov) = 0 Then
                    Consignacao.totalmov = nPrecoVenda
                 Else
                    Consignacao.totalmov = Consignacao.totalmov + nPrecoVenda
                    Consignacao.totalbruto = Consignacao.totalmov
                 End If
                 Consignacao.data1.Recordset.Update
                         'data4.Refresh
                         'data4.Recordset.MoveFirst
                         'data4.Recordset.FindFirst ("codigo='" & txtFields(2) & "'")
                         
                         'If Not data4.Recordset.NoMatch Then
                         '
                         '   nSalarioAtual = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                         '
                         '   If totalmov > nSalarioAtual Then
                         '      MsgBox "Ultrapassou o limite de compra"
                         '      data1.Recordset.Delete
                         '      If .AbsolutePosition + 1 > 0 Then
                         '         .Edit
                         '         !Total = !Quantidade * !preco
                         '      End If
                         '      data1.UpdateRecord
                               
                               tabela.RecordSource = "Select * from itensconsig where codigo=" & Val(txtFields(0))
                               tabela.Refresh
                               totalmov = 0
                               With tabela.Recordset
                                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                                       .MoveFirst
                                       While Not .EOF
                                                totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                                .MoveNext
                                       Wend
                                       totalbruto = totalmov
                                    End If
                         
                                End With
                           ' End If
                          
                         ' End If
                 
                 DBGRID5.Visible = False
                 Text1.Visible = False
                 Gradedeprodutos.Visible = False
                 dbgrid1.SetFocus
                 
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                 
                 
                 'With Orcamento.Data5.Recordset
                 '     If .RecordCount > 0 Then
                 '        .MoveFirst
                 '        While Not .EOF
                 '              .Delete
                 '              .MoveNext
                 '        Wend
                 '     End If
                ' End With
                ' With Orcamento.Data7.Recordset
                '      If .RecordCount > 0 Then
                 '        .MoveFirst
                  '       While Not .EOF
                  '             .Delete
                  '             .MoveNext
                  '       Wend
                  '    End If
                 'End With
            End With
            End If
            Exit Sub
ErroText1Press:
            MsgBox Err.Description
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               DBGRID5.SetFocus
               
               
               Exit Sub
End If
 If KeyCode = vbKeyRight Then
               Gradedeprodutos.SetFocus
End If
If KeyCode >= 32 Then
               
               If Len(Text1) > 0 Then
                  
                  data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                  data10.Refresh
                  
               
               End If
                
               
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
               DBGRID5.SetFocus
               Exit Sub
            End If
If KeyCode = 27 Then
    
     DBGRID5.Visible = False
     Text1.Visible = False
     Gradedeprodutos.Visible = False
     dbgrid1.SetFocus
    Exit Sub
 End If
 Exit Sub
eororj:
 MsgBox Err.Description
 
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Timer1_Timer()
  'Gradedeprodutos.Refresh
   
End Sub



Private Sub txtFields_Change(Index As Integer)
        If Index = 0 Then
           data1.RecordSource = "select * from itensconsig where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
           data1.Refresh
           
           data7.RecordSource = "select * from parcorconsig where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data7.Refresh
           
           data5.RecordSource = "select * from pagtoconsig where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data5.Refresh

        End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
    
    If Index = 3 Then
        
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) > 0 Then
               'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               'txtFields(3).SetFocus
            End If
            End If
    End If
    data4.Refresh
    
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
             If tipodocumento <> "Consignação" Then
                If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                SendKeys "{down}" + "{up}"
                dbgrid1.SetFocus
                
             Else
               txtFields(2).SetFocus
               txtFields(2).SelStart = 0
               txtFields(2).SelLength = Len(txtFields(2))
               
               
             End If
              
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbgrid1.SetFocus
                  End If
           End If
           
        End If
        Exit Sub
eorkrk:
        MsgBox Err.Description
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Consignação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Consignação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Consignação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Consignação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Consignação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Consignação" Then
                   Cotacao.SetFocus
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Consignação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
            If Index = 1 Then
            If Len(txtFields(1)) > 0 Then
               data2.Recordset.FindFirst ("sigla='" & txtFields(1) & "'")
               If data2.Recordset.NoMatch Then
                    
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(1).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codoperador = Data2.Recordset!sigla
                  dbcombo2 = data2.Recordset!Nome
                  'datPrimaryRs.UpdateRecord
               End If
            End If
            End If
            If Index = 3 Then
            If Len(txtFields(3)) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(3).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codvendedor = Data3.Recordset!Codigo
                  dbcombo3 = data3.Recordset!Nome
                  
                  'datPrimaryRs.UpdateRecord
               End If
            Else
                'txtFields(3).SetFocus
            End If
            End If
            If Index = 2 Then
              If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                
                
                
                 If Len(txtFields(2)) > 0 And txtFields(2) <> 0 Then
                 data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                 data4.Refresh
               
               If data4.Recordset.RecordCount = 0 Then
                  MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(2).SetFocus
               Else
                  
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     
                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                      
                     datPrimaryRs.Recordset.Update
                  Else
                      
                     dbcombo1 = data4.Recordset!Nome
                      
                     
                     datPrimaryRs.Recordset.Update
                  End If
                  
               End If
               End If
            End If '
            End If
          Exit Sub
errotxtfls:
            MsgBox Err.Description
End Sub


Function ImprimeOrcamentoModoTexto(nCopias As Variant) As Integer
'On Error GoTo eorjkrj

         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!Nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
         If nCopias = 6 Then
            Printer.Copies = 2
         Else
            Printer.Copies = 1
         End If
         
         
         
         
         
         
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Pedido Nº " & txtFields(0) & "    " & MaskEdBox1 & "   " & MaskEdBox2
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print txtFields(2) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         If dbcombo1 <> "** Consumidor **" Then
            data4.Recordset.MoveFirst
            data4.Recordset.Find ("codigo='" & txtFields(0) & "'")
            
            Printer.Print "Endereço: " & data4.Recordset!Endereco
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         End If
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Vendedor " & txtFields(3) & "  " & dbcombo3
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Ref.  Descrição                       Qt.     Preco         Total"
                       ' 123456 12345678901234567890  9999 9999.99 99999.99
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         data1.Recordset.MoveFirst
         nTotalItens = 0
         While Not data1.Recordset.EOF
               
               
               
               
               Printer.CurrentX = 1
                If Not IsNull(data1.Recordset!Unidade) Then
                  Printer.Print Left(data1.Recordset!descricao, 37) & "-" & Left(data1.Recordset!Unidade, 2)
               Else

                 Printer.Print Left(data1.Recordset!descricao, 40)
               End If
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 1500
               Printer.Print data1.Recordset!quantidade
               
               nTotalItens = nTotalItens + data1.Recordset!quantidade
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 2500
               Printer.Print Format(data1.Recordset!Preco, "#,###.00")
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 3500
               Printer.Print Format(data1.Recordset!Total, "#,###.00")
               
               data1.Recordset.MoveNext
               Printer.CurrentY = Printer.CurrentY + 10
         Wend
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL BRUTO R$ " & Format(totalbruto, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "                DESCONTO R$ " & Format(DescNota, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "              TOTAL LIQ. R$ " & Format(totalmov, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL DE ITENS " & nTotalItens
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         
         
         Printer.CurrentY = Printer.CurrentY + 10
         
         If tipodocumento = "Orçamento" Then
         Printer.Print "Forma de Pagamento"
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Printer.Print !codforma & "-" & !forma & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!VALOR, "#,###.00")
                   .MoveNext
                   Printer.CurrentY = Printer.CurrentY + 10
              Wend
         End With
         Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         
               
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> Date Then
                 .MoveFirst
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "Detalhes do Pagamento"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------------------------"
                 
                 While Not .EOF
                       Printer.CurrentY = Printer.CurrentY + 10
                       Printer.Print !parcela & " Venc." & !Data & "  R$ " & Format(!VALOR, "#,###.00")
                      .MoveNext
                 Wend
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------------------------"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "           ASSINATURA DO CLIENTE        "
              End If
         End With
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         If IsNull(datPrimaryRs.Recordset!Entrega) = False Then
            Printer.Print "End. de Entrega"
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print datPrimaryRs.Recordset!Entrega
            Printer.CurrentY = Printer.CurrentY + 10
         End If
         End If
         Printer.Print "-------------------------------------------------------------------------------------------------"
         Printer.Print Chr(14) & "GRATO. VOLTE SEMPRE !" & Chr(18)
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "O ATENDIMENTO QUE CONQUISTA"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "---------------------------------EM VALOR FISCAL -------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.EndDoc
         
         Exit Function
eorjkrj:
         MsgBox Err.Description
         
         
         
End Function
Function imprimeBuleto(vencimento As Date, VALOR As Currency, cliente As String)
            With buletas.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     .Delete
                     .MoveNext
               Wend
             End If
               .AddNew
               buletas.UpdateRecord
               .MoveLast
               .Edit
               !localpagamento = "QUALQUER BANCO ATE O VENCIMENTO"
               !vencimento = vencimento
               !DATADOC = Date
               !VALOR = VALOR
               !MENSAGEM1 = "APOS O VENCIMENTO COBRAR JUROS DE 0,34% AO DIA"
               !MENSAGEM2 = "+ 2% DE MULTA"
               !SACADO = cliente
               buletas.UpdateRecord
               nRetBul = MsgBox("Confirma a Impressão da Buleta?", vbYesNo, "Impressão de Buletas")
               If nRetBul = 6 Then
                    
                   
                  CrystalReport1.RetrieveDataFiles
                   CrystalReport1.Action = 1
               End If
               
            
            End With
            imprimeBuleto = 0
               
End Function

Function CupomCorisco() As Integer

   Dim cStatus As String
   Dim T As String
   Dim cMens As String
   Dim txtCodigo, txtforma, txtMensagem, txtDescricao, txtAliquota, txtqtde, txtvalorunitario As String
   
   
    cStatus = CTV3.AbrirCupom(T)

    'Função que analisa o retorno da impressora
    
    
    
    With data1.Recordset
         .MoveFirst
         While Not .EOF
                   TipoDesconto = "%" 'percentual
                   txtDesconto = "0"
                   txtCodigo = !ref
                   txtDescricao = Left(!descricao, 20)
                   txtAliquota = !ICMS
                   txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
                   If Int(!quantidade) = !quantidade Then
                      TipoQuantidade = "I" 'fracionária
                      txtqtde = Int(!quantidade)
                   Else
                      TipoQuantidade = "F" 'fracionária
                      txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
                   End If
                   cMens = ""
                   cStatus = CTV3.RegistrarItem(txtCodigo, txtDescricao, "T", txtAliquota, txtqtde, txtvalorunitario, cMens)
                   .MoveNext
         Wend
         ' Inicial fechamento
   

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    cMens = ""
    cStatus = CTV3.TotalizarCupom(cMens)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!VALOR) = data5.Recordset!VALOR Then
            
            txtforma = Int(data5.Recordset!VALOR) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!VALOR, "###.00"))
            
         End If
         cMens = ""
         
         cStatus = CTV3.PagarCupom("1", "", "", txtforma, cMens)
         
         
         data5.Recordset.MoveNext
    Wend
    cMens = ""
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    cStatus = CTV3.MensagemPromocional(txtMensagem, "", "", "", "", "", "", "", cMens)
    ' Fecha cupom
    cMens = ""
    cStatus = CTV3.FecharCupom(cMens)
     
    End With
End Function


Function CupomBematech() As Integer
    
    retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    With data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
      
            TipoQuantidade = "I" 'fracionária
         
         
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         
         
        
        'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
         txtDesconto = "0"
         txtCodigo = !ref
         txtDescricao = Left(!descricao, 20)
         txtAliquota = !ICMS
         
         
         txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
         Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", False)
         
         .MoveNext
                  
         
         
   Wend
   ' Inicial fechamento
    AcrescimoDesconto = "D" 'Desconto

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    
    retorno = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!VALOR) = data5.Recordset!VALOR Then
            
            txtforma = Int(data5.Recordset!VALOR) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!VALOR, "###.00"))
            
         End If
         
         retorno = Bematech_FI_EfetuaFormaPagamento(data5.Recordset!grupoforma, txtforma)
         data5.Recordset.MoveNext
    Wend
    
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    
    ' Fecha cupom
     retorno = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
     
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    End With
End Function
Function tiraVirgula(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula = cTextoSemVirgula
End Function

Function VoltaEstoque() As Integer

On Error GoTo eorirk
        
        DadosMov.Refresh
        
        ItensMoviEstoque.Refresh
        With DadosMov.Recordset
              
             .AddNew
             !codmov = "10"
             !nomemov = "Entrada de Consignação"
             !tipomov = "E"
             !Data = Date
             !VALOR = totalmov
             !feito = "S"
             !codigovenda = Val(txtFields(0))
             .Update
             nCodigoMovEstoque = !Codigo
        End With
        
        With data1.Recordset
             
  
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
             
                nQuantMov = !qtdevolve
                nCodProdMov = !codprod
                nCodprod = !codprod
                cDescricao = !descricao
                nQuant = !quantidade
                nPreco = !Preco
                nTotal = !Total
                cCodCor = !codcor
                CCodTam = !codtam
                cNomeCor = !nomecor
                cUnidade = !Unidade
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodProdMov
                tabeladegrades.Refresh
                
                With tabeladegrades.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           If IsNull(!estoqueinicial) = True Then
                              !estoqueinicial = nQuantMov
                           Else
                              !estoqueinicial = !estoqueinicial + nQuantMov
                           End If
                          .Update
                          
                          With ItensMoviEstoque.Recordset
                               .AddNew
                               !Codigo = nCodigoMovEstoque
                               !codprod = nCodprod
                               !descricao = cDescricao
                               !codmov = "10"
                               !nomemov = "Entrada de Consignação"
                               !tipomov = "E"
                               !Data = Date
                               !quantidade = nQuant
                               !Preco = nPreco
                               !Total = nTotal
                               !codcor = cCodCor
                               !codtam = CCodTam
                               '!nomecor = cNomeCor
                               .Update
                          End With
                        End If
                  End With
                  .MoveNext
            Wend
        End If
   End With
   VoltaEstoque = 1
   
   Exit Function
   
eorirk:

   MsgBox Err.Description
   
End Function


