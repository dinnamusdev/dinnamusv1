VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form ConsultarEstoque 
   BackColor       =   &H00D1E0E2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tabela de Preço "
   ClientHeight    =   7530
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10305
   Icon            =   "ConsultarEstoque.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7530
   ScaleWidth      =   10305
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btExibir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exibir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   4612
      Width           =   1095
   End
   Begin VB.OptionButton optExibir 
      Caption         =   "Inf. Compras e Transferências"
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
      Index           =   1
      Left            =   2760
      TabIndex        =   34
      Top             =   4632
      Width           =   2895
   End
   Begin VB.OptionButton optExibir 
      Caption         =   "Inf. Compras e Vendas"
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
      Index           =   0
      Left            =   480
      TabIndex        =   33
      Top             =   4632
      Value           =   -1  'True
      Width           =   2295
   End
   Begin VB.PictureBox picimagem 
      DataField       =   "FOTO"
      DataSource      =   "data10"
      Height          =   1575
      Left            =   7680
      ScaleHeight     =   1515
      ScaleWidth      =   2355
      TabIndex        =   30
      Top             =   4800
      Width           =   2415
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Movimentação de Estoque - F9"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   2700
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   6855
      Width           =   1320
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Posição de Estoque - F10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   460
      Left            =   1260
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   6855
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   8880
      Picture         =   "ConsultarEstoque.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Frame fraPrecos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Tabela de Preços"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   650
      Left            =   7305
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   2895
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "ConsultarEstoque.frx":28FC
         Height          =   330
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame fraProdutos 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Parâmetros da Consulta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   5175
      Begin VB.TextBox Text3 
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   1155
         TabIndex        =   20
         Top             =   315
         Width           =   3840
      End
      Begin VB.TextBox CODFORN 
         Height          =   315
         Left            =   1155
         TabIndex        =   14
         Top             =   1500
         Width           =   495
      End
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   8
         Top             =   1095
         Width           =   495
      End
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1155
         TabIndex        =   7
         Top             =   705
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "ConsultarEstoque.frx":2918
         Height          =   315
         Left            =   1650
         TabIndex        =   9
         Top             =   705
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "ConsultarEstoque.frx":292C
         Height          =   315
         Left            =   1650
         TabIndex        =   10
         Top             =   1095
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "ConsultarEstoque.frx":2943
         Height          =   315
         Left            =   1650
         TabIndex        =   15
         Top             =   1500
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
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
         Index           =   5
         Left            =   120
         TabIndex        =   16
         Top             =   1560
         Width           =   1035
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Produto"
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
         Left            =   120
         TabIndex        =   13
         Top             =   375
         Width           =   675
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo:"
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
         Index           =   3
         Left            =   120
         TabIndex        =   12
         Top             =   765
         Width           =   585
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Grupo:"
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
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1155
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "ConsultarEstoque.frx":295C
      Height          =   1815
      Left            =   5400
      TabIndex        =   2
      Top             =   720
      Width           =   4800
      _ExtentX        =   8467
      _ExtentY        =   3201
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codpord"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         Locked          =   -1  'True
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   3600
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "ConsultarEstoque.frx":2971
      Height          =   1395
      Left            =   195
      TabIndex        =   0
      Top             =   3090
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   2461
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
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
         MarqueeStyle    =   4
         Locked          =   -1  'True
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc itenstab2 
      Height          =   330
      Left            =   6675
      Top             =   3600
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
   Begin MSAdodcLib.Adodc grade2 
      Height          =   360
      Left            =   6675
      Top             =   3600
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
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   6675
      TabIndex        =   4
      Text            =   "S"
      Top             =   3705
      Visible         =   0   'False
      Width           =   1170
   End
   Begin MSAdodcLib.Adodc itenstabpreco 
      Height          =   360
      Left            =   6675
      Top             =   3600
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   6720
      Top             =   3360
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   6675
      Top             =   3705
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   6675
      Top             =   3480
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
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   6675
      TabIndex        =   1
      Top             =   3480
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      Height          =   300
      Left            =   6675
      TabIndex        =   3
      Top             =   3705
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   7080
      Top             =   3360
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
      RecordSource    =   "SELECT * from fornecedores where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc subgrupo 
      Height          =   330
      Left            =   7200
      Top             =   3720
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
      RecordSource    =   "SELECT * from subgrupo order by descricao"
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   6840
      Top             =   3720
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
      RecordSource    =   "SELECT * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   360
      Left            =   2760
      Top             =   3720
      Visible         =   0   'False
      Width           =   1365
      _ExtentX        =   2408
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
      RecordSource    =   ""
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
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Informações da Última Compra"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   3960
      TabIndex        =   29
      Top             =   5000
      Width           =   2190
   End
   Begin VB.Label lbInfCompra 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   3960
      TabIndex        =   28
      Top             =   5220
      Width           =   3525
   End
   Begin VB.Label lbInformações 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   360
      TabIndex        =   27
      Top             =   5220
      Width           =   3525
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Informações da Última Venda"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   360
      TabIndex        =   26
      Top             =   5000
      Width           =   2115
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   360
      TabIndex        =   32
      Top             =   4575
      Width           =   7120
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Foto do Produto:"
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
      Left            =   7680
      TabIndex        =   31
      Top             =   4560
      Width           =   1365
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   420
      Picture         =   "ConsultarEstoque.frx":298E
      Top             =   6600
      Width           =   3765
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   120
      TabIndex        =   21
      Top             =   6525
      Width           =   10140
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Consulta Rápida de Produtos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Width           =   5070
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      DataField       =   "nome"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   345
      Left            =   195
      TabIndex        =   5
      Top             =   2745
      Width           =   9990
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C7CDD1&
      BorderStyle     =   1  'Fixed Single
      Height          =   3855
      Left            =   120
      TabIndex        =   25
      Top             =   2640
      Width           =   10110
   End
End
Attribute VB_Name = "ConsultarEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ncodproduto As Double

Private Sub btExibir_Click()
On Error GoTo skskjd
        If data10.Recordset.RecordCount > o Then
            Label6 = "Informações:"
            Label8 = "Informações:"
            If optExibir(0).Value = True Then
                adoConsulta.RecordSource = "SELECT TOP 1 dadosorc.codigo AS Codigoorc, dadosorc.data, cadproduto.Codigo, itensorc.quantidade, dadosorc.codcliente, dadosorc.cliente, dadosorc.codvendedor, " & _
                "dadosorc.vendedor FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN dadosorc INNER JOIN " & _
                "itensorc ON dadosorc.codigo = itensorc.codigo ON itensgradeproduto.chaveunica = itensorc.codprod WHERE (dadosorc.recebido = 'S') " & _
                "AND cadproduto.Codigo=" & data10.Recordset!codpord & " " & _
                "GROUP BY dadosorc.data, dadosorc.codigo, cadproduto.Codigo, itensorc.quantidade, dadosorc.codcliente, dadosorc.cliente, dadosorc.codvendedor, dadosorc.vendedor ORDER BY dadosorc.data"
                adoConsulta.Refresh
                If adoConsulta.Recordset.RecordCount > 0 Then
                    Label6 = "Informações da Última Venda"
                    adoConsulta.Recordset.MoveFirst
                    lbInformações.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Codigo da Venda: " & adoConsulta.Recordset!CODIGOORC & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Quantidade Vendida: " & adoConsulta.Recordset!quantidade & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Cliente: " & adoConsulta.Recordset!codcliente & " - " & adoConsulta.Recordset!cliente & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Vendedor: " & adoConsulta.Recordset!CODVENDEDOR & " - " & adoConsulta.Recordset!vendedor
                Else
                    lbInformações.Caption = "Nenhuma Venda Encontrada."
                End If
            ElseIf optExibir(1).Value = True Then
                adoConsulta.RecordSource = "SELECT     TOP 1 DadosTransf.codigo AS CODTRANSF, DadosTransf.data, cadproduto.Codigo, ItensMovTrans.quantidade, DadosTransf.resposavel, DadosTransf.lojadestino, Lojas.Nome " & _
                "FROM cadproduto INNER JOIN itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN DadosTransf INNER JOIN " & _
                "ItensMovTrans ON DadosTransf.codigo = ItensMovTrans.codigo ON itensgradeproduto.chaveunica = ItensMovTrans.codprod INNER JOIN Lojas ON DadosTransf.lojadestino = Lojas.codigo " & _
                "WHERE (cadproduto.Codigo = " & data10.Recordset!codpord & ") AND  (DadosTransf.feito = 'S') GROUP BY DadosTransf.codigo, DadosTransf.data, cadproduto.Codigo, DadosTransf.resposavel, " & _
                "ItensMovTrans.quantidade, DadosTransf.resposavel, DadosTransf.lojadestino, Lojas.Nome ORDER BY DadosTransf.data DESC"
                adoConsulta.Refresh
                If adoConsulta.Recordset.RecordCount > 0 Then
                    Label6 = "Informações da Última Transferência"
                    adoConsulta.Recordset.MoveFirst
                    lbInformações.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Codigo da Transferência: " & adoConsulta.Recordset!CODTRANSF & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Quantidade Transferida: " & adoConsulta.Recordset!quantidade & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Loja de Destino: " & adoConsulta.Recordset!lojadestino & " - " & adoConsulta.Recordset!nome & vbCrLf
                    lbInformações.Caption = lbInformações.Caption & "  Responsável: " & adoConsulta.Recordset!resposavel
                End If
            End If
            adoConsulta.RecordSource = "SELECT TOP 1 dadosPed.codigo AS CodPedido, dadosPed.data, cadproduto.Codigo, cadproduto.nome, ItensPed.quantidade, dadosPed.codvendedor, " & _
            "dadosPed.vendedor, dadosPed.codcliente, dadosPed.cliente FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN dadosPed INNER JOIN " & _
            "ItensPed ON dadosPed.codigo = ItensPed.codigo ON itensgradeproduto.chaveunica = ItensPed.codprod WHERE (dadosPed.recebido = 'S') AND cadproduto.Codigo=" & data10.Recordset!codpord & " " & _
            "GROUP BY dadosPed.data, dadosPed.codigo, cadproduto.Codigo, cadproduto.nome, ItensPed.quantidade, dadosPed.codvendedor, dadosPed.vendedor, " & _
            "dadosPed.codcliente, dadosPed.cliente, dadosPed.recebido ORDER BY dadosPed.data DESC"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount > 0 Then
                Label8 = "Informações da Última Compra"
                adoConsulta.Recordset.MoveFirst
                lbInfCompra.Caption = " Data : " & adoConsulta.Recordset!Data & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Codigo da Nota: " & adoConsulta.Recordset!CodPedido & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Quantidade Comprada: " & adoConsulta.Recordset!quantidade & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Fornecedor: " & adoConsulta.Recordset!codcliente & " - " & adoConsulta.Recordset!cliente & vbCrLf
                lbInfCompra.Caption = lbInfCompra.Caption & "  Comprador: " & adoConsulta.Recordset!CODVENDEDOR & " - " & adoConsulta.Recordset!vendedor
            End If
        End If
Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
        DoEvents
        If data10.Recordset.RecordCount > 0 Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            DoEvents
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
            DoEvents
        End If
        gradedeprodutos.Columns(0).Width = 500
        gradedeprodutos.Columns(1).Width = 1500
        gradedeprodutos.Columns(2).Visible = False
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1500
        gradedeprodutos.Columns(5).Width = 500
        gradedeprodutos.Columns(6).Width = 500
        gradedeprodutos.Columns(7).Width = 1000
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Width = 700
        gradedeprodutos.Columns(9).Width = 1000
        gradedeprodutos.Refresh
        DoEvents
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
    RelPosEst.TIPO = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command5_Click()
    RelPosEst.TIPO = "POSESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   gradedeprodutos.SetFocus
   SendKeys "{home}"
End If
If KeyAscii = 13 Then
   gradedeprodutos.SetFocus
   SendKeys "{right}"
End If
If KeyAscii = vbKeyBack Then
   Text3.SetFocus
End If
End Sub


Private Sub DBGRID5_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skskjd
        If data10.Recordset.RecordCount > 0 Then
            DoEvents
            lbInformações.Caption = ""
            lbInfCompra.Caption = ""
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Refresh
            DoEvents
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            gradedeprodutos.Columns(9).Width = 1000
            gradedeprodutos.Refresh
            DoEvents
            If Not data10.Recordset.EOF Then
                If Len(data10.Recordset!foto) = 0 Then
                    Me.picimagem.Picture = LoadPicture("")
                End If
            End If
            Label6 = "Informações:"
            Label8 = "Informações:"
        End If
Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skskjd

    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    itenstabpreco.Refresh
    Label6 = "Informações:"
    Label8 = "Informações:"
    CODGRUPO.Text = "0"
    grupoatual.Text = "TODOS"
    CODSUBGRUPO.Text = "0"
    DataCombo1 = "TODOS"
    CODFORN.Text = "0"
    DataCombo2 = "TODOS"
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    Grupo.Refresh
    
    If Text1 = "S" Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
        If tabeladepreco.Recordset.RecordCount = 0 Then
           MsgBox "Não existe tabela de Preço.", vbCritical
           Unload Me
           Exit Sub
        Else
            tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            gradedeprodutos.Columns(9).Width = 1000
            gradedeprodutos.Refresh
        End If
        Text3.SetFocus
    Else
        Text1 = "S"
    End If

Exit Sub
skskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
   Produto = ""
   Produto.SetFocus
End If
End Sub

Function CriaPrecosDaTabela(nCodigoProdutoGrade As Double) As Integer
On Error GoTo dkdfkj

grade2.RecordSource = "select * from itensgradeproduto where codigo=" & nCodigoProdutoGrade
grade2.Refresh
If grade2.Recordset.RecordCount > 0 Then
   With grade2.Recordset
        .MoveFirst
        While Not .EOF
                  nChaveunica = !chaveunica
                  With itenstabpreco.Recordset
                       itenstab2.RecordSource = "select chaveunica from itenstabelapreco  where codigoproduto=" & nChaveunica & " and codigo=" & Val(TABELAATIVA)
                       itenstab2.Refresh
                       If itenstab2.Recordset.RecordCount = 0 Then
                          .AddNew
                          !CodigoProduto = nChaveunica
                          !precovenda = 0
                          !Codigo = Val(TABELAATIVA)
                       .Update
                       End If
                  End With
                  .MoveNext
        Wend
   End With
End If
CriaPrecos = 0

Exit Function
dkdfkj:
MsgBox Err.Description
Resume Next
End Function



Private Sub tabelaPrecoAtiva_Change()
On Error GoTo skjsdjksd
    If Not tabeladegrades.Recordset.EOF Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho, itensgradeproduto.estoqueinicial as Estoque ,  itenstabelapreco.precovenda as Preço, itensgradeproduto.codigo as codigo    FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
            gradedeprodutos.Columns(0).Width = 800
            gradedeprodutos.Columns(1).Width = 800
            gradedeprodutos.Columns(2).Visible = False
            gradedeprodutos.Columns(3).Width = 1500
            gradedeprodutos.Columns(4).Width = 1500
            gradedeprodutos.Columns(5).Width = 1000
            gradedeprodutos.Columns(6).Width = 1000
            gradedeprodutos.Columns(7).Width = 1000
            gradedeprodutos.Columns(7).NumberFormat = "0.00 "
            gradedeprodutos.Columns(7).Alignment = dbgRight
            gradedeprodutos.Columns(8).Width = 700
            'gradedeprodutos.Columns(9).Width = 1000
            gradedeprodutos.Refresh
    End If
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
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
            
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
        End If
        gradedeprodutos.SetFocus
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
If KeyAscii = 27 Then
    Command1_Click
    Exit Sub
End If

If KeyAscii = 13 Then
    ncodproduto = 0
    lbInformações.Caption = ""
    lbInfCompra.Caption = ""
    If Trim(Text3.Text) Like "*#*" And InStr(1, Text3.Text, " ") = 0 Then
          tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                        "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                        "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                        "WHERE REFERENCIA ='" & Text3.Text & "' AND  itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
          tabeladegrades.Refresh
          If tabeladegrades.Recordset.RecordCount > 0 Then
             ncodproduto = tabeladegrades.Recordset!Codigo
          Else
             If tabeladegrades.Recordset.RecordCount = 0 Then
                tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                              "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                              "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                              "WHERE CODBARRAINT ='" & Val(Text3.Text) & "' AND  itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                tabeladegrades.Refresh
                If tabeladegrades.Recordset.RecordCount > 0 Then
                   ncodproduto = tabeladegrades.Recordset!Codigo
                Else
                   If tabeladegrades.Recordset.RecordCount = 0 Then
                      tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                                    "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                                    "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                                    "WHERE CODBARRAFORN ='" & Val(Text3.Text) & "' AND  itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                      tabeladegrades.Refresh
                      If tabeladegrades.Recordset.RecordCount > 0 Then
                         ncodproduto = tabeladegrades.Recordset!Codigo
                      Else
                         If tabeladegrades.Recordset.RecordCount = 0 Then
                            If Len(Trim(Text3.Text)) < 10 Then
                               data10.RecordSource = "select chaveunica AS CheveProd, Codigo AS codpord,* from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(Text3.Text)
                               data10.Refresh
                               With data10.Recordset
                                    If .RecordCount = 0 Then
                                           MsgBox "Produto não Localizado", vbCritical, "DinnamuS - Preços"
                                           Exit Sub
                                    End If
                                    If data10.Recordset!bloqueado = True Then
                                           MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                           Exit Sub
                                    End If
                                    Dim nCodigoProdutosgrade As Double
                                    nCodigoProdutosgrade = data10.Recordset!chaveunica
                                    grade2.RecordSource = "SELECT CHAVEUNICA FROM ITENSGRADEPRODUTO WHERE CODIGO=" & nCodigoProdutosgrade
                                    grade2.Refresh
                                    If tabeladegrades.Recordset.RecordCount <> grade2.Recordset.RecordCount Then
                                       nRet = CriaPrecosDaTabela(data10.Recordset!chaveunica)
                                       tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                                                     "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                                                     "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                                                     "WHERE  itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY itensgradeproduto.cor,itensgradeproduto.chaveunica"
                                       tabeladegrades.Refresh
                                    End If
                                    gradedeprodutos.Columns(0).Width = 500
                                    gradedeprodutos.Columns(1).Width = 1500
                                    gradedeprodutos.Columns(2).Visible = False
                                    gradedeprodutos.Columns(3).Width = 1500
                                    gradedeprodutos.Columns(4).Width = 1500
                                    gradedeprodutos.Columns(5).Width = 500
                                    gradedeprodutos.Columns(6).Width = 500
                                    gradedeprodutos.Columns(7).Width = 1000
                                    gradedeprodutos.Columns(7).NumberFormat = "0.00 "
                                    gradedeprodutos.Columns(7).Alignment = dbgRight
                                    gradedeprodutos.Columns(8).Width = 700
                                    gradedeprodutos.Columns(9).Width = 1000
                                    gradedeprodutos.Refresh
                                    SendKeys "{DOWN}"
                                    gradedeprodutos.SetFocus
                                   Exit Sub
                               End With
                            End If
                         End If
                      End If
                   End If
                End If
             End If
        End If
        TECLAENTER = "N"
        SendKeys "{DOWN}"
    End If
    
    If Val(ncodproduto) > 0 Then
        data10.RecordSource = "select chaveunica AS CheveProd, Codigo AS codpord,* from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & ncodproduto & " ORDER BY nome"
        data10.Refresh
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                      "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                      "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                      "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
        tabeladegrades.Refresh
        gradedeprodutos.Columns(0).Width = 500
        gradedeprodutos.Columns(1).Width = 1500
        gradedeprodutos.Columns(2).Visible = False
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1500
        gradedeprodutos.Columns(5).Width = 500
        gradedeprodutos.Columns(6).Width = 500
        gradedeprodutos.Columns(7).Width = 1000
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Width = 700
        gradedeprodutos.Columns(9).Width = 1000
        gradedeprodutos.Refresh
        Exit Sub
    End If
    If Val(ncodproduto) = 0 Then
        If Val(Trim(CODFORN.Text)) <> 0 Then
              strSQL = "SELECT cadproduto.chaveunica AS CheveProd, cadproduto.loja AS LojaProd, cadproduto.Codigo AS codpord, cadproduto.nome, cadproduto.grupo, " & _
                       "cadproduto.subgrupo,cadproduto.foto, Fornecedores.idunico, Fornecedores.CODIGO AS CodFornc, Fornecedores.NOME AS nomeFornec " & _
                       "FROM cadproduto INNER JOIN forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo INNER JOIN " & _
                       "Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico " & _
                       "WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & Form1.lojaAtual.Recordset!Codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN) & _
                       " ORDER BY nome"
        Else
              strSQL = "SELECT chaveunica AS CheveProd, loja AS LojaProd, Codigo AS codpord, nome, grupo, subgrupo, foto " & _
                       "FROM  cadproduto WHERE cadproduto.nome like '" & Text3 & "%' AND cadproduto.loja = " & Form1.lojaAtual.Recordset!Codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & _
                       " ORDER BY nome"
        End If
        data10.RecordSource = strSQL
        data10.Refresh
        If data10.Recordset.RecordCount <= 0 Then
            data10.RecordSource = "SELECT * FROM cadproduto WHERE codigo<0"
            data10.Refresh
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CHAVEUNICA IS NULL"
            tabeladegrades.Refresh
        Else
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.codigo AS CODIGO, itensgradeproduto.referencia AS REF, itensgradeproduto.chaveunica AS CHAVEUNICA, itensgradeproduto.codbarraforn AS [COD FORNECEDOR], itensgradeproduto.codbarraint AS [COD INTERNO], itensgradeproduto.cor AS Cor, " & _
                                          "itensgradeproduto.tamanho AS Tamanho, Itenstabelapreco.PRECOVENDA AS Venda, itensgradeproduto.estoqueinicial AS Estoque, Tabeladepreco.Descricao AS Tabela FROM itensgradeproduto INNER JOIN " & _
                                          "Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto INNER JOIN Tabeladepreco ON Itenstabelapreco.Codigo = Tabeladepreco.chaveunica " & _
                                          "WHERE itensgradeproduto.LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND itensgradeproduto.CODIGO=" & data10.Recordset!CheveProd
            tabeladegrades.Refresh
        End If
        gradedeprodutos.Columns(0).Width = 800
        gradedeprodutos.Columns(1).Width = 1500
        gradedeprodutos.Columns(2).Visible = False
        gradedeprodutos.Columns(3).Width = 1500
        gradedeprodutos.Columns(4).Width = 1500
        gradedeprodutos.Columns(5).Width = 500
        gradedeprodutos.Columns(6).Width = 500
        gradedeprodutos.Columns(7).Width = 1000
        gradedeprodutos.Columns(7).NumberFormat = "0.00 "
        gradedeprodutos.Columns(7).Alignment = dbgRight
        gradedeprodutos.Columns(8).Width = 700
        gradedeprodutos.Columns(9).Width = 1000
        gradedeprodutos.Refresh
    End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DKJGFKJ
If KeyCode = vbKeyDown Then

    DBGRID5.SetFocus
    SendKeys "{Home}"

End If
Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !nome
              codfornreal = !idunico
              Command1.SetFocus
              
           End If
      End With
   Else
      DataCombo2.SetFocus
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With

Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With
Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
        CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !Codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If
Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       DBGRID5.SetFocus
       SendKeys "{right}"
       Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
                MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
                DataCombo2 = ""
            Else
                CODFORN = !Codigo
                codfornreal = !idunico
                DBGRID5.SetFocus
                SendKeys "{right}"
            End If
       End With
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If
End Sub

Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      CODSUBGRUPO.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !Codigo
                   CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub



