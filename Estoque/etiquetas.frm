VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{2200CD23-1176-101D-85F5-0020AF1EF604}#1.7#0"; "barcod32.ocx"
Begin VB.Form etiqueta 
   BackColor       =   &H80000012&
   Caption         =   "Impressão de Etiquetas"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "etiquetas.frx":0000
   LinkTopic       =   "Form7"
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "etiquetas.frx":1E5A
      Height          =   7485
      Left            =   105
      TabIndex        =   7
      Top             =   930
      Width           =   9870
      _ExtentX        =   17410
      _ExtentY        =   13203
      _Version        =   393216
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
      Caption         =   "Itens Selecionados para Impressão"
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Cod.Barra"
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
         DataField       =   "tam"
         Caption         =   "Tamanho"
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
         DataField       =   "cor"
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
      BeginProperty Column04 
         DataField       =   "qt"
         Caption         =   "Qt.Etiq."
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
            ColumnWidth     =   1305,071
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4635,213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   975,118
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdLocalizarProdutos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   10125
      Picture         =   "etiquetas.frx":1E70
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   1095
      Width           =   1575
   End
   Begin VB.CommandButton cmdCarregarItensNota 
      Caption         =   "Gerar Etiq. da Nota"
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
      Left            =   9210
      TabIndex        =   23
      Top             =   585
      Width           =   2550
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      DataField       =   "IMAGEM"
      DataSource      =   "tabetiqueta"
      Height          =   945
      Left            =   5415
      ScaleHeight     =   945
      ScaleWidth      =   2595
      TabIndex        =   18
      Top             =   6540
      Visible         =   0   'False
      Width           =   2595
   End
   Begin VB.ComboBox cbCampos 
      Height          =   315
      ItemData        =   "etiquetas.frx":20FF
      Left            =   7485
      List            =   "etiquetas.frx":210F
      TabIndex        =   21
      Text            =   "CODBARRAINT"
      Top             =   585
      Width           =   1695
   End
   Begin MSDataListLib.DataCombo nomeloja 
      Bindings        =   "etiquetas.frx":214D
      Height          =   315
      Left            =   3645
      TabIndex        =   20
      Top             =   225
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin VB.TextBox mensagem 
      Height          =   345
      Left            =   7500
      TabIndex        =   16
      Top             =   195
      Width           =   4245
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "etiquetas.frx":2160
      Left            =   90
      List            =   "etiquetas.frx":218E
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   240
      Width           =   2640
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   7665
      Top             =   5310
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "etiqueta01.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Limpar Itens"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   10125
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5255
      Width           =   1575
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00000000&
      Caption         =   "Etiq. Com Preço"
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
      Height          =   330
      Left            =   90
      TabIndex        =   11
      Top             =   570
      Value           =   1  'Checked
      Width           =   1950
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "etiquetas.frx":2256
      Height          =   2715
      Left            =   5640
      TabIndex        =   6
      Top             =   945
      Visible         =   0   'False
      Width           =   4110
      _ExtentX        =   7250
      _ExtentY        =   4789
      _Version        =   393216
      AllowUpdate     =   0   'False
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
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "etiquetas.frx":2273
      Height          =   2715
      Left            =   105
      TabIndex        =   5
      Top             =   945
      Visible         =   0   'False
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   4789
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   945,071
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3764,977
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   3435
      Top             =   2895
      Width           =   2160
      _ExtentX        =   3810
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   10125
      Picture         =   "etiquetas.frx":228E
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7335
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Imprime"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   10125
      Picture         =   "etiquetas.frx":26D0
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3175
      Width           =   1575
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   2640
      TabIndex        =   0
      Top             =   3720
      Visible         =   0   'False
      Width           =   2970
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   330
      Left            =   8160
      Top             =   2535
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
   Begin MSAdodcLib.Adodc selecao 
      Height          =   330
      Left            =   8235
      Top             =   2625
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from etiquetaselecao where codigo=null"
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
   Begin VB.TextBox Text2 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   6270
      TabIndex        =   4
      Top             =   2715
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   9150
      Top             =   2505
   End
   Begin MSAdodcLib.Adodc etiquetas 
      Height          =   330
      Left            =   1125
      Top             =   1125
      Width           =   2160
      _ExtentX        =   3810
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from etiquetas "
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
      Bindings        =   "etiquetas.frx":2B12
      Height          =   315
      Left            =   3645
      TabIndex        =   9
      Top             =   585
      Width           =   2250
      _ExtentX        =   3969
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
      Left            =   8385
      TabIndex        =   10
      Top             =   4800
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   3135
      Top             =   2220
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
   Begin MSAdodcLib.Adodc tabetiqueta 
      Height          =   330
      Left            =   645
      Top             =   1050
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from codigobarra where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosetiqueta 
      Height          =   330
      Left            =   465
      Top             =   1170
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosetiqueta where id=null"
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
   Begin MSAdodcLib.Adodc loja 
      Height          =   330
      Left            =   570
      Top             =   1275
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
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
   Begin BarcodLib.Barcod Barcod1 
      Height          =   945
      Left            =   1515
      TabIndex        =   24
      Top             =   6795
      Width           =   1950
      _Version        =   65543
      _ExtentX        =   3440
      _ExtentY        =   1667
      _StockProps     =   75
      BackColor       =   16777215
      BarWidth        =   0
      Direction       =   0
      Style           =   3
      UPCNotches      =   3
      Alignment       =   0
      Extension       =   ""
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Tabela de Preço"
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
      Height          =   300
      Left            =   1695
      TabIndex        =   19
      Top             =   630
      Width           =   2085
   End
   Begin VB.Label Label6 
      BackColor       =   &H00000000&
      Caption         =   "Campo Exibido"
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
      Height          =   300
      Left            =   6045
      TabIndex        =   22
      Top             =   630
      Width           =   1365
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Mensagem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   225
      Left            =   6420
      TabIndex        =   17
      Top             =   255
      Width           =   2130
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Loja"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   225
      Left            =   3105
      TabIndex        =   15
      Top             =   255
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo de Etiqueta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   225
      Left            =   120
      TabIndex        =   13
      Top             =   45
      Width           =   2130
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo de Barra"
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
      Height          =   255
      Left            =   135
      TabIndex        =   8
      Top             =   8070
      Width           =   1875
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar Descrição/Codigo"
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
      Height          =   255
      Left            =   225
      TabIndex        =   1
      Top             =   3780
      Width           =   2595
   End
End
Attribute VB_Name = "etiqueta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Public Barcod1 As New Barcod
Public dDaoEtiq As New DAO_DinnamuS.conexao
Public nCodigoNota As Long
Public bActiveForm As Boolean
Public clCodigoSequencias As New Collection
Public nCodigoChaveUnica As Integer

Private Sub cmdCarregarItensNota_Click()
On Error GoTo sdkjskj

If nCodigoNota > 0 Then
    MsgBox "Os itens da Nota " & nCodigoNota & " Ja estão carregados. Limpe os itens para carregar outra nota", vbExclamation
    Exit Sub
End If
ConsultaOrc.opcao = "ET"
ConsultaOrc.Show 1
If nCodigoNota > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dDaoEtiq.GerarResultSet("select cp.chaveunica CP_Chaveunica,ig.chaveunica IG_Chaveunica, ip.quantidade from itensgradeproduto ig inner join cadproduto cp on cp.chaveunica=ig.codigo inner join itensped ip on ip.codprod=ig.chaveunica where ip.codigo=" & nCodigoNota & " order by ip.idunico")
   If rstTmp.RecordCount > 0 Then
      rstTmp.MoveFirst
      While Not rstTmp.EOF
      
            datPrimaryrs.RecordSource = "select * from cadproduto where chaveunica =" & rstTmp.Fields("cp_chaveunica").Value
            datPrimaryrs.Refresh
            
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.chaveunica=" & rstTmp.Fields("IG_Chaveunica").Value & " AND itensgradeproduto.loja=" & RetornaCodigoLojaMatriz & " ORDER BY ITENSGRADEPRODUTO.COR,ITENSGRADEPRODUTO.TAMANHO"
            tabeladegrades.Refresh
            
            InserirItem rstTmp.Fields("Quantidade").Value
            
            rstTmp.MoveNext
            
      Wend
      
      Text2_Change
   End If
   
   
   
End If


Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub cmdLocalizarProdutos_Click()
On Error GoTo skdjskdj

Dim pProduto As New Produto
Dim nQt As Currency
Dim clListaProduto As New Collection
SendKeys "{backspace}"

Set clListaProduto = FuncoesExtras_LocalizarListaProduto( _
RetornaCodigoLojaMatriz, tabeladepreco.Recordset!CHAVEUNICA, ".", RetornaCodigoFilialPadrao(Form1.lojaAtual.Recordset!codigo))
     
If clListaProduto.Count > 0 Then
    If Not IncluirItemNoGrid(clListaProduto) Then
        MsgBox "Não foi possível incluir o produto no grid", vbExclamation
       Exit Sub
    Else
      Set clListaProduto = New Collection
      SendKeys "{right}" + "{right}" + "{right}" + "{right}"
    End If
End If





Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub
Function IncluirItemNoGrid(clpProduto As Collection) As Boolean
On Error GoTo dkfjdkjfk
Dim pProduto As New Produto

For i = 1 To clpProduto.Count
    Set pProduto = clpProduto(i)
    selecao.Recordset.AddNew
    selecao.Recordset!codbarra = pProduto.IG_CodBarraInt  'tabeladegrades.Recordset!CodBarraInt
    selecao.Recordset!codigo = pProduto.IG_ChaveUnica   'tabeladegrades.Recordset!CHAVEUNICA
    selecao.Recordset!descricao = pProduto.CP_Nome  'datPrimaryrs.Recordset!Nome
    selecao.Recordset!COR = pProduto.IG_NomeCor   'tabeladegrades.Recordset!COR
    selecao.Recordset!Tam = pProduto.IG_CodTam    'tabeladegrades.Recordset!Tamanho
    If Check1.Value = 1 Then
      selecao.Recordset!preco = pProduto.ITP_PrecoVenda  'tabeladegrades.Recordset!venda
    End If
    
    If cbCampos = "CODBARRAINT" Then
       cCodBarraInt = pProduto.IG_CodBarraInt  'tabeladegrades.Recordset!CodBarraInt
    ElseIf cbCampos = "CODBARRAFORN" Then
           cCodBarraInt = pProduto.IG_CodBarraForn 'tabeladegrades.Recordset!codbarraforn
    ElseIf cbCampos = "REFERENCIA" Then
           cCodBarraInt = pProduto.IG_Referencia 'tabeladegrades.Recordset!Referencia
    ElseIf cbCampos = "CODIGO SEQUENCIAL" Then
            cCodBarraInt = pProduto.CP_Codigo  'datPrimaryRs.Recordset!codigo
    End If
    
    selecao.Recordset!QT = pProduto.IG_QuantidadeInformada
    selecao.Recordset!codbarra = Trim(cCodBarraInt)
    selecao.Recordset.Update
    
Next
Set clpProduto = New Collection

IncluirItemNoGrid = True

Exit Function
dkfjdkjfk:
MsgBox Err.Description
Resume Next
End Function

Private Sub Command1_Click()
On Error GoTo DKDFJK

If Len(Trim(Combo1)) = 0 Then
   MsgBox "Escolha o modelo da etiqueta !!!!", vbInformation, "Modelo de Etiqueta"
   Exit Sub
End If

 If Not Command1.Enabled Then Exit Sub
 
 
 dDaoEtiq.ExecutaSQL "delete from codigobarra where sequencia=" & nCodigoChaveUnica
 'tabetiqueta.RecordSource = "select * from codigobarra where sequencia = " & nCodigoChaveUnica
 'tabetiqueta.Refresh
 
 'With tabetiqueta.Recordset
 '
 '    If .RecordCount > 0 Then
 '       .MoveFirst
 '       While Not .EOF
 '                 .Delete
 '                 .MoveNext
 ''       Wend
 '
 '    End If
'End With

Command1.Enabled = False
 

With selecao.Recordset

     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 nQtEtiqueta = selecao.Recordset!QT
                 While nQtEtiqueta > 0
                      With tabetiqueta.Recordset
                          Barcod1.Caption = Trim(selecao.Recordset!codbarra)
                          .AddNew
                          !sequencia = nCodigoChaveUnica
                          !codigo = selecao.Recordset!codigo
                          !descricao = selecao.Recordset!descricao
                          !Tam = selecao.Recordset!Tam
                          !COR = selecao.Recordset!COR
                          !preco = selecao.Recordset!preco
                          !msg1 = nomeloja
                          !msg2 = mensagem
                          
                           TransfereParaControlePicture
                           FileToBlob !imagem, App.Path & "\SavedBarcode.bmp"
                           
                          
                          !codbarra = Trim(selecao.Recordset!codbarra)
                          .Update
                      End With
                      nQtEtiqueta = nQtEtiqueta - 1
                 Wend
                .MoveNext
        Wend
     Else
        MsgBox "Lista de etiquetas vazia", vbInformation
        Command1.Enabled = True
 

        Exit Sub
     End If
End With



CrystalReport1.WindowState = crptMaximized
CrystalReport1.WindowShowPrintSetupBtn = True
 


CrystalReport1.WindowState = crptMaximized
If Combo1 = "1º-(1x1 - 4 cm)" Then
   CrystalReport1.ReportFileName = "etiqueta01.rpt"
ElseIf Combo1 = "2º-(10 x 3 10 cm)" Then
   CrystalReport1.ReportFileName = "etiqueta02.rpt"
ElseIf Combo1 = "3º-(1 x 2 6 cm)" Then
   CrystalReport1.ReportFileName = "etiqueta03.rpt"
ElseIf Combo1 = "4º-(5 x 8 10 cm)" Then
   CrystalReport1.ReportFileName = "etiqueta04.rpt"
ElseIf Combo1 = "5º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta05.rpt"
ElseIf Combo1 = "6º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta06.rpt"
ElseIf Combo1 = "7º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta07.rpt"
ElseIf Combo1 = "8º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta08.rpt"
ElseIf Combo1 = "9º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta09.rpt"
ElseIf Combo1 = "10º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta10.rpt"
ElseIf Combo1 = "11º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta11.rpt"
ElseIf Combo1 = "12º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta12.rpt"
ElseIf Combo1 = "13º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta13.rpt"
ElseIf Combo1 = "14º-(Extra)" Then
   CrystalReport1.ReportFileName = "etiqueta14.rpt"
   
End If

LogarRelatorio CrystalReport1

CrystalReport1.SelectionFormula = "{codigobarra.sequencia}=" & nCodigoChaveUnica
CrystalReport1.Action = 1
Command1.Enabled = True
Exit Sub
DKDFJK:
Command1.Enabled = True
MsgBox Err.Description


 
End Sub



Private Sub Command2_Click()
Unload Me
End Sub

Private Sub datPrimaryRs_Reposition()
   If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
               tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & datPrimaryrs.Recordset!codigo & "'"
               
               tabeladegrades.Refresh
              
             End If
End Sub

 

Private Sub Command3_Click()
On Error GoTo sdkdfjk

 

'dadosetiqueta.RecordSource = "select * from itensgradeproduto"
'dadosetiqueta.Refresh'

'With dadosetiqueta.Recordset
'     .MoveFirst
'     While Not .EOF
'               cCodbarraint = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(Str(!CHAVEUNICA))
'               cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
'               !codbarraint = cCodbarraint
'               .Update
'
'               .MoveNext
'     Wend
'
'End With


            
nCodigoNota = 0

 dadosetiqueta.Refresh
  With dadosetiqueta.Recordset
       .AddNew
       !Data = Date
       .Update
       nCodigoChaveUnica = !ID
       clCodigoSequencias.Add nCodigoChaveUnica
  End With
 
 
 

selecao.RecordSource = "select * from etiquetaselecao where sequencia=" & nCodigoChaveUnica
selecao.Refresh
With selecao.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  .Delete
                  .MoveNext
        Wend
     End If
End With


Exit Sub
sdkdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_Click()

End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   gradedeprodutos_KeyPress (13)
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)

'Dim teste As New Barcod
'BarcodLib

If bActiveForm Then
   Exit Sub
End If


If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If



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
 
 
 dadosetiqueta.Refresh
  With dadosetiqueta.Recordset
       .AddNew
       !Data = Date
       .Update
       nCodigoChaveUnica = !ID
       clCodigoSequencias.Add nCodigoChaveUnica
  End With
 
 
nomeloja = Form1.lojaAtual.Recordset!Nome

selecao.RecordSource = "select * from etiquetaselecao where sequencia=" & nCodigoChaveUnica
selecao.Refresh
With selecao.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  .Delete
                  .MoveNext
        Wend
     End If
End With

Barcod1.Style = msSEAN13

bActiveForm = True

End Sub
Function ExcluirEtiquetas() As Boolean
On Error GoTo sdkjskjd

AbrirConexaoUniversal True

For i = 1 To clCodigoSequencias.Count

    cnConexaoUniversal.Execute ("delete from dadosetiqueta where id=" & clCodigoSequencias(i))
    
    cnConexaoUniversal.Execute ("delete from codigobarra where sequencia=" & clCodigoSequencias(i))
    

Next

FechaConexaoUniversal False, True

ExcluirEtiquetas = True


Exit Function
sdkjskjd:
MsgBox Err.Description
End Function

Private Sub Form_Load()
dDaoEtiq.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
ExcluirEtiquetas
dDaoEtiq.FechaConexaoUniversal , True
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo sjkfdkjdfk
If KeyAscii = 13 Then
               nRet = InputBox("Digite o numero de etiquetas :", "Impressão de Etiquetas", 1)
               If Not IsNull(nRet) Then
                  If nRet = "0" Then Exit Sub
                  
                  InserirItem CInt(nRet)
                  
               End If
                
            End If
            Exit Sub
sjkfdkjdfk:
            MsgBox Err.Description
            
Resume Next
End Sub
Function InserirItem(nRet As Integer) As Boolean
On Error GoTo sdkjsk
selecao.Recordset.AddNew
selecao.Recordset!codbarra = tabeladegrades.Recordset!CodBarraInt
selecao.Recordset!codigo = tabeladegrades.Recordset!CHAVEUNICA
selecao.Recordset!descricao = datPrimaryrs.Recordset!Nome
selecao.Recordset!COR = tabeladegrades.Recordset!COR
selecao.Recordset!Tam = tabeladegrades.Recordset!Tamanho
If Check1.Value = 1 Then
  selecao.Recordset!preco = tabeladegrades.Recordset!venda
End If

If cbCampos = "CODBARRAINT" Then
   cCodBarraInt = tabeladegrades.Recordset!CodBarraInt
ElseIf cbCampos = "CODBARRAFORN" Then
       cCodBarraInt = tabeladegrades.Recordset!codbarraforn
ElseIf cbCampos = "REFERENCIA" Then
       cCodBarraInt = tabeladegrades.Recordset!Referencia
ElseIf cbCampos = "CODIGO SEQUENCIAL" Then
        cCodBarraInt = datPrimaryrs.Recordset!codigo
End If

selecao.Recordset!QT = nRet
selecao.Recordset!codbarra = Trim(cCodBarraInt)
 
selecao.Recordset.Update

InserirItem = True
                  
  Exit Function
sdkjsk:
  MsgBox Err.Description
  
End Function
Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sjkfdkjdfk
  If KeyCode = vbKeyRight Then
               gradedeprodutos.SetFocus
            End If
             If KeyCode = vbKeyLeft Then
               dbgrid1.SetFocus
            End If
            
            
            If KeyCode = 27 Then
               Unload Me
               Exit Sub
            End If
            Exit Sub
sjkfdkjdfk:
            MsgBox Err.Description
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyRight Then
   gradedeprodutos.SetFocus
End If
 If KeyCode = 13 Then
               'If Orcamento.estoque = "N" Then
               '   Timer1.Enabled = False
               '   Unload Me
               '   Exit Sub
               'Else
                  
               'End If
            End If
            
 If KeyCode = 27 Then
    If MsgBox("Confirma a saida da tela de etiqueta ?", vbYesNo) = vbYes Then
       Timer1.Enabled = False
       Unload Me
        Exit Sub
     End If
 End If

 
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 
End Sub

Private Sub nomeloja_Click(Area As Integer)
mensagem = RetornaMensagemLoja(nomeloja.BoundText)
 
End Sub
Private Sub Picture1_Click()
selecao.Recordset!codbarra = Picture1.Image
selecao.Recordset.Update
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
        dbgrid1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  

End Sub
Function LocalizarPelosCamposBase(cTextoBusca As String, nLoja As Integer)
On Error GoTo aksjaksjak
Dim cQueryOriginal As String
cQueryOriginal = tabeladegrades.RecordSource

tabeladegrades.RecordSource = "select codigo from itensgradeproduto where referencia='" & cTextoBusca & "' and loja=" & nLoja & " and jafeito='S'"
tabeladegrades.Refresh

If tabeladegrades.Recordset.RecordCount > 0 Then
   LocalizarPelosCamposBase = tabeladegrades.Recordset!codigo
Else
    tabeladegrades.RecordSource = "select codigo from itensgradeproduto where codbarraint='" & cTextoBusca & "' and loja=" & nLoja & " and jafeito='S'"
    tabeladegrades.Refresh
    If tabeladegrades.Recordset.RecordCount > 0 Then
       LocalizarPelosCamposBase = tabeladegrades.Recordset!codigo
    Else
        tabeladegrades.RecordSource = "select codigo from itensgradeproduto where codbarraforn='" & cTextoBusca & "' and loja=" & nLoja & " and jafeito='S'"
        tabeladegrades.Refresh
        If tabeladegrades.Recordset.RecordCount > 0 Then
           LocalizarPelosCamposBase = tabeladegrades.Recordset!codigo
        End If
    End If
End If


tabeladegrades.RecordSource = cQueryOriginal
tabeladegrades.Refresh




Exit Function
aksjaksjak:
MsgBox Err.Description

End Function

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   gradedeprodutos_KeyPress (13)
End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sjksdkjsdk
            If KeyCode = vbKeyRight Then
               gradedeprodutos.SetFocus
               Exit Sub
            End If
            If KeyCode >= 32 Then
                If Text1 Like "*#*" Then
                   Dim nTotalRegistros As Integer
                   Dim nChaveUnicaProduto As Long
                   nChaveUnicaProduto = LocalizarPelosCamposBase(Text1, RetornaCodigoLojaMatriz)
                   datPrimaryrs.RecordSource = "select * from cadproduto where chaveunica =" & nChaveUnicaProduto
                   datPrimaryrs.Refresh
                   nTotalRegistros = datPrimaryrs.Recordset.RecordCount
                   If nTotalRegistros = 0 Then
                        If Not UCase(Text1) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                           datPrimaryrs.RecordSource = "select * from cadproduto where codigo =" & Text1 & " and loja=" & RetornaCodigoLojaMatriz
                           datPrimaryrs.Refresh
                        End If
                   End If
                Else
                   datPrimaryrs.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & RetornaCodigoLojaMatriz
                   datPrimaryrs.Refresh
                End If
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               dbgrid1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            End If
If KeyCode = 27 Then
      Unload Me
     Exit Sub
 End If
 Exit Sub
sjksdkjsdk:
 MsgBox Err.Description
 Resume Next
End Sub

Private Sub Text2_Change()
 On Error GoTo skjdjksk
            Dim nChaveUnicaProd As Long
            If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
               nChaveUnicaProd = datPrimaryrs.Recordset!CHAVEUNICA
            Else
               nChaveUnicaProd = -1
            End If
            
             tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & nChaveUnicaProd & " AND itensgradeproduto.loja=" & RetornaCodigoLojaMatriz & " ORDER BY ITENSGRADEPRODUTO.COR,ITENSGRADEPRODUTO.TAMANHO"
               tabeladegrades.Refresh
                gradedeprodutos.Columns(0).Visible = False
                gradedeprodutos.Columns(1).Visible = False
                gradedeprodutos.Columns(2).Visible = False
                gradedeprodutos.Columns(3).Visible = False
                gradedeprodutos.Columns(4).Width = 1200
                gradedeprodutos.Columns(5).Width = 1000
                gradedeprodutos.Columns(6).Width = 1200
                gradedeprodutos.Columns(7).Width = 1200
                 
                gradedeprodutos.Columns(6).NumberFormat = "0.00 "
                gradedeprodutos.Columns(6).Alignment = dbgRight

            
            'tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & datPrimaryRs.Recordset!CHAVEUNICA
            'tabeladegrades.Refresh
            
Exit Sub
skjdjksk:
MsgBox Err.Description
Resume Next
 
End Sub

Function TransfereParaControlePicture()
On Error GoTo kfjdkfj
   Picture1.Width = Barcod1.Width
   Picture1.Height = Barcod1.Height
   Picture1.AutoRedraw = True
   DoEvents
   
   Barcod1.PrinterHeight = Barcod1.Height
   Barcod1.PrinterWidth = Barcod1.Width
   Barcod1.PrinterLeft = 0
   Barcod1.PrinterTop = 0
   Barcod1.PrinterScaleMode = 1
   Barcod1.PrinterHDC = Picture1.hDC
   Picture1.Refresh
   If Dir(App.Path & "\SavedBarcode.bmp") <> "" Then
      Kill App.Path & "\SavedBarcode.bmp"
   End If
   SavePicture Picture1.Image, App.Path & "\SavedBarcode.bmp"
   
Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
   
   
End Function
