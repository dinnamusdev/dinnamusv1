VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form ReqMercadorias 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedido de Mercadoria"
   ClientHeight    =   9000
   ClientLeft      =   1095
   ClientTop       =   435
   ClientWidth     =   11880
   Icon            =   "ReqMercadorias.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command7 
      BackColor       =   &H00D8E1E7&
      Caption         =   "&Re-Imprimir"
      Height          =   765
      Left            =   9000
      Picture         =   "ReqMercadorias.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   4380
      Width           =   1095
   End
   Begin VB.Frame famImpressao 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1300
      Left            =   4080
      TabIndex        =   34
      Top             =   2640
      Visible         =   0   'False
      Width           =   4150
      Begin VB.CommandButton Command9 
         BackColor       =   &H00C0C0C0&
         Caption         =   "x"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3920
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   10
         Width           =   255
      End
      Begin VB.OptionButton optImpressora 
         BackColor       =   &H00000000&
         Caption         =   "Papel A4."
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
         Height          =   210
         Index           =   1
         Left            =   0
         TabIndex        =   37
         Top             =   810
         Width           =   1935
      End
      Begin VB.OptionButton optImpressora 
         BackColor       =   &H00000000&
         Caption         =   "Bobina (Mini-impressora)."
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
         Height          =   210
         Index           =   0
         Left            =   0
         TabIndex        =   36
         Top             =   360
         Width           =   2535
      End
      Begin VB.CommandButton btImprimir 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Imprimir - F9"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Image Image1 
         Height          =   1350
         Left            =   0
         Picture         =   "ReqMercadorias.frx":2DF1
         Top             =   0
         Width           =   4125
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3645
      Left            =   120
      TabIndex        =   19
      Top             =   5280
      Width           =   11610
      _ExtentX        =   20479
      _ExtentY        =   6429
      _Version        =   393216
      Style           =   1
      Tabs            =   1
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Registros de Pedidos de Mercadorias Anteriores"
      TabPicture(0)   =   "ReqMercadorias.frx":5BA1
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "CrystalReport1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "dadosetiqueta"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "DataGrid1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "DataGrid2"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "ReqMercadorias.frx":5BBD
         Height          =   1425
         Left            =   225
         TabIndex        =   20
         Top             =   2040
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   2514
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   16231293
         ForeColor       =   -2147483643
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
         AllowDelete     =   -1  'True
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
         BeginProperty Column01 
            DataField       =   "codcor"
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
            DataField       =   "quantidade"
            Caption         =   "Quant."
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
            DataField       =   "preco"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "R$ ##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "total"
            Caption         =   "Total"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00"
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
               Locked          =   -1  'True
               ColumnWidth     =   4559,811
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   810,142
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   854,929
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1530,142
            EndProperty
            BeginProperty Column05 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1739,906
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "ReqMercadorias.frx":5BDE
         Height          =   1455
         Left            =   225
         TabIndex        =   21
         Top             =   480
         Width           =   11160
         _ExtentX        =   19685
         _ExtentY        =   2566
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         BackColor       =   16231293
         ForeColor       =   -2147483643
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
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "data"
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
         BeginProperty Column01 
            DataField       =   "resposavel"
            Caption         =   "Responsável"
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
            Caption         =   "Total"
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
            DataField       =   "codigo"
            Caption         =   "Código"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "R$ ##,##0.00 "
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
               Locked          =   -1  'True
               ColumnWidth     =   1530,142
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3990,047
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1649,764
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1530,142
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc tabetiqueta 
         Height          =   330
         Left            =   8145
         Top             =   -540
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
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
         Left            =   5280
         Top             =   1440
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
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
      Begin Crystal.CrystalReport CrystalReport1 
         Left            =   7560
         Top             =   1200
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
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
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
      Left            =   360
      Picture         =   "ReqMercadorias.frx":5BFF
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   1800
      Picture         =   "ReqMercadorias.frx":67BE
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   3270
      Picture         =   "ReqMercadorias.frx":7232
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   10365
      Picture         =   "ReqMercadorias.frx":7EA8
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   4380
      Width           =   1095
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Index           =   0
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   26
      Top             =   915
      Width           =   960
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Loja de Destino"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   580
      Left            =   5880
      TabIndex        =   22
      Top             =   0
      Width           =   5820
      Begin MSDataListLib.DataCombo DCombo 
         Bindings        =   "ReqMercadorias.frx":8AAA
         Height          =   330
         Index           =   0
         Left            =   840
         TabIndex        =   24
         Top             =   195
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   "Nome"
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
      Begin VB.Label CODIGOLOJA 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   120
         TabIndex        =   23
         Top             =   195
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Loja de Origem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   580
      Left            =   120
      TabIndex        =   14
      Top             =   0
      Width           =   5700
      Begin VB.Label CODIGOLOJADESTINO 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   120
         TabIndex        =   17
         Top             =   195
         Width           =   615
      End
      Begin VB.Label LOJAORIGEM 
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   855
         TabIndex        =   15
         Top             =   195
         Width           =   4740
      End
   End
   Begin VB.CommandButton Command8 
      Caption         =   " &Ped. Anteriores "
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
      Left            =   7320
      Picture         =   "ReqMercadorias.frx":8ABD
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   4380
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ReqMercadorias.frx":9C8D
      Height          =   2565
      Left            =   120
      TabIndex        =   0
      Top             =   1440
      Width           =   11580
      _ExtentX        =   20426
      _ExtentY        =   4524
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   16231293
      ForeColor       =   -2147483643
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "codcor"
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
         DataField       =   "quantidade"
         Caption         =   "Quant."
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
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "R$ ##,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "total"
         Caption         =   "Total"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00"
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
            ColumnWidth     =   4575,118
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1620,284
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1814,74
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   390
      Left            =   2325
      Top             =   1920
      Width           =   1860
      _ExtentX        =   3281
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosTransf where codigo=null"
      Caption         =   "DadosTrans"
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
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   1590
      Top             =   3075
   End
   Begin MSAdodcLib.Adodc Usuarios 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from Usuario"
      Caption         =   "Usuarios"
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
   Begin MSAdodcLib.Adodc data1 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from ItensMovtrans where codigo=null"
      Caption         =   "Itens"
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
   Begin VB.TextBox Situacao 
      Height          =   285
      Left            =   1590
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   3075
      Visible         =   0   'False
      Width           =   420
   End
   Begin MSAdodcLib.Adodc GRADEPRODUTOS 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from ITENSGRADEPRODUTO where codigo=null"
      Caption         =   "Grade"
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
   Begin MSAdodcLib.Adodc PRODUTOS 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from CADPRODUTO where codigo=null"
      Caption         =   "Produtos"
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
   Begin VB.TextBox tipome 
      DataField       =   "tipomov"
      DataSource      =   "datPrimaryRS"
      Height          =   315
      Left            =   1590
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   3075
      Visible         =   0   'False
      Width           =   690
   End
   Begin MSAdodcLib.Adodc Loja 
      Height          =   390
      Left            =   990
      Top             =   1935
      Width           =   1860
      _ExtentX        =   3281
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Loja"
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
   Begin VB.TextBox ret 
      Height          =   285
      Left            =   1590
      TabIndex        =   8
      Top             =   3075
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSAdodcLib.Adodc Carro 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from carro"
      Caption         =   "Carro"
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
   Begin MSAdodcLib.Adodc Motorista 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from motorista"
      Caption         =   "Motorista"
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
   Begin VB.CommandButton Command3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Apaga Item - F8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   8280
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4005
      Width           =   1710
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Apaga Todos - F7"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9990
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4005
      Width           =   1710
   End
   Begin VB.TextBox Caminho 
      Height          =   285
      Left            =   1590
      TabIndex        =   11
      Top             =   3075
      Visible         =   0   'False
      Width           =   1470
   End
   Begin MSComDlg.CommonDialog imprime 
      Left            =   1590
      Top             =   3075
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Arq02 
      Caption         =   "Itens"
      Height          =   315
      Left            =   1590
      TabIndex        =   10
      Top             =   3075
      Visible         =   0   'False
      Width           =   510
   End
   Begin MSAdodcLib.Adodc itenstransconsulta 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from ItensMovtrans where codigo=null"
      Caption         =   "Itens"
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
   Begin MSAdodcLib.Adodc dadostransconsulta 
      Height          =   390
      Left            =   1590
      Top             =   3075
      Width           =   1860
      _ExtentX        =   3281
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosTransf where codigo=null"
      Caption         =   "DadosTrans"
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
   Begin VB.TextBox CODIGOCONSULTA 
      DataField       =   "codigo"
      DataSource      =   "dadostransconsulta"
      Height          =   285
      Left            =   1590
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   3075
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.CommandButton Command1 
      Caption         =   "+"
      Height          =   300
      Left            =   1590
      TabIndex        =   5
      Top             =   3075
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Command6"
      Height          =   405
      Left            =   1590
      TabIndex        =   12
      Top             =   3075
      Width           =   1440
   End
   Begin MSAdodcLib.Adodc itensproduto 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
      Caption         =   "Itens"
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
   Begin MSAdodcLib.Adodc grupos 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from grupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc subGrO 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from subgrupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc subGrD 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from subgrupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from grade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc itensgrade 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from itenstabgrade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc itensgrade2 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from itenstabgrade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc CORES 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from CORES where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc itensmovest 
      Height          =   540
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   953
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
      RecordSource    =   "select * from itensmovestoque where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosmovest 
      Height          =   540
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   953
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
      RecordSource    =   "select * from dadosmoviestoque WHERE CODIGO = NULL order by codigo"
      Caption         =   "dadosMov"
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
   Begin VB.TextBox caminhodestino 
      Height          =   285
      Left            =   1590
      TabIndex        =   18
      Top             =   3075
      Visible         =   0   'False
      Width           =   1470
   End
   Begin MSAdodcLib.Adodc TABELAATIVA 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from TABELADEPRECO"
      Caption         =   "Carro"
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
   Begin MSAdodcLib.Adodc ITENSTABPRECO 
      Height          =   330
      Left            =   1590
      Top             =   3075
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      RecordSource    =   "select * from ITENSTABELAPRECO WHERE CODIGO=NULL"
      Caption         =   "Carro"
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
   Begin Crystal.CrystalReport GuiaDeTransf 
      Left            =   3480
      Top             =   3000
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "GuiaDePedMercadoria.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Left            =   1320
      TabIndex        =   27
      Top             =   915
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo DCombo 
      Bindings        =   "ReqMercadorias.frx":9CA1
      DataField       =   "resposavel"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Index           =   3
      Left            =   2700
      TabIndex        =   28
      Top             =   915
      Width           =   4035
      _ExtentX        =   7117
      _ExtentY        =   582
      _Version        =   393216
      BackColor       =   -2147483643
      ListField       =   "Nome"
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
   Begin VB.Label Label27 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   885
      Left            =   120
      TabIndex        =   33
      Top             =   4320
      Width           =   11580
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Responsável"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   5
      Left            =   2700
      TabIndex        =   9
      Top             =   720
      Width           =   1110
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   1320
      TabIndex        =   4
      Top             =   720
      Width           =   480
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Código:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   720
      Width           =   660
   End
   Begin VB.Label Label1 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   720
      Left            =   120
      TabIndex        =   25
      Top             =   600
      Width           =   6705
   End
End
Attribute VB_Name = "ReqMercadorias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public faznoInicio, nTemProdutoNovo As Integer
Public vImprimeComprovante As Boolean
Public nGrupo, nSubgrupo, nGrade, nTabGrade, nCores As Integer
Public cNomeArquivoProduto, cNomeArquivoGrade, cNomeArquivoGrupo, cNomeArquivoSubGrupo, cNomeArquivoItensGrade, cNomeArquivoCORES, cNomeArquivoTABGrade As String

Private Sub Arq01_Click(nTemProduto As Integer)
On Error GoTo djkdfjk

CAMINHO = CurDir()

nArquivoLivre = FreeFile

cTexto = "DADOSTRANS" & txtFields(0).Text & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

Open CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cTexto For Append Access Write As #nArquivoLivre

    Write #nArquivoLivre, txtFields(0).Text & ";" & Trim(CODIGOLOJA) & ";" & MaskEdBox1.Text & ";" & DCombo(0).Text & ";" & DCombo(3).Text & ";" & DCombo(1).Text & ";" & DCombo(2).Text & ";" & nTemProdutoNovo

Close #nArquivoLivre


FileCopy CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto


Exit Sub
djkdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Arq02_Click()
 On Error GoTo SKJSDJK
nArquivoLivre = FreeFile

cTexto = "ITENSTRANS" & txtFields(0).Text & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

Open CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cTexto For Append Access Write As #nArquivoLivre

With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
         While Not .EOF
                   
             Write #nArquivoLivre, !codigopai & ";" & !descricao & ";" & !codcor & ";" & !codtam & ";" & !quantidade & ";" & !preco & ";" & !Total & ";" & !codprod
                
                   .MoveNext
        Wend
      
     End If

End With
 
Close #nArquivoLivre

FileCopy CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto


 Exit Sub
SKJSDJK:
 MsgBox Err.Description
 Resume Next
 
End Sub

Private Sub btImprimir_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyEscape Then
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh
        famImpressao.Visible = False
        cmdAdd.SetFocus
    ElseIf KeyCode = vbKeyF9 Then
        btImprimir_Click
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command9_Click()
On Error GoTo Erro

        DCombo(0) = ""
        DCombo(3) = ""
        
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh
        famImpressao.Visible = False
        cmdAdd.SetFocus
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And Len(MaskEdBox1.Text) > 0 Then
     DCombo(3).SetFocus
End If
End Sub

Private Sub optImpressora_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyEscape Then
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh
        famImpressao.Visible = False
        cmdAdd.SetFocus
    ElseIf KeyCode = vbKeyF9 Then
        btImprimir_Click
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btImprimir_Click()
On Error GoTo Erro
        
        Dim vTotalLinhas As Integer
        If optImpressora(0).Value = True Then
            If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
                Dim vPortaImpressora As String
                vPortaImpressora = GetImpressoraComprovante()
                If Len(Trim(vPortaImpressora)) > 0 Then
                    Open Trim(vPortaImpressora) For Output As #1
                Else
                    Open "LPT1" For Output As #1
                End If
                Print #1, ""
                Print #1, "Controle do Pedido de Mercadoria nº" & datPrimaryRs.Recordset!codigo
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, "DATA: " & CStr(Format(Date, "dd/mm/yyyy"))
                Print #1, "De: " & Form1.lojaAtual.Recordset!Nome
                Print #1, "Para: " & Trim(DCombo(0).Text)
                Print #1, "Responsável: " & IIf(IsNull(Trim(datPrimaryRs.Recordset!resposavel)) = True, "", datPrimaryRs.Recordset!resposavel)
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "ITENS PEDIDOS:"
                Print #1, ""
                Print #1, "PRODUTO                             QUANTIDADE"
                
                Dim strValor As String
                With data1.Recordset
                     .MoveFirst
                     While Not .EOF
                            cDescricao = Padl(IIf(IsNull(!codigo), " ", Trim(!codigo)), 3, " ")
                            cDescricao = cDescricao & "  " & Trim(Left(Trim(!descricao), 25))
                            strValor = Padl(IIf(IsNull(!quantidade), 0, !quantidade), 0)
                            cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                            cDescricao = cDescricao & strValor
                            Print #1, cDescricao
                            gradeprodutos.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE codigo='" & !codprod & "' AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                            gradeprodutos.Refresh
                            If gradeprodutos.Recordset.RecordCount > 0 Then
                                cDescricao = "  Cod.Barra: " & IIf(IsNull(gradeprodutos.Recordset!codbarraint), " ", Trim(gradeprodutos.Recordset!codbarraint))
                                strValor = "Ref.: " & IIf(IsNull(!ref), " ", Trim(!ref))
                                cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                                cDescricao = cDescricao & strValor
                                Print #1, cDescricao
                            End If
                            .MoveNext
                     Wend
                 End With
                Print #1, ""
                
                Dim vCodTransf As Currency
                vCodTransf = datPrimaryRs.Recordset!codigo
                data1.RecordSource = "select COUNT(Codigo) AS QT from ItensMovTrans where Codigo=" & vCodTransf
                data1.Refresh
                If data1.Recordset.RecordCount > 0 Then
                    Print #1, "NÚMERO DE ITENS: " & CStr(data1.Recordset!QT)
                End If
                data1.RecordSource = "select SUM(Quantidade) AS Total from ItensMovTrans where Codigo=" & vCodTransf
                data1.Refresh
                If data1.Recordset.RecordCount > 0 Then
                    Print #1, "TOTAL DE PRODUTOS: " & CStr(data1.Recordset!Total)
                End If
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, "    --------------------------------------    "
                Print #1, "       Responsável: " & IIf(IsNull(Trim(datPrimaryRs.Recordset!resposavel)) = True, "", datPrimaryRs.Recordset!resposavel)
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, "OBSERVAÇÕES:"
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, "                     Automação DinnamuS 1.0"
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
               Close #1
            End If
        ElseIf optImpressora(1).Value = True Then
               ret = GuiaDeTransf.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
               GuiaDeTransf.SelectionFormula = "{Dadostransf.codigo}=" & datPrimaryRs.Recordset!codigo
               GuiaDeTransf.RetrieveDataFiles
               GuiaDeTransf.Action = 1
        End If
        famImpressao.Visible = False
        DCombo(0) = ""
        DCombo(3) = ""
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODIGOCONSULTA_Change()
On Error GoTo ASHJASHJSD

If dadostransconsulta.Recordset.AbsolutePosition > 0 Then
   itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANS WHERE CODIGO=" & Val(CODIGOCONSULTA)
   itenstransconsulta.Refresh
End If

Exit Sub
ASHJASHJSD:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
On Error GoTo dkfjdkfjdk
  datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & dadostransconsulta.Recordset!codigo
  datPrimaryRs.Refresh
  
  If datPrimaryRs.Recordset.RecordCount > 0 Then
     data1.RecordSource = "select * from ItensMovTrans where codigo=" & dadostransconsulta.Recordset!codigo
     data1.Refresh
     Loja.Recordset.MoveFirst
     Loja.Recordset.Find ("codigo='" & datPrimaryRs.Recordset!lojadestino & "'")
     If Not Loja.Recordset.EOF Then
        DCombo(0).Text = Loja.Recordset!Nome
     End If
     If MsgBox("Confirma a impressão do Comprovante do Pedido de Mercadoria?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
        famImpressao.Visible = True
        If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
            If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
                optImpressora(0).Value = True
                optImpressora(1).Value = False
            ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
                optImpressora(0).Value = False
                optImpressora(1).Value = True
            Else
                optImpressora(0).Value = True
                optImpressora(1).Value = False
            End If
        End If
        btImprimir.SetFocus
     End If
   End If
   
Exit Sub
dkfjdkfjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
 

End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 

Private Sub Command1_Click()
        TipoMovEstoque.Show 1
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command2_Click()
On Error GoTo dfkfdkj
      Dim caminhoatual, cNomeArquivoProduto As String
'If dadostransconsulta.Recordset.RecordCount > 0 Then
        
     SalvarArqMov.Show 1
     nCodigoTransf = dadostransconsulta.Recordset!codigo
     dDataTransf = dadostransconsulta.Recordset!Data
     
     caminhoatual = CurDir() & "\"
     If dadostransconsulta.Recordset!temprodutonovo = 1 Then
     cNomeArquivoProduto = "PRODUTO" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoProduto)) <> cNomeArquivoProduto Then
        MsgBox "O Arquivo " & cNomeArquivoProduto & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoGrade = "ITENSGRADE" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoGrade)) <> cNomeArquivoGrade Then
        MsgBox "O Arquivo " & cNomeArquivoGrade & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoGrupo = "GRUPO" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoGrupo)) <> cNomeArquivoGrupo Then
        MsgBox "O Arquivo " & cNomeArquivoGrupo & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoSubGrupo = "SUBGRUPO" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoSubGrupo)) <> cNomeArquivoSubGrupo Then
        MsgBox "O Arquivo " & cNomeArquivoSubGrupo & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoTABGrade = "GRADE" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoTABGrade)) <> cNomeArquivoTABGrade Then
        MsgBox "O Arquivo " & cNomeArquivoTABGrade & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoItensGrade = "TABGRADE" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoItensGrade)) <> cNomeArquivoItensGrade Then
        MsgBox "O Arquivo " & cNomeArquivoItensGrade & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoCORES = "CORES" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoCORES)) <> cNomeArquivoCORES Then
        MsgBox "O Arquivo " & cNomeArquivoCORES & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     End If
     cNomeArquivoDados = "DADOSTRANS" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoDados)) <> cNomeArquivoDados Then
        MsgBox "O Arquivo " & cNomeArquivoDados & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If
     
     cNomeArquivoITENSTRANS = "ITENSTRANS" & nCodigoTransf & Format(Day(dDataTransf), "00") & Format(Month(dDataTransf), "00") & Year(dDataTransf) & ".DIN"
     If UCase(Dir(caminhoatual & cNomeArquivoITENSTRANS)) <> cNomeArquivoITENSTRANS Then
        MsgBox "O Arquivo " & cNomeArquivoITENSTRANS & " necessário a transferência esta faltando. O procedimento será cancelado", vbInformation, "Arquivo Faltando"
        Exit Sub
     End If

      
      If dadostransconsulta.Recordset!temprodutonovo = 1 Then
      
      FileCopy caminhoatual & cNomeArquivoProduto, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoProduto
      FileCopy caminhoatual & cNomeArquivoGrade, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoGrade
      FileCopy caminhoatual & cNomeArquivoGrupo, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoGrupo
      FileCopy caminhoatual & cNomeArquivoSubGrupo, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoSubGrupo
      FileCopy caminhoatual & cNomeArquivoTABGrade, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoTABGrade
      FileCopy caminhoatual & cNomeArquivoItensGrade, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoItensGrade
      FileCopy caminhoatual & cNomeArquivoCORES, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoCORES
      
      End If
      FileCopy caminhoatual & cNomeArquivoITENSTRANS, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoITENSTRANS
      FileCopy caminhoatual & cNomeArquivoDados, CAMINHO & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoDados
      
      
      
      MsgBox "Todos os Arquivos foram Copiados com SUCESSO!!!", vbInformation, "Transferencia"
     


Exit Sub
dfkfdkj:
MsgBox Err.Description
Resume Next
        
        
        
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command3_Click()
            
             With data1.Recordset
            If .RecordCount > 0 And datPrimaryRs.Recordset!feito = "N" Then
                If .AbsolutePosition + 1 > 0 Then
                      .Delete
                      .MoveNext
                End If
               
            End If
              datPrimaryRs_Reposition
        
             End With
            
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command4_Click()
            With data1.Recordset
            If .RecordCount > 0 And datPrimaryRs.Recordset!feito = "N" Then
                .MoveFirst
                While Not .EOF
                      .Delete
                      .MoveNext
                Wend
            End If
              datPrimaryRs_Reposition
        
             End With
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub Command5_Click()
On Error GoTo SKJFDJK
famImpressao.Visible = True
btImprimir.SetFocus


Exit Sub
SKJFDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
              
               With data1.Recordset
                    If .AbsolutePosition + 1 > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                             totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                             .MoveNext
                       Wend
                   Else
                        totalmov = 0
                   End If
               End With
               
            End If
            
End Sub

Private Sub Command6_Click()

         
            Dim nTabela As New ADODB.Connection
            nTabela.ConnectionTimeout = 25
            nTabela.Provider = "sqloledb"
            nTabela.Properties("Data Source").Value = "Matriz"
            nTabela.Properties("Initial Catalog").Value = "Principal"
            nTabela.Open , "sa", "sa"
            
            cComando = "insert dadosmoviestoque  values (select * from dadosmovtransf)"
            nTabela.Execute cComando
  
End Sub


Private Sub dbcombo1_GotFocus()

If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
If datPrimaryRs.Recordset!feito = "S" Then
    MsgBox "Movimentação feita não pode ser modificada"
    cmdUpdate.SetFocus
End If
End If
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbgrid1.SetFocus
            End If
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo skdsj
            If Len(dbcombo1) > 0 Then
               With data2.Recordset
                     .MoveFirst
                     .Find ("Descricao='" & dbcombo1 & "'")
                     If .EOF Then
                        MsgBox "Movimentação não encontrada", vbCritical, "Estoque"
                        dbcombo1 = ""
                        dbcombo1.SetFocus
                     Else
                        txtFields(2) = !codigo
                        tipome = !tipo
                     End If
               End With
            End If
            With datPrimaryRs.Recordset
                    
                    
                   nTotal = .RecordCount
                   nRegistroatual = .AbsolutePosition
                
                  .Update
                  
                
            End With
            Exit Sub
skdsj:
            MsgBox Err.Description
           
End Sub

Private Sub Command8_Click()
On Error GoTo sdjkdjk
If Len(Trim(CODIGOLOJA)) > 0 Then
   dadostransconsulta.RecordSource = "SELECT * FROM DADOSTRANSF WHERE LOJADESTINO=" & Val(CODIGOLOJA) & "AND FEITO='P' ORDER BY CODIGO DESC"
   dadostransconsulta.Refresh
   If dadostransconsulta.Recordset.RecordCount = 0 Then
      MsgBox "Não existem Pedidos de Mercadorias anteriores a esta", vbInformation, "Tranferências Anteriores"
      DCombo(0).SetFocus
   End If
Else
   MsgBox "Escolha uma Loja de Destino.", vbInformation, "Tranferências Anteriores"
End If

Exit Sub
sdjkdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjsdsj
Me.KeyPreview = False
If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
                  
                 If data1.Recordset.RecordCount = 0 Then
                    
                    data1.Recordset.AddNew
                    data1.Recordset!codigo = datPrimaryRs.Recordset!codigo
                    data1.Recordset.Update
                    
                    data1.RecordSource = "select * from itensmovtrans where codigo = " & datPrimaryRs.Recordset!codigo
                    data1.Refresh
                    
                    data1.Recordset.MoveFirst
                 End If

End If
            Exit Sub
kjsdsj:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo eorori
                If KeyAscii = vbKeyEscape Then
                   KeyAscii = 0
                   cmdClose_Click
                End If
                If KeyAscii = 13 Then
                  If datPrimaryRs.Recordset!feito = "S" Then
                      cmdUpdate.SetFocus
                      Exit Sub
                  End If
                   If (dbgrid1.Col >= 2) Then
                      With data1.Recordset
                           If .AbsolutePosition > 0 Then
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
                              !Total = !quantidade * !preco
                           End If
                            
                           SendKeys "{home}" + "{down}"
                           Exit Sub
                      End With
                   ElseIf dbgrid1.Col = 0 Then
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
                             Exit Sub
                          End If
                           
                          If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              Exit Sub
                          End If
                           
                          If data1.Recordset.AbsolutePosition = -1 Then
                             data1.Recordset.MoveLast
                          End If
                          
                          With data1.Recordset
                               nTotal = .RecordCount
                               nRegistroatual = .AbsolutePosition
                               .Update
                               If nTotal = nRegistroatual Then
                                  .MoveLast
                               End If
                          End With
                           
                          cTexto = data1.Recordset!descricao

                           
                          
                          If Trim(data1.Recordset!descricao) Like "#*" = True Then
                                
                                 
                                 gradeprodutos.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                                 gradeprodutos.Refresh
                                 If gradeprodutos.Recordset.RecordCount = 0 Then
                                    gradeprodutos.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE codbarraforn ='" & Val(data1.Recordset!descricao) & "' AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                                    gradeprodutos.Refresh
                                    If gradeprodutos.Recordset.RecordCount = 0 Then
                                        gradeprodutos.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                                        gradeprodutos.Refresh
                                        If gradeprodutos.Recordset.RecordCount = 0 Then
                                           produtos.RecordSource = "select * from cadproduto where codigo=" & Val(data1.Recordset!descricao) & " AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                                           produtos.Refresh
                                           If produtos.Recordset.RecordCount = 0 Then
                                              MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                           Else
                                              If produtos.Recordset!COR = False And produtos.Recordset!grade = False Then
                                               
                                                gradeprodutos.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE codigo='" & produtos.Recordset!CHAVEUNICA & "' AND LOJA =" & Form1.lojaAtual.Recordset!codigo
                                                gradeprodutos.Refresh
                                                 KeyAscii = 0
                                                 Me.KeyPreview = False
                                                 data1.Recordset!codprod = gradeprodutos.Recordset!CHAVEUNICA
                                                 data1.Recordset!codigopai = produtos.Recordset!codigo
                                                 data1.Recordset!descricao = produtos.Recordset!Nome
                                                 data1.Recordset!preco = RetornaPrecoVenda(gradeprodutos.Recordset!CHAVEUNICA)
                                                 data1.Recordset!codtam = IIf(IsNull(gradeprodutos.Recordset!tamanho) = True, "", gradeprodutos.Recordset!tamanho)
                                                 data1.Recordset!codcor = IIf(IsNull(gradeprodutos.Recordset!codicorprod) = True, "", gradeprodutos.Recordset!codicorprod)
                                                 data1.Recordset!quantidade = 1
                                                  
                                                 data1.Recordset!Data = MaskEdBox1
                                                 data1.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                                                 data1.Recordset!Total = produtos.Recordset!ultimopreco
                                                 data1.Recordset.Update
                                                 SendKeys "{right}" + "{right}" + "{right}"
                                                 
                                                 Exit Sub
                                              Else
                                                 Me.KeyPreview = False
                                                 KeyAscii = 0
                                                 faznoInicio = 1
                                                 SeleMovEst.tipo = "T"
                                                 SeleMovEst.naofaz = "N"
                                                 SeleMovEst.Show 1
                                                 SendKeys "{right}" + "{right}" + "{right}"
                                                 KeyAscii = 0
                                              End If
                                              
                                           End If
                                           Exit Sub
                                        End If
                                    End If
                                 End If
                            With gradeprodutos.Recordset
                                 
                                 produtos.RecordSource = "SELECT * FROM CADPRODUTO WHERE CHAVEUNICA=" & gradeprodutos.Recordset!codigo
                                 produtos.Refresh
                             
                                 data1.Recordset!codprod = !CHAVEUNICA
                                 data1.Recordset!codigopai = produtos.Recordset!codigo
                                 data1.Recordset!descricao = produtos.Recordset!Nome
                                
                                 data1.Recordset!preco = !precovenda
                                 data1.Recordset!codtam = IIf(IsNull(!tamanho) = True, "", !tamanho)
                                 data1.Recordset!codcor = IIf(IsNull(!codicorprod) = True, "", !codicorprod)
                                 data1.Recordset!quantidade = 1
                                 data1.Recordset!nomemov = dbcombo1
                                 data1.Recordset!tipomov = tipome
                                 data1.Recordset!codmov = txtFields(2)
                                 data1.Recordset!Data = MaskEdBox1
                                 data1.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                                 
                                 data1.Recordset!Total = !precovenda
                                 data1.Recordset.Update
                                 SendKeys "{right}" + "{right}" + "{right}"
                                 
                                 Exit Sub
                                 
                             End With
                          Else
                            Me.KeyPreview = False
                             faznoInicio = 1
                             SeleMovEst.FormConsulta = "MovEstoque"
                             SeleMovEst.tipo = "R"
                             SeleMovEst.Show 1
                             SendKeys "{right}" + "{right}" + "{right}"
                             KeyAscii = 0
                          End If
                   End If
                End If
Exit Sub
eorori:
MsgBox Err.Description
Resume Next
End Sub

 
 
Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command3_Click
            End If
End Sub

Private Sub dbgrid1_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo saaskjd
        data1.Recordset!codigo = Val(txtFields(0))
Exit Sub
saaskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

Private Sub DCombo_GotFocus(Index As Integer)
        DCombo(Index).BackColor = &HC0FFFF
End Sub

Private Sub DCombo_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    If Index = 0 Then
        MaskEdBox1.SetFocus
    ElseIf Index = 3 Then
         dbgrid1.SetFocus
    End If
End If
End Sub

Private Sub DCombo_LostFocus(Index As Integer)
On Error GoTo djkdfjk
        If Index = 0 Then
           If Len(Trim(DCombo(0))) = 0 Then
              MsgBox "É necessária informar a loja de destino.", vbInformation, "DinnamuS - Transferência"
              Exit Sub
           Else
               With Loja.Recordset
                    .MoveFirst
                    .Find ("nome='" & Trim(DCombo(0)) & "'")
                    If .EOF Then
                        MsgBox "Loja não localizada", vbInformation, "Transferência"
                        DCombo(0) = ""
                        DCombo(0).SetFocus
                    Else
                        CODIGOLOJA = !codigo
                        TABELAATIVA.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & Val(CODIGOLOJA)
                        TABELAATIVA.Refresh
                        If TABELAATIVA.Recordset.RecordCount = 0 Then
                            MsgBox "Loja Destino não Possui *** TABELA DE PREÇO CADASTRADA ***. Para Efetuar uma transferencia e necessário cadastrar a *** TABELA DE PREÇO ANTES ***", vbInformation, "Loja Destino"
                            DCombo(0).SetFocus
                            Exit Sub
                        Else
                           TABELAATIVA.Recordset.MoveFirst
                        End If
                    End If
               End With
           End If
        End If
        DCombo(Index).BackColor = &HFFFFFF
        If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
           cmdAdd.SetFocus
           Exit Sub
        End If
    If Index = 2 Then
        If data1.Recordset.RecordCount > 0 Then
           data1.Refresh
           data1.Recordset.MoveFirst
           dbgrid1.SetFocus
        End If
        SendKeys "{END}" + "{HOME}"
    End If
        
Exit Sub
djkdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo eorork

nRet = VerificaAcesso(Me.Name)
nRet = 1
If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
  
  CODIGOLOJADESTINO = "  " & Form1.lojaAtual.Recordset!codigo
  LOJAORIGEM = "  " & Form1.lojaAtual.Recordset!Nome
 
 If faznoInicio = 0 Then
    data1.RecordSource = "select * from ItensMovTrans where codigo=" & Val(txtFields(0))
    data1.Refresh
    Loja.RecordSource = "select * from lojas where codigo<>" & Form1.lojaAtual.Recordset!codigo
    Loja.Refresh
    itensgrade2.Refresh
    TABELAATIVA.Refresh
    ITENSTABPRECO.Refresh
    cmdAdd.SetFocus
 End If
  
Exit Sub
eorork:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub


Private Sub cmdAdd_Click()
 
  On Error GoTo AddErr
  datPrimaryRs.RecordSource = "select * from dadosTRANSF where codigo=null"
  datPrimaryRs.Refresh
  With datPrimaryRs.Recordset
       .AddNew
       !Loja = Form1.lojaAtual.Recordset!codigo
       !feito = "N"
       !Data = Date
       .Update
  End With
  datPrimaryRs.RecordSource = "SELECT * FROM DadosTransf WHERE CODIGO=" & datPrimaryRs.Recordset!codigo
  datPrimaryRs.Refresh
  nTemProdutoNovo = 0
   
  DCombo(0).SetFocus
                
                 
  
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
datPrimaryRs.Refresh

With datPrimaryRs.Recordset
    If .AbsolutePosition <= 0 Then
        Exit Sub
    End If
    If !feito = "N" Then
        If .RecordCount > 0 And .AbsolutePosition > 0 Then
           nRet = MsgBox("Confirma exclusão da movimentação ?", vbYesNo, "Cadastro de Grades")
          If nRet = 6 Then
             .Delete
          End If
        End If
        datPrimaryRs.Refresh
        data1.Refresh
    Else
        MsgBox "Movimentação de estoque gravada não pode ser apagada", vbCritical, "Estoque"
    End If
 End With
Exit Sub
DeleteErr:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
  
  With data1.Recordset
       If .AbsolutePosition <= 0 Then
          Exit Sub
       End If
  End With
  
  
  If MsgBox("CONFIRMA O PEDIDO PARA A LOJA " & Chr(10) & Chr(13) & " <<" & DCombo(0) & ">> DOS PRODUTOS ACIMA ?", vbYesNo + vbInformation, "Tranferência entre Loja") = vbYes Then
    faznoInicio = 1
  
  With datPrimaryRs.Recordset
            If !feito <> "S" And !feito <> "P" Then
                !feito = "P"
                !lojadestino = CODIGOLOJA
                !temprodutonovo = nTemProdutoNovo
                 .Update
                With data1.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                                  If IsNull(!codprod) Or IsNull(!descricao) Then
                                      .Delete
                                  End If
                                  .MoveNext
                        Wend
                        .MoveFirst
                     End If
                End With
       
                CODIGOLOJA = ""
                
                If MsgBox("Confirma a impressão do Comprovante de Transferência ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
                      famImpressao.Visible = True
                      If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
                          If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
                              optImpressora(0).Value = True
                              optImpressora(1).Value = False
                          ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
                              optImpressora(0).Value = False
                              optImpressora(1).Value = True
                          Else
                              optImpressora(0).Value = True
                              optImpressora(1).Value = False
                          End If
                      End If
                      btImprimir.SetFocus
                Else
                      For i = 0 To DCombo.Count - 1
                          DCombo(i) = ""
                      Next
                      datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
                      datPrimaryRs.Refresh
                      data1.RecordSource = "select * from itensmovestoque where codigo=null"
                      data1.Refresh
                End If
            Else
                MsgBox "Este Pedido de Mercadoria não pode ser alterado.", vbInformation, "DinnamuS - Estoque"
            End If
       End With
     End If

Exit Sub
UpdateErr:
MsgBox Err.Description & "  cmdUpdate_Click"
Resume Next
End Sub


Function VerSeProdutoExisteNaLojaDestino()
On Error GoTo djkdfjk


With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  
                  
                  produtos.RecordSource = "select * from cadproduto where codigo=" & !codigopai & " and loja=" & Val(CODIGOLOJA)
                  produtos.Refresh
                  'If produtos.Recordset.RecordCount = 0 Then
                     nRet = CopiarProdutoLojaDestino(data1.Recordset!codigopai, Form1.lojaAtual.Recordset!codigo, Val(CODIGOLOJA))
                     nTemProdutoNovo = 1
                  'Else
                     'nRet = VerSeHouveModificacaoes(data1.Recordset!codigopai, Form1.lojaAtual.Recordset!codigo, Int(CODIGOLOJA))
                  'End If
                  .MoveNext
        Wend
        
     End If
End With


Exit Function
djkdfjk:
MsgBox Err.Description & " - VerSeProdutoExisteNaLojaDestino"
Resume Next


End Function

Private Sub cmdClose_Click()
If MsgBox("Confirma a saida da tela de Transferencia ?", vbYesNo + vbInformation, "Transferencia") = vbYes Then
  Unload Me
End If
End Sub

Private Sub MaskEdBox1_GotFocus()
MaskEdBox1.BackColor = &H80000018
'Me.KeyPreview = True
On Error GoTo KFJKDJK
   If datPrimaryRs.Recordset.RecordCount > 0 Then
            If datPrimaryRs.Recordset!feito = "N" Then
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
            Else
               MsgBox "Movimentação confirmada não pode ser modificada"
               cmdUpdate.SetFocus
            End If
    End If
Exit Sub
KFJKDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub MaskEdBox1_LostFocus()
    MaskEdBox1.BackColor = &H80000005
    MaskEdBox1.Mask = ""
End Sub

Private Sub Text1_Change()
On Error GoTo DFKJDFJKD

itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANF WHERE CODIGO=" & Val(Text1)


Exit Sub
DFKJDFJKD:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo eoeork
            If Index = 0 Then
               If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
                  data1.RecordSource = "select * from ItensMovTrans where codigo=" & datPrimaryRs.Recordset!codigo
                  data1.Refresh
                  DCombo(0) = ""
               End If
            End If
            Exit Sub
eoeork:
            MsgBox Err.Description
            
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
Me.KeyPreview = True
txtFields(Index).BackColor = &H80000018
            
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If datPrimaryRs.Recordset!feito = "S" Then
                MsgBox "Movimentação feita não pode ser modificada"
                cmdUpdate.SetFocus
            End If
            End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index = 0 Then
                  MaskEdBox1.SetFocus
               ElseIf Index = 2 Then
                      dbcombo1.SetFocus
               End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
txtFields(Index).BackColor = &H80000005
On Error GoTo eoror
            If Index = 2 Then
            If Len(txtFields(2)) > 0 Then
               With data2.Recordset
                    .MoveFirst
                    .Find ("codigo='" & txtFields(2) & "'")
                    If .EOF Then
                       MsgBox "Movimentação não encontrada", vbCritical, "Estoque"
                       txtFields(2) = ""
                       txtFields(2).SetFocus
                       Exit Sub
                    Else
                        
                       dbcombo1 = !descricao
                       tipome = !tipo
                       
                    End If
               End With
            Else
               'MsgBox "Preenchimento obrigátorio", vbCritical, "Estoque"
               'TXTFIELDS(2).SetFocus
               dbcombo1.SetFocus
            End If
          End If
Exit Sub
eoror:
MsgBox Err.Description
            
End Sub



Function ImprimeComprovanteMovimentacao(nCopias As Variant) As Integer
On Error GoTo eorjkrj
         
         Dim vPortaImpressora As String
         vPortaImpressora = GetImpressoraComprovante()
         If Len(Trim(vPortaImpressora)) > 0 Then
             Open Trim(vPortaImpressora) For Output As #1
         Else
             Open "LPT1" For Output As #1
         End If
          
         Print #1, cNomeEmpresaAtiva
         Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Print #1, "------------------------------------------------"
         Print #1, "Codigo Nº " & txtFields(0) & "    " & MaskEdBox1
         Print #1, "Movimentação  " & Trim(txtFields(2)) & " - " & dbcombo1
         Print #1, "------------------------------------------------"
         Print #1, "Ref.  Descrição      Qt.     Preco         Total"
         Print #1, "------------------------------------------------"
         
         data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not data1.Recordset.EOF
               
                cDescricaoItem = data1.Recordset!descricao
                Print #1, Left(cDescricaoItem, 40) & "  " & IIf(IsNull(data1.Recordset!codcor), " ", data1.Recordset!codcor) & "  " & IIf(IsNull(data1.Recordset!codtam), " ", data1.Recordset!codtam)
                strImpresso = ""
                strDetalhes = Padr(IIf(IsNull(data1.Recordset!codigopai), " ", data1.Recordset!codigopai), 14, " ")
                strQtd = Padr(IIf(IsNull(data1.Recordset!quantidade), " ", data1.Recordset!quantidade), 3, " ")
                nTotalItens = nTotalItens + data1.Recordset!quantidade
                strValor = Padl(IIf(IsNull(data1.Recordset!preco), 0, Format(data1.Recordset!preco, "###,##0.00")), 0)
                strValorTotal = Padl(IIf(IsNull(data1.Recordset!Total), 0, Format(data1.Recordset!Total, "###,##0.00")), 0)
                strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                strImpresso = strImpresso & strQtd
                strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                strImpresso = strImpresso & strValor
                strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                strImpresso = strImpresso & strValorTotal
                Print #1, strImpresso
               
                data1.Recordset.MoveNext
               
         Wend
         Printer.Print "------------------------------------------------"
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.Print " "
         Printer.EndDoc
         
         Exit Function
eorjkrj:
         MsgBox Err.Description
         
         Resume Next
         
End Function




Function CopiarProdutoLojaDestino(nCodigoProduto As Integer, nLojaOrigem As Integer, nLojaDestino As Integer)
On Error GoTo dndfkjd
   
     cNomeArquivoProduto = "PRODUTO" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nProduto = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoProduto For Append Access Write As #nProduto
     
     cNomeArquivoTABGrade = "ITENSGRADE" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nItensGrade = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoTABGrade For Append Access Write As #nItensGrade


     cNomeArquivoGrupo = "GRUPO" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

     nGrupo = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoGrupo For Append Access Write As #nGrupo

     cNomeArquivoSubGrupo = "SUBGRUPO" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
        
     nSubgrupo = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoSubGrupo For Append Access Write As #nSubgrupo

     
     cNomeArquivoGrade = "GRADE" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nGrade = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoGrade For Append Access Write As #nGrade

     cNomeArquivoItensGrade = "TABGRADE" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nTabGrade = FreeFile
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoItensGrade For Append Access Write As #nTabGrade
     
     cNomeArquivoCORES = "CORES" & datPrimaryRs.Recordset!codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
 
     nCores = FreeFile
 
     Open Trim(CAMINHO) & IIf(Len(Trim(CAMINHO)) > 3, "\", "") & cNomeArquivoCORES For Append Access Write As #nCores
     
    itensproduto.Refresh
    produtos.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & nLojaOrigem
    produtos.Refresh
    
     nChaveOrigem = produtos.Recordset!CHAVEUNICA
     With produtos.Recordset
             xCodProduto = nCodigoProduto
             DoEvents
             xcodigo = !codigo
             xnome = !Nome
             xminino = !minimo
             xcomissaoadicional = !comissaoadicional
             xmargemdelucro = !margemdelucro
             xdatacad = Date
             xcodgrade = !CODGRADE
             xunidade = !unidade
             xgrupo = !Grupo
             xsubgrupo = !subgrupo
             xultimopreco = !ultimopreco
             xtributacao = ![tributaçãoicms]
             xcodaliquota = IIf(IsNull(!Percentualdeicms) = True, "17", !Percentualdeicms)
             xCor = !COR
             xgrade = !grade
             xdetautpreco = !dataultpreco
              
             produtos.RecordSource = "select * from cadproduto where codigo=" & xcodigo & " and loja=" & nLojaDestino
             produtos.Refresh
             
             
             With produtos.Recordset
                  
                  If produtos.Recordset.RecordCount = 0 Then
                     .AddNew
                  End If
                  
                  !codigo = xcodigo
                  !Loja = nLojaDestino
                  !Nome = xnome
                  !minimo = xminino
                  !comissaoadicional = xcomissaoadicional
                  !margemdelucro = xmargemdelucro
                  !DATACAD = xdatacad
                  If Not IsNull(xcodgrade) Then
                     !CODGRADE = xcodgrade
                     If Len(Trim(xcodgrade)) > 0 Then
                        nRet = VerSeExisteGrade(xcodgrade, nLojaDestino, nLojaOrigem)
                     End If
                  End If
                  !grade = xgrade
                  !COR = xCor
                  !unidade = xunidade
                  !Grupo = xgrupo
                  If Not IsNull(xgrupo) Then
                     nRet = VerSeExisteGrupo(xgrupo, nLojaDestino, nLojaOrigem)
                  End If
                  If Not IsNull(xsubgrupo) Then
                     xidsubgrupo = VerSeExisteSubGrupo(xsubgrupo, xgrupo, nLojaDestino, nLojaOrigem)
                  End If
                  
                  !subgrupo = Trim(xsubgrupo)
                  !idsubgrupo = Trim(xidsubgrupo)
                  !ultimopreco = Trim(xultimopreco)
                  ![tributaçãoicms] = Trim(xtributacao)
                  !Percentualdeicms = Trim(xcodaliquota)
                  !dataultpreco = Trim(xdetautpreco)
                  !feito = 1
                  .Update
            End With
            Write #nProduto, produtos.Recordset!CHAVEUNICA & " ; " & produtos.Recordset!codigo & " ; " & nLojaDestino & " ; " & produtos.Recordset!Nome & " ; " & xminimo & " ; " & xcomissaoadicional & " ; " & xmargemdelucro & " ; " & xdatacad & " ; " & xgrade & " ; " & xCor & " ; " & xunidade & " ; " & xgrupo & " ; " & xsubgrupo & " ; " & xultimopreco & " ; " & xtributacao & " ; " & xcodaliquota & " ; " & xdetautpreco
            ' copiando grade
            gradeprodutos.RecordSource = "select * from itensgradeproduto where codigo=" & nChaveOrigem
            gradeprodutos.Refresh
            With gradeprodutos.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                              cTamProd = gradeprodutos.Recordset!tamanho
                              cCodCorProd = gradeprodutos.Recordset!codicorprod
                              cCorProd = gradeprodutos.Recordset!COR
                              nPrecoCompra = gradeprodutos.Recordset!precocompra
                              nPrecoVenda = gradeprodutos.Recordset!precovenda
                              cCodbarraint = gradeprodutos.Recordset!codbarraint
                              cCodBarraForn = gradeprodutos.Recordset!codbarraforn
                              cReferencia = gradeprodutos.Recordset!Referencia
                              nChaveUnicaOrigem = gradeprodutos.Recordset!CHAVEUNICA
                              
                              itensproduto.RecordSource = "select * from itensgradeproduto where chavelojaorigem=" & nChaveUnicaOrigem & " and loja=" & nLojaDestino
                              itensproduto.Refresh
                              
                              With itensproduto.Recordset
                                   If itensproduto.Recordset.RecordCount = 0 Then
                                      .AddNew
                                   End If
                                   !codigo = produtos.Recordset!CHAVEUNICA
                                   !codicorprod = cCodCorProd
                                   If Not IsNull(!codicorprod) Then
                                      nRet = VerSeExisteCor(!codicorprod, nLojaDestino, nLojaOrigem)
                                   End If
                                   !COR = cCorProd
                                   !tamanho = cTamProd
                                   !Loja = nLojaDestino
                                   !precocompra = nPrecoCompra
                                   !precovenda = nPrecoVenda
                                   !estoqueinicial = 0
                                   !codbarraint = cCodbarraint
                                   !codbarraforn = cCodBarraForn
                                   !Referencia = cReferencia
                                   !chavelojaorigem = nChaveUnicaOrigem
                                   !jafeito = "S"
                                   .Update
                                    
                                   ITENSTABPRECO.Refresh
                                   TABELAATIVA.Refresh

                                   With TABELAATIVA.Recordset
                                   
                                        .MoveFirst
                                        With ITENSTABPRECO.Recordset
                                            .AddNew
                                            !codigo = TABELAATIVA.Recordset!CHAVEUNICA
                                            !CodigoProduto = itensproduto.Recordset!CHAVEUNICA
                                            !precovenda = data1.Recordset!preco
                                            .Update
                                        End With
                                    End With
                                   
                                   
                              End With
                              Write #nItensGrade, produtos.Recordset!CHAVEUNICA & " ; " & !codicorprod & " ; " & !COR & " ; " & !tamanho & " ; " & data1.Recordset!preco & " ; " & !precocompra & " ; " & !codbarraint & " ; " & !codbarraforn & " ; " & !Referencia & " ; " & !CHAVEUNICA
                              .MoveNext
                              Wend
                          End If
                          
                   End With
                                      
                   
End With
         
  Close #nProduto
  Close #nItensGrade
  Close #nGrupo
  Close #nSubgrupo
  Close #nGrade
  Close #nTabGrade
  Close #nCores

Exit Function
dndfkjd:
MsgBox Err.Description & " - CopiarProdutoLojaDestino"
Resume Next
End Function



Function VerSeExisteGrupo(ByVal cGrupo As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
        On Error GoTo sdjkdjk
        
        
        grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' and loja=" & nLojaDestino
        grupos.Refresh
        If grupos.Recordset.RecordCount = 0 Then
           grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' and loja=" & nLojaOrigem
           grupos.Refresh
           If grupos.Recordset.RecordCount > 0 Then
           With grupos.Recordset
                cDescricaoGrupo = !descricao
                .AddNew
                !codigo = cGrupo
                !descricao = cDescricaoGrupo
                !Loja = nLojaDestino
                .Update
           End With
           End If
           Write #nGrupo, cGrupo & " ; " & nLojaDestino & " ; " & cDescricaoGrupo
           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & "-VerSeExisteGrupo"
        Resume Next
End Function


Function VerSeExisteSubGrupo(ByVal cSubGrupo As String, ByVal cGrupo As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer) As Integer
        On Error GoTo sdjkdjk
        Dim nChavePrimaria As Integer
        nChavePrimaria = 0
       
        
        grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' And Loja = " & nLojaDestino
        grupos.Refresh
        
        If grupos.Recordset.RecordCount > 0 Then
           nCodChaveGrupoO = grupos.Recordset!CHAVEUNICA
        Else
           Exit Function
        End If
        subGrO.RecordSource = "select * from subgrupo where codigo='" & Trim(cSubGrupo) & "' and codgrupo=" & nCodChaveGrupoO & " and loja=" & nLojaDestino
        subGrO.Refresh
        If subGrO.Recordset.RecordCount = 0 Then
           
           grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' And Loja = " & nLojaOrigem
           grupos.Refresh
           If grupos.Recordset.RecordCount > 0 Then
              nCodChaveGrupo = grupos.Recordset!CHAVEUNICA
           Else
              Exit Function
           End If
           subGrO.RecordSource = "select * from subgrupo where codigo='" & Trim(cSubGrupo) & "' and codgrupo=" & nCodChaveGrupo & " and loja=" & nLojaOrigem
           subGrO.Refresh
           If subGrO.Recordset.RecordCount > 0 Then
              cDescricaoSubGrupo = subGrO.Recordset!descricao
           With subGrO.Recordset
               
                .AddNew
                !codigo = cSubGrupo
                !CODGRUPO = nCodChaveGrupoO
                !descricao = cDescricaoSubGrupo
                !Loja = nLojaDestino
                .Update
                nChavePrimaria = !CHAVEUNICA
           End With
           VerSeExisteSubGrupo = nChavePrimaria
           Write #nSubgrupo, cGrupo & " ; " & cSubGrupo & " ; " & cDescricaoSubGrupo
           
           End If
              

           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & " VerSeExisteSubGrupo"
        Resume Next
End Function


Function VerSeExisteGrade(ByVal cGrade As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
        On Error GoTo sdjkdjk
        
        
        grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaDestino
        grade.Refresh
        If grade.Recordset.RecordCount = 0 Then
           grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaOrigem
           grade.Refresh
           If grade.Recordset.RecordCount > 0 Then
           With grade.Recordset
                nCodigo = !codigo
                cDescricaoGrade = !descricao
                .AddNew
                !codigo = nCodigo
                !descricao = cDescricaoGrade
                !Loja = nLojaDestino
                .Update
                nChaveUnicaDestino = !CHAVEUNICA
           End With
           End If
            
           Write #nGrade, cGrade & " ; " & nLojaDestino & " ; " & cDescricaoGrade
            
           
           grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaOrigem
           grade.Refresh
           itensgrade2.Refresh
           If grade.Recordset.RecordCount > 0 Then
              itensgrade.RecordSource = "select * from itenstabgrade where codigo=" & grade.Recordset!CHAVEUNICA
              itensgrade.Refresh
              
              With itensgrade.Recordset
                   If .RecordCount > 0 Then
                      
                      .MoveFirst
                      While Not .EOF
                                cSequencia = !sequencia
                                cTamanho = !tamanho
                                With itensgrade2.Recordset
                                      .AddNew
                                      !codigo = nChaveUnicaDestino
                                      !sequencia = cSequenciacadp
                                      !tamanho = cTamanho
                                      !feito = "S"
                                      
                                      
                                       
                                      .Update
                                      Write #nTabGrade, cGrade & " ; " & cSequencia & " ; " & cTamanho
                                       
                                      
                                      
                                End With
                                
                                .MoveNext
                      Wend
                   End If
              End With
           End If
           
           
           
           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & " VerSeExisteGrade"
        Resume Next
        
End Function



Function VerSeExisteCor(ByVal cCor As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
On Error GoTo jdfjkdf

        If cCor = "" Then
           Exit Function
        End If
        CORES.RecordSource = "select * from CORES where codigo=" & IIf(Len(Trim(cCor)) > 0, Trim(cCor), 0) & " And Loja = " & nLojaDestino
        CORES.Refresh
        
        If CORES.Recordset.RecordCount > 0 Then
           Exit Function
        End If

        With CORES.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                cNomeCor = !descricao
                .AddNew
                !codigo = cCor
                !descricao = cNomeCor
                !Loja = nLojaDestino
                .Update
                Write #nCores, !codigo & " ; " & nLojaDestino & " ; " & !descricao
             End If
        End With
        








Exit Function
jdfjkdf:
MsgBox Err.Description & " VerSeExisteCor"
Resume Next
End Function

