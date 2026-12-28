VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Transferencia 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Controle de transferências entre lojas"
   ClientHeight    =   9000
   ClientLeft      =   1095
   ClientTop       =   435
   ClientWidth     =   11880
   Icon            =   "Transferencia.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famImpressao 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1300
      Left            =   4080
      TabIndex        =   42
      Top             =   2640
      Visible         =   0   'False
      Width           =   4150
      Begin VB.Frame famEtiquetas 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   975
         Left            =   0
         TabIndex        =   47
         Top             =   240
         Width           =   2775
         Begin VB.ComboBox Combo1 
            Height          =   315
            ItemData        =   "Transferencia.frx":1CFA
            Left            =   120
            List            =   "Transferencia.frx":1D0A
            Style           =   2  'Dropdown List
            TabIndex        =   48
            Top             =   480
            Width           =   2640
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "Modelos de Etiquetas:"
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
            Index           =   3
            Left            =   120
            TabIndex        =   49
            Top             =   120
            Width           =   1905
         End
      End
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
         TabIndex        =   46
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
         TabIndex        =   45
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
         TabIndex        =   44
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
         TabIndex        =   43
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Image Image1 
         Height          =   1350
         Left            =   0
         Picture         =   "Transferencia.frx":1D55
         Top             =   0
         Width           =   4125
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3645
      Left            =   120
      TabIndex        =   21
      Top             =   5280
      Width           =   11595
      _ExtentX        =   20452
      _ExtentY        =   6429
      _Version        =   393216
      Style           =   1
      Tabs            =   2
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
      TabCaption(0)   =   "&Registros de Transferência Anteriores"
      TabPicture(0)   =   "Transferencia.frx":4B05
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "CrystalReport1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "dadosetiqueta"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "DataGrid1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "DataGrid2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Command7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Command5"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Command2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      TabCaption(1)   =   "&Modificações Cadastrais"
      TabPicture(1)   =   "Transferencia.frx":4B21
      Tab(1).ControlEnabled=   0   'False
      Tab(1).ControlCount=   0
      Begin VB.CommandButton Command2 
         Caption         =   "R&e-enviar"
         Height          =   765
         Left            =   10200
         Picture         =   "Transferencia.frx":4B3D
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1680
         Width           =   1095
      End
      Begin VB.CommandButton Command5 
         Caption         =   "E&tiquetas"
         Height          =   765
         Left            =   10200
         Picture         =   "Transferencia.frx":5763
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   2640
         Width           =   1095
      End
      Begin VB.CommandButton Command7 
         Caption         =   "&Re-Imprimir Comprovante"
         Height          =   855
         Left            =   10200
         Picture         =   "Transferencia.frx":6523
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   600
         Width           =   1095
      End
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "Transferencia.frx":761A
         Height          =   1425
         Left            =   225
         TabIndex        =   25
         Top             =   2040
         Width           =   9615
         _ExtentX        =   16960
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
               ColumnWidth     =   3240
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
               ColumnWidth     =   1604,976
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "Transferencia.frx":763B
         Height          =   1455
         Left            =   225
         TabIndex        =   26
         Top             =   480
         Width           =   9600
         _ExtentX        =   16933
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
         ColumnCount     =   5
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
            DataField       =   "motorista"
            Caption         =   "Motorista"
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
         BeginProperty Column04 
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
               ColumnWidth     =   2940,095
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1769,953
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1574,929
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1170,142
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
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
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
         Height          =   3000
         Left            =   10080
         TabIndex        =   41
         Top             =   480
         Width           =   1320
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
      Picture         =   "Transferencia.frx":765C
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   1815
      Picture         =   "Transferencia.frx":821B
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   3270
      Picture         =   "Transferencia.frx":8C8F
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   4380
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   10365
      Picture         =   "Transferencia.frx":9905
      Style           =   1  'Graphical
      TabIndex        =   36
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
      TabIndex        =   31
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
      TabIndex        =   27
      Top             =   0
      Width           =   5820
      Begin MSDataListLib.DataCombo DCombo 
         Bindings        =   "Transferencia.frx":A507
         Height          =   330
         Index           =   0
         Left            =   840
         TabIndex        =   29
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
         TabIndex        =   28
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
      TabIndex        =   16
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
         TabIndex        =   19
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
         TabIndex        =   17
         Top             =   195
         Width           =   4740
      End
   End
   Begin VB.CommandButton Command8 
      Caption         =   " &Tranf. Anteriores "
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
      Left            =   8280
      Picture         =   "Transferencia.frx":A51A
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   4380
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Transferencia.frx":B6EA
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
      TabIndex        =   13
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
      TabIndex        =   12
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
      TabIndex        =   18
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
      TabIndex        =   14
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
      TabIndex        =   20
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
      ReportFileName  =   "GuiaDeTransf.rpt"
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
      TabIndex        =   32
      Top             =   915
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo DCombo 
      Bindings        =   "Transferencia.frx":B6FE
      DataField       =   "motorista"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Index           =   1
      Left            =   6855
      TabIndex        =   33
      Top             =   915
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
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
   Begin MSDataListLib.DataCombo DCombo 
      Bindings        =   "Transferencia.frx":B716
      DataField       =   "carro"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Index           =   2
      Left            =   8385
      TabIndex        =   34
      Top             =   915
      Width           =   1305
      _ExtentX        =   2302
      _ExtentY        =   582
      _Version        =   393216
      ListField       =   "Placa"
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
   Begin MSDataListLib.DataCombo DCombo 
      Bindings        =   "Transferencia.frx":B72A
      DataField       =   "resposavel"
      DataSource      =   "datPrimaryRs"
      Height          =   330
      Index           =   3
      Left            =   2700
      TabIndex        =   35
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
      TabIndex        =   40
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
      TabIndex        =   11
      Top             =   720
      Width           =   1110
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Carro"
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
      Index           =   4
      Left            =   8385
      TabIndex        =   10
      Top             =   720
      Width           =   465
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Motorista"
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
      Index           =   2
      Left            =   6855
      TabIndex        =   9
      Top             =   720
      Width           =   795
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
      TabIndex        =   30
      Top             =   600
      Width           =   9660
   End
End
Attribute VB_Name = "Transferencia"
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

Caminho = CurDir()

nArquivoLivre = FreeFile

cTexto = "DADOSTRANS" & txtFields(0).Text & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

Open Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto For Append Access Write As #nArquivoLivre

    Write #nArquivoLivre, txtFields(0).Text & ";" & Trim(CODIGOLOJA) & ";" & MaskEdBox1.Text & ";" & DCombo(0).Text & ";" & DCombo(3).Text & ";" & DCombo(1).Text & ";" & DCombo(2).Text & ";" & nTemProdutoNovo

Close #nArquivoLivre


FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto


Exit Sub
djkdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Arq02_Click()
On Error GoTo SKJSDJK
nArquivoLivre = FreeFile

cTexto = "ITENSTRANS" & txtFields(0).Text & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

Open Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto For Append Access Write As #nArquivoLivre

With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
         While Not .EOF
                   
             Write #nArquivoLivre, !codigopai & ";" & !descricao & ";" & !codcor & ";" & !codtam & ";" & !quantidade & ";" & !Preco & ";" & !Total & ";" & !codprod
                
                   .MoveNext
        Wend
      
     End If

End With
 
Close #nArquivoLivre

FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto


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
        
        For i = 0 To DCombo.Count - 1
            DCombo(i) = ""
        Next
        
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
        
If famEtiquetas.Visible = False Then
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
                Print #1, "Controle de Transferencia nº" & datPrimaryRs.Recordset!Codigo
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, "DATA: " & CStr(Format(Date, "dd/mm/yyyy"))
                Print #1, "De: " & Form1.lojaAtual.Recordset!Nome
                Print #1, "Para: " & Trim(DCombo(0).Text)
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "Responsável: " & IIf(IsNull(Trim(datPrimaryRs.Recordset!resposavel)) = True, "", datPrimaryRs.Recordset!resposavel)
                Print #1, "Motorista: " & IIf(IsNull(Trim(datPrimaryRs.Recordset!Motorista)) = True, "", datPrimaryRs.Recordset!Motorista)
                Print #1, "Carro: " & IIf(IsNull(Trim(datPrimaryRs.Recordset!Carro)) = True, "", datPrimaryRs.Recordset!Carro)
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "ITENS DA TRANSFERÊNCIA:"
                Print #1, ""
                Print #1, "PRODUTO                             QUANTIDADE"
                
                Dim strValor As String
                With data1.Recordset
                     .MoveFirst
                     While Not .EOF
                            cDescricao = Padl(IIf(IsNull(!Codigo), " ", Trim(!Codigo)), 3, " ")
                            cDescricao = cDescricao & "  " & Trim(Left(Trim(!descricao), 25))
                            strValor = Padl(IIf(IsNull(!quantidade), 0, !quantidade), 0)
                            cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                            cDescricao = cDescricao & strValor
                            Print #1, cDescricao
                            .MoveNext
                     Wend
                 End With
                Print #1, ""
                
                Dim vCodTransf As Currency
                vCodTransf = datPrimaryRs.Recordset!Codigo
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
               GuiaDeTransf.SelectionFormula = "{Dadostransf.codigo}=" & datPrimaryRs.Recordset!Codigo
               GuiaDeTransf.RetrieveDataFiles
               GuiaDeTransf.Action = 1
        End If
        famImpressao.Visible = False
        For i = 0 To DCombo.Count - 1
            DCombo(i) = ""
        Next
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh
ElseIf famEtiquetas.Visible = True And Len(Trim(Combo1.Text)) > 0 Then
        dadosetiqueta.Refresh
        With dadosetiqueta.Recordset
             .AddNew
             !Data = Date
             .Update
             nCodigoChaveUnica = !Id
        End With
        tabetiqueta.RecordSource = "select * from codigobarra where sequencia = " & nCodigoChaveUnica
        tabetiqueta.Refresh
         
        
        With itenstransconsulta.Recordset
            
             cMensagem = InputBox("Mensagem", "Imforme a Mensagem da Etiqueta")
             
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                         nQtEtiqueta = !quantidade
                         While nQtEtiqueta > 0
                              With tabetiqueta.Recordset
                                  PRODUTOS.RecordSource = "select * from cadproduto where CODIGO=" & itenstransconsulta.Recordset!codigopai & " and loja= " & Val(CODIGOLOJA)
                                  PRODUTOS.Refresh
                                  If PRODUTOS.Recordset.RecordCount > 0 Then
                                     itensgrade.RecordSource = "select * from itensgradeproduto where codigo=" & PRODUTOS.Recordset!CHAVEUNICA & " and LOJA=" & Val(CODIGOLOJA)
                                     itensgrade.Refresh
                                     If itensgrade.Recordset.RecordCount > 0 Then
                                        .AddNew
                                        !sequencia = nCodigoChaveUnica
                                        !Codigo = itenstransconsulta.Recordset!codigopai
                                        !descricao = itenstransconsulta.Recordset!descricao
                                        !tam = itenstransconsulta.Recordset!codtam
                                        !COR = itenstransconsulta.Recordset!codcor
                                        !Preco = itenstransconsulta.Recordset!Preco
                                        !msg1 = DCombo(0)
                                        !msg2 = cMensagem
                                        !codbarra = Trim(itensgrade.Recordset!codbarraint)
                                        .Update
                                     End If
                                  End If
                              End With
                              nQtEtiqueta = nQtEtiqueta - 1
                         Wend
                        .MoveNext
                Wend
             End If
        End With
        
        
        
        CrystalReport1.WindowState = crptMaximized
        CrystalReport1.WindowShowPrintSetupBtn = True
        ret = CrystalReport1.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
        CrystalReport1.WindowState = crptMaximized
        If Combo1 = "1º-(1x1 - 4 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta01.rpt"
        ElseIf Combo1 = "2º-(10 x 3 10 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta02.rpt"
        ElseIf Combo1 = "3º-(1 x 2 6 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta03.rpt"
        ElseIf Combo1 = "4º-(5 x 8 10 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta04.rpt"
        End If
        
        CrystalReport1.SelectionFormula = "{codigobarra.sequencia}=" & nCodigoChaveUnica
        CrystalReport1.RetrieveDataFiles
        CrystalReport1.Action = 1
        famEtiquetas.Visible = False
        famImpressao.Visible = False

        If vImprimeComprovante = True Then
            vImprimeComprovante = False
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
                  Exit Sub
            End If
        End If
        For i = 0 To DCombo.Count - 1
            DCombo(i) = ""
        Next
        vImprimeComprovante = False
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh

End If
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
  datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & dadostransconsulta.Recordset!Codigo
  datPrimaryRs.Refresh
  If datPrimaryRs.Recordset.RecordCount > 0 Then
     data1.RecordSource = "select * from ItensMovTrans where codigo=" & dadostransconsulta.Recordset!Codigo
     data1.Refresh
     If MsgBox("Confirma a impressão do Comprovante de Transferencia ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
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
                   Command5_Click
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
                   Command5_Click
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
                   Command5_Click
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
                   Command5_Click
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
                   Command5_Click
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
     nCodigoTransf = dadostransconsulta.Recordset!Codigo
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
      
      FileCopy caminhoatual & cNomeArquivoProduto, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoProduto
      FileCopy caminhoatual & cNomeArquivoGrade, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrade
      FileCopy caminhoatual & cNomeArquivoGrupo, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrupo
      FileCopy caminhoatual & cNomeArquivoSubGrupo, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoSubGrupo
      FileCopy caminhoatual & cNomeArquivoTABGrade, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTABGrade
      FileCopy caminhoatual & cNomeArquivoItensGrade, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensGrade
      FileCopy caminhoatual & cNomeArquivoCORES, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoCORES
      
      End If
      FileCopy caminhoatual & cNomeArquivoITENSTRANS, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoITENSTRANS
      FileCopy caminhoatual & cNomeArquivoDados, Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoDados
      
      
      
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
                   Command5_Click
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
                   Command5_Click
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
                   Command5_Click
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

famEtiquetas.Left = 0
famEtiquetas.Width = 2775
famImpressao.Visible = True
famEtiquetas.Visible = True
Combo1.Text = "1º-(1x1 - 4 cm)"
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
                   Command5_Click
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
'Private Sub DatPrimaryRs_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
'On Error GoTo eorork
'
'        datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition
'
'
'
'Exit Sub
'eorork:
'MsgBox Err.Description
'End Sub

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
                   Command5_Click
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
                        txtFields(2) = !Codigo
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
   dadostransconsulta.RecordSource = "SELECT * FROM DADOSTRANSF WHERE LOJADESTINO=" & Val(CODIGOLOJA) & "AND FEITO='S' ORDER BY CODIGO DESC"
   dadostransconsulta.Refresh
   If dadostransconsulta.Recordset.RecordCount = 0 Then
      MsgBox "Não existem transferencia anteriores a esta", vbInformation, "Tranferências Anteriores"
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
                    data1.Recordset!Codigo = datPrimaryRs.Recordset!Codigo
                    data1.Recordset.Update
                    
                    data1.RecordSource = "select * from itensmovtrans where codigo = " & datPrimaryRs.Recordset!Codigo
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
                              !Total = !quantidade * !Preco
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
                               '.Requery
                               If nTotal = nRegistroatual Then
                                  .MoveLast
                               Else
                                  '.Move nRegistroatual - 1, 1
                               End If
                          End With
                           
                          cTexto = data1.Recordset!descricao

                           
                          
                          If Trim(data1.Recordset!descricao) Like "#*" = True Then
                                
                                 
                                 GRADEPRODUTOS.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODBARRAINT ='" & data1.Recordset!descricao & "' AND LOJA =" & Form1.lojaAtual.Recordset!Codigo
                                 GRADEPRODUTOS.Refresh
                                 If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                    GRADEPRODUTOS.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE codbarraforn ='" & data1.Recordset!descricao & "' AND LOJA =" & Form1.lojaAtual.Recordset!Codigo
                                    GRADEPRODUTOS.Refresh
                                    If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                        GRADEPRODUTOS.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND LOJA =" & Form1.lojaAtual.Recordset!Codigo
                                        GRADEPRODUTOS.Refresh
                                        If GRADEPRODUTOS.Recordset.RecordCount = 0 Then
                                           PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & Val(data1.Recordset!descricao) & " AND LOJA =" & Form1.lojaAtual.Recordset!Codigo
                                           PRODUTOS.Refresh
                                           If PRODUTOS.Recordset.RecordCount = 0 Then
                                              MsgBox "Produto não cadastrado", vbCritical, "Estoque"
                                           Else
                                              If PRODUTOS.Recordset!COR = False And PRODUTOS.Recordset!grade = False Then
                                               
                                                GRADEPRODUTOS.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE codigo='" & PRODUTOS.Recordset!CHAVEUNICA & "' AND LOJA =" & Form1.lojaAtual.Recordset!Codigo
                                                GRADEPRODUTOS.Refresh
                                                 KeyAscii = 0
                                                 Me.KeyPreview = False
                                                 data1.Recordset!codprod = GRADEPRODUTOS.Recordset!CHAVEUNICA
                                                 data1.Recordset!codigopai = PRODUTOS.Recordset!Codigo
                                                 data1.Recordset!descricao = PRODUTOS.Recordset!Nome
                                                 data1.Recordset!Preco = RetornaPrecoVenda(GRADEPRODUTOS.Recordset!CHAVEUNICA)
                                                 data1.Recordset!codtam = IIf(IsNull(GRADEPRODUTOS.Recordset!Tamanho) = True, "", GRADEPRODUTOS.Recordset!Tamanho)
                                                 data1.Recordset!codcor = IIf(IsNull(GRADEPRODUTOS.Recordset!codicorprod) = True, "", GRADEPRODUTOS.Recordset!codicorprod)
                                                 data1.Recordset!quantidade = 1
                                                  
                                                 data1.Recordset!Data = MaskEdBox1
                                                 data1.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                                                 data1.Recordset!Total = PRODUTOS.Recordset!ultimopreco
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
                            With GRADEPRODUTOS.Recordset
                                 
                                 PRODUTOS.RecordSource = "SELECT * FROM CADPRODUTO WHERE CHAVEUNICA=" & GRADEPRODUTOS.Recordset!Codigo
                                 PRODUTOS.Refresh
                             
                                 data1.Recordset!codprod = !CHAVEUNICA
                                 data1.Recordset!codigopai = PRODUTOS.Recordset!Codigo
                                 data1.Recordset!descricao = PRODUTOS.Recordset!Nome
                                
                                 data1.Recordset!Preco = !PrecoVenda
                                 data1.Recordset!codtam = IIf(IsNull(!Tamanho) = True, "", !Tamanho)
                                 data1.Recordset!codcor = IIf(IsNull(!codicorprod) = True, "", !codicorprod)
                                 data1.Recordset!quantidade = 1
                                 data1.Recordset!nomemov = dbcombo1
                                 data1.Recordset!tipomov = tipome
                                 data1.Recordset!codmov = txtFields(2)
                                 data1.Recordset!Data = MaskEdBox1
                                 data1.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                                 
                                 data1.Recordset!Total = !PrecoVenda
                                 data1.Recordset.Update
                                 SendKeys "{right}" + "{right}" + "{right}"
                                 
                                 Exit Sub
                                 
                             End With
                          Else
                            Me.KeyPreview = False
                             faznoInicio = 1
                             SeleMovEst.FormConsulta = "MovEstoque"
                             SeleMovEst.tipo = "T"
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
                   Command5_Click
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
        data1.Recordset!Codigo = Val(txtFields(0))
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
                   Command5_Click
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
        DCombo(1).SetFocus
    ElseIf Index = 1 Then
        DCombo(2).SetFocus
    ElseIf Index = 2 Then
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
                        CODIGOLOJA = !Codigo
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
  
  CODIGOLOJADESTINO = "  " & Form1.lojaAtual.Recordset!Codigo
  LOJAORIGEM = "  " & Form1.lojaAtual.Recordset!Nome
 
 If faznoInicio = 0 Then
    data1.RecordSource = "select * from ItensMovTrans where codigo=" & Val(txtFields(0))
    data1.Refresh
    Loja.RecordSource = "select * from lojas where codigo<>" & Form1.lojaAtual.Recordset!Codigo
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
       !Loja = Form1.lojaAtual.Recordset!Codigo
       !feito = "N"
       !Data = Date
       .Update
  End With
  datPrimaryRs.RecordSource = "SELECT * FROM DadosTransf WHERE CODIGO=" & datPrimaryRs.Recordset!Codigo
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
  
  
  If MsgBox("CONFIRMA A TRANSFÊRENCIA ENTRE" & Chr(10) & Chr(13) & " a origem <<" & LOJAORIGEM & ">>  " & Chr(10) & Chr(13) & " e o destino <<" & DCombo(0) & ">> dos produtos acima ?", vbYesNo + vbInformation, "Tranferência entre Loja") = vbYes Then
    faznoInicio = 1
     cCaminhoOriginal = CurDir
     SalvarArqMov.Show 1
     caminhodestino = Caminho
     Caminho = cCaminhoOriginal
     If Len(Trim(caminhodestino)) = 0 Then
        MsgBox "ESTA TRANSFERENCIA SERÁ CANCELADA POR FALTA DO CAMINHO DE DESTINO", vbInformation, "Falha na Transferencia"
        datPrimaryRs.Refresh
        datPrimaryRs.Recordset.Delete
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh
        Exit Sub
     End If
  
  dadosmovest.Refresh
  itensmovest.Refresh
  With dadosmovest.Recordset
       .AddNew
       !codmov = "15"
       !nomemov = "SAIDA POR TRANSFERÊNCIA"
       !tipomov = "S"
       !Data = Date
       !feito = "S"
       .Update
  End With
teste:
  With datPrimaryRs.Recordset
       If !feito <> "S" Then
          'Efetuar movimentação de estoque
          !feito = "S"
          !LOJADESTINO = CODIGOLOJA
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
                  While Not .EOF
                        GRADEPRODUTOS.Refresh
                        nQuantMov = !quantidade
                        nCodProdMov = !codprod
                        GRADEPRODUTOS.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CHAVEUNICA=" & nCodProdMov
                        GRADEPRODUTOS.Refresh
                        With itensmovest.Recordset
                             .AddNew
                             !Codigo = dadosmovest.Recordset!Codigo
                             !codprod = nCodProdMov
                             !descricao = data1.Recordset!descricao
                             !codmov = "15"
                             !nomemov = "SAIDA POR TRANSFERÊNCIA"
                             !tipomov = "S"
                             !Data = Date
                             !quantidade = nQuantMov
                             !Preco = data1.Recordset!Preco
                             !Total = data1.Recordset!Preco * nQuantMov
                             !codcor = data1.Recordset!codcor
                             !codtam = data1.Recordset!codtam
                             !Loja = Form1.lojaAtual.Recordset!Codigo
                             .Update
                        End With
                        With GRADEPRODUTOS.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           If Not .EOF Then
                              If IsNull(!estoqueinicial) = True Then
                                 If datPrimaryRs.Recordset!tipomov = "E" Then
                                    !estoqueinicial = nQuantMov
                                 Else
                                    !estoqueinicial = -nQuantMov
                                 End If
                              Else
                                  If datPrimaryRs.Recordset!tipomov = "E" Then
                                     !estoqueinicial = !estoqueinicial + nQuantMov
                                  Else
                                     !estoqueinicial = !estoqueinicial - nQuantMov
                                  End If
                               End If
                               .Update
                           End If
                        End If
                        End With
                        .MoveNext
                  Wend
               End If
          End With
       
          nRet = VerSeProdutoExisteNaLojaDestino()
          Arq01_Click (nTemProdutoNovo)
          Arq02_Click
             
          With datPrimaryRs.Recordset
                !temprodutonovo = nTemProdutoNovo
                .Update
          End With
          
          
          If nTemProdutoNovo = 1 Then
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoProduto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoProduto
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrade, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoGrade
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrupo, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoGrupo
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoSubGrupo, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoSubGrupo
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoCORES, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoCORES
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTABGrade, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoTABGrade
             FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensGrade, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoItensGrade
          End If
          
          If MsgBox("Deseja emitir as etiquetas agora, " & UCase(Trim(Form1.lbNomeUsuario)) & " ?", vbInformation + vbYesNo, "Etiquetas da Transferencia") = vbYes Then
             itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANS WHERE CODIGO=" & Val(datPrimaryRs.Recordset!Codigo)
             itenstransconsulta.Refresh
             vImprimeComprovante = True
             Command5_Click
             itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANS WHERE CODIGO=NULL"
             itenstransconsulta.Refresh
          Else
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
          End If
          
       Else
           MsgBox "Movimentação de estoque não podera ser re-feita", vbCritical, "Estoque"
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
                  
                  
                  PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & !codigopai & " and loja=" & Val(CODIGOLOJA)
                  PRODUTOS.Refresh
                  'If produtos.Recordset.RecordCount = 0 Then
                     nRet = CopiarProdutoLojaDestino(data1.Recordset!codigopai, Form1.lojaAtual.Recordset!Codigo, Val(CODIGOLOJA))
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
Function VerSeHouveModificacaoes()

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
                   Command5_Click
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
                  data1.RecordSource = "select * from ItensMovTrans where codigo=" & datPrimaryRs.Recordset!Codigo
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
                   Command5_Click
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
         
         
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!Nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
          
         'printer.Port=
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Codigo Nº " & txtFields(0) & "    " & MaskEdBox1
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Movimentação  " & Trim(txtFields(2)) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Ref.  Descrição      Qt.     Preco         Total"
                       ' 123456 12345678901234567890  9999 9999.99 99999.99
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not data1.Recordset.EOF
               
               
               
               
               Printer.CurrentX = 1
                
                  Printer.Print Left(data1.Recordset!descricao, 37)
               
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 3500
               Printer.Print data1.Recordset!quantidade
               
               nTotalItens = nTotalItens + data1.Recordset!quantidade
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 4500
               Printer.Print Format(data1.Recordset!Preco, "#,###.00")
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 5500
               Printer.Print Format(data1.Recordset!Total, "#,###.00")
               
               data1.Recordset.MoveNext
               Printer.CurrentY = Printer.CurrentY + 10
         Wend
         Printer.CurrentY = Printer.CurrentY + 10
         
         
         Printer.Print "------------------------------------------------"
         
         
         Printer.CurrentY = Printer.CurrentY + 10
         
         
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
         
         Resume Next
         
End Function




Function CopiarProdutoLojaDestino(nCodigoProduto As Integer, nLojaOrigem As Integer, nLojaDestino As Integer)
On Error GoTo dndfkjd
   
     cNomeArquivoProduto = "PRODUTO" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nProduto = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoProduto For Append Access Write As #nProduto
     
     cNomeArquivoTABGrade = "ITENSGRADE" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nItensGrade = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTABGrade For Append Access Write As #nItensGrade


     cNomeArquivoGrupo = "GRUPO" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"

     nGrupo = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrupo For Append Access Write As #nGrupo

     cNomeArquivoSubGrupo = "SUBGRUPO" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
        
     nSubgrupo = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoSubGrupo For Append Access Write As #nSubgrupo

     
     cNomeArquivoGrade = "GRADE" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nGrade = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrade For Append Access Write As #nGrade

     cNomeArquivoItensGrade = "TABGRADE" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
     
     nTabGrade = FreeFile
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensGrade For Append Access Write As #nTabGrade
     
     cNomeArquivoCORES = "CORES" & datPrimaryRs.Recordset!Codigo & Format(Day(Date), "00") & Format(Month(Date), "00") & Year(Date) & ".DIN"
 
     nCores = FreeFile
 
     Open Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoCORES For Append Access Write As #nCores
     
    itensproduto.Refresh
    PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & nLojaOrigem
    PRODUTOS.Refresh
    
     nChaveOrigem = PRODUTOS.Recordset!CHAVEUNICA
     With PRODUTOS.Recordset
             xCodProduto = nCodigoProduto
             DoEvents
             xcodigo = !Codigo
             xnome = !Nome
             xminino = !minimo
             xcomissaoadicional = !comissaoadicional
             xmargemdelucro = !margemdelucro
             xdatacad = Date
             xcodgrade = !CODGRADE
             xunidade = !Unidade
             xgrupo = !Grupo
             xsubgrupo = !subgrupo
             xultimopreco = !ultimopreco
             xtributacao = ![tributaçãoicms]
             xcodaliquota = IIf(IsNull(!percentualdeicms) = True, "17", !percentualdeicms)
             xCor = !COR
             xgrade = !grade
             xdetautpreco = !dataultpreco
              
             PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & xcodigo & " and loja=" & nLojaDestino
             PRODUTOS.Refresh
             
             
             With PRODUTOS.Recordset
                  
                  If PRODUTOS.Recordset.RecordCount = 0 Then
                     .AddNew
                  End If
                  
                  !Codigo = xcodigo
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
                  !Unidade = xunidade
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
                  !percentualdeicms = Trim(xcodaliquota)
                  !dataultpreco = Trim(xdetautpreco)
                  !feito = 1
                  .Update
            End With
            Write #nProduto, PRODUTOS.Recordset!CHAVEUNICA & " ; " & PRODUTOS.Recordset!Codigo & " ; " & nLojaDestino & " ; " & PRODUTOS.Recordset!Nome & " ; " & xminimo & " ; " & xcomissaoadicional & " ; " & xmargemdelucro & " ; " & xdatacad & " ; " & xgrade & " ; " & xCor & " ; " & xunidade & " ; " & xgrupo & " ; " & xsubgrupo & " ; " & xultimopreco & " ; " & xtributacao & " ; " & xcodaliquota & " ; " & xdetautpreco
            ' copiando grade
            GRADEPRODUTOS.RecordSource = "select * from itensgradeproduto where codigo=" & nChaveOrigem
            GRADEPRODUTOS.Refresh
            With GRADEPRODUTOS.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                              cTamProd = GRADEPRODUTOS.Recordset!Tamanho
                              cCodCorProd = GRADEPRODUTOS.Recordset!codicorprod
                              cCorProd = GRADEPRODUTOS.Recordset!COR
                              nPrecoCompra = GRADEPRODUTOS.Recordset!precocompra
                              nPrecoVenda = GRADEPRODUTOS.Recordset!PrecoVenda
                              cCodbarraint = GRADEPRODUTOS.Recordset!codbarraint
                              cCodBarraForn = GRADEPRODUTOS.Recordset!codbarraforn
                              cReferencia = GRADEPRODUTOS.Recordset!Referencia
                              nChaveUnicaOrigem = GRADEPRODUTOS.Recordset!CHAVEUNICA
                              
                              itensproduto.RecordSource = "select * from itensgradeproduto where chavelojaorigem=" & nChaveUnicaOrigem & " and loja=" & nLojaDestino
                              itensproduto.Refresh
                              
                              With itensproduto.Recordset
                                   If itensproduto.Recordset.RecordCount = 0 Then
                                      .AddNew
                                   End If
                                   !Codigo = PRODUTOS.Recordset!CHAVEUNICA
                                   !codicorprod = cCodCorProd
                                   If Not IsNull(!codicorprod) Then
                                      nRet = VerSeExisteCor(!codicorprod, nLojaDestino, nLojaOrigem)
                                   End If
                                   !COR = cCorProd
                                   !Tamanho = cTamProd
                                   !Loja = nLojaDestino
                                   !precocompra = nPrecoCompra
                                   !PrecoVenda = nPrecoVenda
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
                                            !Codigo = TABELAATIVA.Recordset!CHAVEUNICA
                                            !codigoproduto = itensproduto.Recordset!CHAVEUNICA
                                            !PrecoVenda = data1.Recordset!Preco
                                            .Update
                                        End With
                                    End With
                                   
                                   
                              End With
                              Write #nItensGrade, PRODUTOS.Recordset!CHAVEUNICA & " ; " & !codicorprod & " ; " & !COR & " ; " & !Tamanho & " ; " & data1.Recordset!Preco & " ; " & !precocompra & " ; " & !codbarraint & " ; " & !codbarraforn & " ; " & !Referencia & " ; " & !CHAVEUNICA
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
                !Codigo = cGrupo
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
                !Codigo = cSubGrupo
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
                ncodigo = !Codigo
                cDescricaoGrade = !descricao
                .AddNew
                !Codigo = ncodigo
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
                                cTamanho = !Tamanho
                                With itensgrade2.Recordset
                                      .AddNew
                                      !Codigo = nChaveUnicaDestino
                                      !sequencia = cSequenciacadp
                                      !Tamanho = cTamanho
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
                !Codigo = cCor
                !descricao = cNomeCor
                !Loja = nLojaDestino
                .Update
                Write #nCores, !Codigo & " ; " & nLojaDestino & " ; " & !descricao
             End If
        End With
        








Exit Function
jdfjkdf:
MsgBox Err.Description & " VerSeExisteCor"
Resume Next
End Function

