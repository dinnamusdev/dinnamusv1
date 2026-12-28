VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form CadCaixa 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Caixas"
   ClientHeight    =   7395
   ClientLeft      =   4350
   ClientTop       =   330
   ClientWidth     =   8925
   DrawMode        =   12  'Nop
   Icon            =   "CadCaixa.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7395
   ScaleWidth      =   8925
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFields 
      DataField       =   "viascomptef"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   4
      Left            =   3735
      TabIndex        =   9
      Top             =   5070
      Width           =   540
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Opções do OFF-Line"
      Enabled         =   0   'False
      Height          =   600
      Left            =   2655
      TabIndex        =   37
      Top             =   5595
      Width           =   2325
      Begin VB.CheckBox Check3 
         BackColor       =   &H00DEEBEF&
         Caption         =   "Caixa OFF (v2)"
         DataField       =   "caixaoff"
         DataSource      =   "datPrimaryRs"
         Height          =   255
         Left            =   570
         TabIndex        =   38
         Top             =   255
         Width           =   1605
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   1485
      Left            =   210
      TabIndex        =   31
      Top             =   3180
      Width           =   4890
      _ExtentX        =   8625
      _ExtentY        =   2619
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "ECF"
      TabPicture(0)   =   "CadCaixa.frx":1E5A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblLabels(14)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblLabels(17)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Combo1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Combo2"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Conf. Adicionais"
      TabPicture(1)   =   "CadCaixa.frx":1E76
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame1 
         Caption         =   "Totalizadores Não Fiscal"
         Height          =   915
         Left            =   -74880
         TabIndex        =   34
         Top             =   420
         Width           =   4650
         Begin VB.TextBox txtFields 
            DataField       =   "tot_sangria"
            DataSource      =   "datPrimaryRs"
            Height          =   285
            Index           =   3
            Left            =   3645
            TabIndex        =   6
            Top             =   345
            Width           =   600
         End
         Begin VB.TextBox txtFields 
            DataField       =   "tot_suprimento"
            DataSource      =   "datPrimaryRs"
            Height          =   285
            Index           =   2
            Left            =   1320
            TabIndex        =   5
            Top             =   360
            Width           =   600
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DEEBEF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Cod Sangria"
            Height          =   255
            Index           =   8
            Left            =   2445
            TabIndex        =   36
            Top             =   360
            Width           =   1200
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DEEBEF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Cod Suprimento"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   35
            Top             =   375
            Width           =   1185
         End
      End
      Begin VB.ComboBox Combo2 
         DataField       =   "porta"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         ItemData        =   "CadCaixa.frx":1E92
         Left            =   1275
         List            =   "CadCaixa.frx":1EA2
         TabIndex        =   4
         Top             =   810
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "IMPRESSORAFISCAL"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         ItemData        =   "CadCaixa.frx":1EBE
         Left            =   1275
         List            =   "CadCaixa.frx":1EDA
         TabIndex        =   3
         Top             =   435
         Width           =   3435
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Porta ECF"
         Height          =   300
         Index           =   17
         Left            =   120
         TabIndex        =   33
         Top             =   810
         Width           =   1140
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Modelo do ECF"
         Height          =   300
         Index           =   14
         Left            =   120
         TabIndex        =   32
         Top             =   435
         Width           =   1155
      End
   End
   Begin MSDataListLib.DataCombo dcFilial 
      Bindings        =   "CadCaixa.frx":1F4F
      DataField       =   "filial"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   1395
      TabIndex        =   7
      Top             =   4725
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NomeFilial"
      BoundColumn     =   "CodigoFilial"
      Text            =   ""
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Caixa Utiliza Gaveta"
      DataField       =   "GAVETA"
      DataSource      =   "datPrimaryRs"
      Height          =   255
      Left            =   255
      TabIndex        =   10
      Top             =   5595
      Width           =   2040
   End
   Begin VB.ListBox lsIdentific 
      Height          =   1035
      ItemData        =   "CadCaixa.frx":1F67
      Left            =   7440
      List            =   "CadCaixa.frx":1F69
      TabIndex        =   11
      Top             =   4200
      Visible         =   0   'False
      Width           =   1015
   End
   Begin MSDataGridLib.DataGrid dgFormPG 
      Bindings        =   "CadCaixa.frx":1F6B
      Height          =   2250
      Left            =   5295
      TabIndex        =   26
      Top             =   3990
      Width           =   3555
      _ExtentX        =   6271
      _ExtentY        =   3969
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14544626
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Descricao"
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
      BeginProperty Column01 
         DataField       =   "CodigoFormPG"
         Caption         =   "Identificador"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1844,787
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Button          =   -1  'True
            ColumnWidth     =   989,858
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btCarregar2 
      BackColor       =   &H80000004&
      Caption         =   "Carregar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   7755
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   3720
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid dgAliquotas 
      Bindings        =   "CadCaixa.frx":1F83
      Height          =   1455
      Left            =   5295
      TabIndex        =   23
      Top             =   2250
      Width           =   3555
      _ExtentX        =   6271
      _ExtentY        =   2566
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14544626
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
      ColumnCount     =   2
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "icms"
         Caption         =   "% do Aliquota de ICMS"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1769,953
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox Combo3 
      DataField       =   "ImpressoraNaoFiscal"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      ItemData        =   "CadCaixa.frx":1F98
      Left            =   2655
      List            =   "CadCaixa.frx":1FAB
      TabIndex        =   2
      Top             =   2835
      Width           =   2405
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00DEEBEF&
      Caption         =   "TEF ativado."
      DataField       =   "AbilitarTEF"
      DataSource      =   "datPrimaryRs"
      Height          =   255
      Left            =   255
      TabIndex        =   8
      Top             =   5085
      Width           =   1530
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadCaixa.frx":1FE7
      Height          =   1500
      Left            =   120
      TabIndex        =   17
      Top             =   420
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   2646
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12648447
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
      BeginProperty Column02 
         DataField       =   "IMPRESSORAFISCAL"
         Caption         =   "Modelo de ECF"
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
         DataField       =   "porta"
         Caption         =   "Porta ECF"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   3839,811
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1484,787
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRs"
      Height          =   300
      Index           =   0
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   2100
      Width           =   1305
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   720
      Top             =   960
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "select * from Caixas WHERE CODIGO=NULL"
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
      DataField       =   "nome"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   1080
      TabIndex        =   1
      Top             =   2475
      Width           =   3930
   End
   Begin VB.CommandButton btCarregar 
      BackColor       =   &H80000004&
      Caption         =   "Carregar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   7755
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   1950
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7800
      Top             =   2760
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from aliquotas where Codigo is null"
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
   Begin MSAdodcLib.Adodc adoFormPG 
      Height          =   330
      Left            =   7800
      Top             =   4920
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM CondicoesdeVenda where codigo is null"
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
   Begin VB.Frame Frame3 
      BackColor       =   &H00D7EBF0&
      Height          =   1050
      Left            =   75
      TabIndex        =   19
      Top             =   6270
      Width           =   8750
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   7125
         Picture         =   "CadCaixa.frx":2002
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   4830
         Picture         =   "CadCaixa.frx":2C04
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   2535
         Picture         =   "CadCaixa.frx":387A
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   150
         Width           =   1095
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
         Left            =   240
         Picture         =   "CadCaixa.frx":42EE
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   885
         Left            =   45
         TabIndex        =   20
         Top             =   120
         Width           =   8670
      End
   End
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   7800
      Top             =   5280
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM CondicoesdeVenda where codigo is null"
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
   Begin MSAdodcLib.Adodc AdoFilial 
      Height          =   330
      Left            =   1230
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from filial"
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
   Begin VB.Label Label3 
      Caption         =   "Vias Comprovantes TEF"
      Height          =   240
      Left            =   1875
      TabIndex        =   39
      Top             =   5130
      Width           =   2520
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Filial"
      Height          =   300
      Index           =   6
      Left            =   240
      TabIndex        =   30
      Top             =   4725
      Width           =   1155
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      BackColor       =   &H00D5EAF2&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Formas de Pagamento"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   5
      Left            =   5280
      TabIndex        =   27
      Top             =   3720
      Width           =   2595
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      BackColor       =   &H00D5EAF2&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Alíquotas ECF"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   4
      Left            =   5280
      TabIndex        =   24
      Top             =   1980
      Width           =   2460
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Modelo de Impressora Não Fiscal"
      Height          =   285
      Index           =   3
      Left            =   240
      TabIndex        =   22
      Top             =   2835
      Width           =   2415
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00D5EAF2&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAIXAS CADASTRADOS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   2
      Left            =   120
      TabIndex        =   21
      Top             =   120
      Width           =   8715
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nome:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   1
      Left            =   240
      TabIndex        =   18
      Top             =   2460
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Código:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   0
      Left            =   240
      TabIndex        =   16
      Top             =   2085
      Width           =   840
   End
   Begin VB.Label Label2 
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   1  'Fixed Single
      Height          =   4290
      Left            =   120
      TabIndex        =   28
      Top             =   1995
      Width           =   5055
   End
End
Attribute VB_Name = "CadCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private PortaAberta As Boolean

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
                If KeyAscii = 13 Then
                   txtFields(4).SetFocus
                End If
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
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


Private Sub btCarregar_Click()
On Error GoTo Erro
            
    If Len(Trim(Combo1.Text)) > 0 And datPrimaryRs.Recordset.AbsolutePosition >= 1 Then
        Adodc1.RecordSource = "SELECT * FROM aliquotas WHERE CodCaixa=" & datPrimaryRs.Recordset!Codigo & " AND Loja=" & vCodigoLoja
        Adodc1.Refresh
        If Adodc1.Recordset.RecordCount > 0 Then
            Adodc1.Recordset.MoveFirst
            While Not Adodc1.Recordset.EOF
                Adodc1.Recordset.Delete
                Adodc1.Recordset.MoveFirst
            Wend
        End If
        If Trim(Combo1.Text) = "NCR" Then
            If NCR_CarregaAliquota(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
        ElseIf Trim(Combo1.Text) = "Bematech MP20 FII" Or Trim(Combo1.Text) = "Bematech MP20 FI" Then
            If Bematech_CarregaAliquota(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
        ElseIf Trim(Combo1.Text) = "Daruma" Then
            If Daruma_CarregaAliquota(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
        ElseIf Trim(Combo1.Text) = "Daruma Framework" Then
            If DarumaFramework_CarregaAliquota(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
            
        End If
    Else
        MsgBox "Escolha uma impressora fiscal.", vbInformation, "Automação DinnamuS"
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Function Daruma_CarregaAliquota(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim aliquotas As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    aliquotas = Space(79)
    nRet = Daruma_FI_RetornoAliquotas(aliquotas)
    aliquotas = Left(Trim(aliquotas), Len(Trim(aliquotas)) - 1)

    If Len(Trim(aliquotas)) > 0 And nRet > 0 Then
        arr = Split(aliquotas, ",")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0 Then
                Adodc1.Recordset.AddNew
                vAliquota = CDbl(Left(Trim(arr(vIndex)), 2))
                Adodc1.Recordset!Codigo = Padl(CStr((vIndex + 1)), 2, "0")
                Adodc1.Recordset!icms = IIf(vAliquota < 0, 0, vAliquota)
                Adodc1.Recordset!CODCAIXA = idCaixa
                Adodc1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                Adodc1.Recordset!ChavePrimaria = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
                Adodc1.Recordset.Update
            End If
        Next
        Daruma_CarregaAliquota = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Daruma_CarregaAliquota = False
End Function

Function Daruma_CarregaFormPG(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim vFormPG As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    
    vFormPG = Space(1027)
    nRet = Daruma_FI_VerificaFormasPagamentoEx(vFormPG)
    vFormPG = Left(Trim(vFormPG), Len(Trim(vFormPG)) - 1)
    vFormPG = Replace(vFormPG, "0", "")
    vFormPG = Replace(vFormPG, "1", "")
    vFormPG = Replace(vFormPG, "2", "")
    vFormPG = Replace(vFormPG, "3", "")
    vFormPG = Replace(vFormPG, "4", "")
    vFormPG = Replace(vFormPG, "5", "")
    vFormPG = Replace(vFormPG, "6", "")
    vFormPG = Replace(vFormPG, "7", "")
    vFormPG = Replace(vFormPG, "8", "")
    vFormPG = Replace(vFormPG, "9", "")
    If Len(Trim(vFormPG)) > 0 And nRet > 0 Then
        arr = Split(vFormPG, ",")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If (arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0) Then
                If Len(Trim(arr(vIndex))) > 0 And Trim(arr(vIndex)) <> "Valor Recebido" And Trim(arr(vIndex)) <> "Troco" Then
                    adoFormPG.Recordset.AddNew
                    adoFormPG.Recordset!id = GerarNovoCodigoTabela(adoFormPG.ConnectionString, "CondicoesdeVenda")
                    adoFormPG.Recordset!descricao = Trim(arr(vIndex))
                    adoFormPG.Recordset!CODCAIXA = idCaixa
                    adoFormPG.Recordset!LOJA = vCodigoLoja
                    adoFormPG.Recordset.Update
                End If
            End If
        Next
        Atualiza_List
        Daruma_CarregaFormPG = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Daruma_CarregaFormPG = False
Resume Next
End Function
Function Elgin_CarregaFormPG(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim vFormPG As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    
    vFormPG = Space(3016)
    nRet = Elgin_VerificaFormasPagamento(vFormPG)
    vFormPG = Left(Trim(vFormPG), Len(Trim(vFormPG)) - 1)
    vFormPG = Replace(vFormPG, "0", "")
    vFormPG = Replace(vFormPG, "1", "")
    vFormPG = Replace(vFormPG, "2", "")
    vFormPG = Replace(vFormPG, "3", "")
    vFormPG = Replace(vFormPG, "4", "")
    vFormPG = Replace(vFormPG, "5", "")
    vFormPG = Replace(vFormPG, "6", "")
    vFormPG = Replace(vFormPG, "7", "")
    vFormPG = Replace(vFormPG, "8", "")
    vFormPG = Replace(vFormPG, "9", "")
    If Len(Trim(vFormPG)) > 0 And nRet > 0 Then
        arr = Split(vFormPG, ",")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If (arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0) Then
                If Len(Trim(arr(vIndex))) > 0 And Trim(arr(vIndex)) <> "Valor Recebido" And Trim(arr(vIndex)) <> "Troco" Then
                    adoFormPG.Recordset.AddNew
                    adoFormPG.Recordset!id = GerarNovoCodigoTabela(adoFormPG.ConnectionString, "CondicoesdeVenda")
                    adoFormPG.Recordset!descricao = Trim(arr(vIndex))
                    adoFormPG.Recordset!CODCAIXA = idCaixa
                    adoFormPG.Recordset!LOJA = vCodigoLoja
                    adoFormPG.Recordset.Update
                End If
            End If
        Next
        Atualiza_List
        Elgin_CarregaFormPG = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Elgin_CarregaFormPG = False
Resume Next
End Function

Function NCR_CarregaAliquota(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim nPr, nQt As Currency
Dim cComando As String
Dim cResposta As String
Dim nRet, vTotalArr, vIndex As Integer
Dim nTamanho As Long
Dim arr As Variant

    NCR_CarregaAliquota = False
    If PortaAberta = False Then
        nretPorta = NCR_AbrePortaSerial()
        PortaAberta = True
    End If
    
    cResposta = Space(1024)
    nTamanho = 1024
    
    cComando = "40" + Chr(13) + Chr(0)
    
    nRet = EnviaComando(cComando, cResposta, 1024)
    nRet = NCR_VerStatusImpressora(cComando)
    nPosAliquota = InStr(cResposta, cPercentualBusca)
    If Len(Trim(cResposta)) > 0 Then
        arr = Split(cResposta, "\")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr - 1
            If arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0 Then
                Adodc1.Recordset.AddNew
                vAliquota = Right(Trim(arr(vIndex)), Len(Trim(arr(vIndex))) - 1)
                If vAliquota <> "0000" Then
                    vAliquota = CDbl(Replace(vAliquota, "00", ""))
                Else
                    vAliquota = "0"
                End If
                Select Case vAliquota
                Case 17
                    Adodc1.Recordset!Codigo = "T2"
                Case Else
                    Adodc1.Recordset!Codigo = "T" & CStr(vIndex + 1)
                End Select
                Adodc1.Recordset!icms = IIf(vAliquota < 0, 0, vAliquota)
                Adodc1.Recordset!CODCAIXA = idCaixa
                Adodc1.Recordset!ChavePrimaria = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
                Adodc1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                Adodc1.Recordset.Update
            End If
            Adodc1.Recordset!CODCAIXA = idCaixa
            Adodc1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
            Adodc1.Recordset.Update
        Next
        NCR_CarregaAliquota = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
NCR_CarregaAliquota = False

End Function

Function Bematech_CarregaAliquota(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim aliquotas As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant

    Bematech_CarregaAliquota = False
    
    If (LocalRetorno = "1") Then 'Grava retorno em arquivo
        aliquotas = Space(1)
    Else
        aliquotas = Space(79)
    End If
    Adodc1.Refresh
    With Adodc1.Recordset
         If .AbsolutePosition > 0 Then
            .MoveFirst
            While Not .EOF
                      .Delete
                      .MoveNext
            Wend
         End If
    End With

    RetornoBematech = Bematech_FI_RetornoAliquotas(aliquotas)
    If Len(Trim(aliquotas)) > 0 And RetornoBematech > 0 Then
        arr = Split(aliquotas, ",")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0 Then
                Adodc1.Recordset.AddNew
                vAliquota = CDbl(Left(Trim(arr(vIndex)), 2))
                Select Case vAliquota
                Case 17
                    Adodc1.Recordset!Codigo = "Ta"
                Case Else
                    Adodc1.Recordset!Codigo = "T" & CStr(vAliquota)
                End Select
                Adodc1.Recordset!ChavePrimaria = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
                Adodc1.Recordset!icms = IIf(vAliquota < 0, 0, vAliquota)
                Adodc1.Recordset!CODCAIXA = idCaixa
                Adodc1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                Adodc1.Recordset.Update
            End If
        Next
        Bematech_CarregaAliquota = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Bematech_CarregaAliquota = False
End Function

Private Sub btCarregar2_Click()
On Error GoTo Erro
            
    If Len(Trim(Combo1.Text)) > 0 And datPrimaryRs.Recordset.AbsolutePosition >= 1 Then
        adoFormPG.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE CodCaixa=" & datPrimaryRs.Recordset!Codigo & " AND Loja=" & vCodigoLoja
        adoFormPG.Refresh
        If adoFormPG.Recordset.RecordCount > 0 Then
            adoFormPG.Recordset.MoveFirst
            While Not adoFormPG.Recordset.EOF
                adoFormPG.Recordset.Delete
                adoFormPG.Recordset.MoveFirst
            Wend
        End If
        If Trim(Combo1.Text) = "NCR" Then
            If NCR_CarregaAliquota(datPrimaryRs.Recordset!id) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
        ElseIf Trim(Combo1.Text) = "Bematech MP20 FII" Or Trim(Combo1.Text) = "Bematech MP20 FI" Then
        
            If Not CarregarFormasBematech() Then
               MsgBox "Não foi possível carregar forma de pagemento", vbInformation
            End If
            
        ElseIf Trim(Combo1.Text) = "Daruma" Then
            If Daruma_CarregaFormPG(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
            MsgBox "É necessário informar o Identificador de cada Forma de Pagamento.", vbInformation, "DinnamuS"
        ElseIf Trim(Combo1.Text) = "Daruma Framework" Then
            If Darumaframework_CarregaFormPG(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
            MsgBox "É necessário informar o Identificador de cada Forma de Pagamento.", vbInformation, "DinnamuS"
        ElseIf Trim(Combo1.Text) = "SWEDA MFD STxxxx" Then
            If Sweda_CarregaFormPG(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
            MsgBox "É necessário informar o Identificador de cada Forma de Pagamento.", vbInformation, "DinnamuS"
        ElseIf Trim(Combo1.Text) = "Elgin X5,600,FIT" Then
            If Elgin_CarregaFormPG(datPrimaryRs.Recordset!Codigo) = False Then
                MsgBox "Não foi possível ler as alíquotas da impressora ECF.", vbCritical, "Automação DinnamuS"
            End If
            MsgBox "É necessário informar o Identificador de cada Forma de Pagamento.", vbInformation, "DinnamuS"
            
        End If
        
    Else
        MsgBox "Escolha uma impressora fiscal.", vbInformation, "Automação DinnamuS"
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub
Function CarregarFormasBematech() As Boolean
On Error GoTo skdjsk
Dim clFormas As New Collection
Dim cForma As String
Dim formas As String

Dim FormasAux As String

Dim vrForma As Variant

If (LocalRetorno = "1") Then 'Grava retorno em arquivo
    formas = Space(1)
Else
    formas = Space(3016)
End If

retorno = Bematech_FI_VerificaFormasPagamento(formas)
vrForma = Split(formas, ",")

For j = 0 To UBound(vrForma) - 1
    If Left(vrForma(j), 1) <> " " Then
        cForma = LTrim(RTrim(Mid(vrForma(j), 1, InStr(1, vrForma(j), "0") - 1)))
        If Len(Trim(cForma)) > 0 Then
            adoFormPG.Recordset.AddNew
            adoFormPG.Recordset!id = GerarNovoCodigoTabela(adoFormPG.ConnectionString, "CondicoesdeVenda")
            adoFormPG.Recordset!descricao = cForma
            adoFormPG.Recordset!CODCAIXA = txtFields(0)
            adoFormPG.Recordset!LOJA = vCodigoLoja
            adoFormPG.Recordset.Update
        End If
    End If
Next

    
CarregarFormasBematech = True
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function
Private Sub Check1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Check2.SetFocus
    End If
End Sub

Private Sub Check2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdUpdate.SetFocus
    End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo askdjask
            
    With datPrimaryRs.Recordset
      
         .AddNew
         !LOJA = RetornaCodigoLojaMatriz
         !status = "F"
         !caixaoff = False
         !pdvoff = 0
         txtFields(0).SetFocus
         .Update
    End With
    datPrimaryRs.Refresh
    datPrimaryRs.Recordset.MoveLast
            
            
            
            Exit Sub
askdjask:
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
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()
       Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cmdDelete_Click()

On Error GoTo DFJDKJFDK
            
            With datPrimaryRs.Recordset
                
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    
                    If Not CaixaPodeSerExcluido(True) Then Exit Sub
                    
                    nRet = MsgBox("Confirma exclusão do Caixa ?", vbYesNo + vbInformation, "Cadastro de Caixa")
                    
                    If nRet = 6 Then
                      .Delete
                      .MoveNext
                    End If
                 End If
            End With
            datPrimaryRs.Refresh
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
               txtFields(0) = datPrimaryRs.Recordset!Codigo
            End If
Exit Sub
DFJDKJFDK:
MsgBox Err.Description
Resume Next
End Sub
Function CaixaPodeSerExcluido(bExibirMsg As Boolean) As Boolean
On Error GoTo sdjskj

If cnConexaoUniversal.Execute("select * from abrircaixa where objetocaixa=" & datPrimaryRs.Recordset.Fields("codigo").Value).RecordCount > 0 Then
   If bExibirMsg Then
      MsgBox "O caixa já possui movimentos de abertura", vbExclamation
   End If
Else
    CaixaPodeSerExcluido = True
End If

Exit Function
sdjskj:
MsgBox Err.Description

End Function
Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cmdUpdate_Click()
On Error GoTo DFKDFJK

            With datPrimaryRs.Recordset
               .Update
               .MoveLast
            End With
            datPrimaryRs.Refresh
            
            
Exit Sub
DFKDFJK:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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


Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(Trim(Combo1)) = 0 Then
            MsgBox "Campo codigo não pode ser vazio"
            Exit Sub
        Else
            Combo2.SetFocus
        End If
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(Trim(Combo2)) = 0 Then
            MsgBox "Campo codigo não pode ser vazio"
            Exit Sub
        Else
            SendKeys "{tab}"
            SSTab1.Tab = 1
        End If
    End If
End Sub


Private Sub Combo3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Combo1.SetFocus
    SSTab1.Tab = 0
End If
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo DFKJFDKJ
Dim arrLetras As Variant
Dim vLetras As String
Dim Contador As Integer
    With datPrimaryRs.Recordset
        If .RecordCount = 0 Or .AbsolutePosition <= 0 Then Exit Sub
        If IsNull(!Codigo) Then Exit Sub
        If Len(Trim(!Codigo)) = 0 Then Exit Sub
        If Not !AbilitarTEF Then
            Check1.Value = 0
        End If
        
        Adodc1.RecordSource = "SELECT * FROM aliquotas WHERE CodCaixa=" & !Codigo & " AND Loja=" & vCodigoLoja
        Adodc1.Refresh
        adoFormPG.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE CodCaixa=" & !Codigo & " AND Loja=" & vCodigoLoja
        adoFormPG.Refresh
        Atualiza_List
        dgAliquotas.Refresh
    End With
    
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Atualiza_List()
On Error GoTo DFKJFDKJ
Dim arrLetras As Variant
Dim vLetras As String
Dim Contador As Integer

    adoConsulta.RecordSource = "SELECT CodigoFormPG FROM CondicoesdeVenda WHERE CodCaixa=" & datPrimaryRs.Recordset!Codigo & " AND Loja=" & vCodigoLoja
    adoConsulta.Refresh
    vLetras = "A,B,C,D,E,F,G,H,I,J,L,M,N,O,P,Q,R,S,T,U,V,X,Z"
    If adoConsulta.Recordset.RecordCount > 0 Then
        adoConsulta.Recordset.MoveFirst
        While Not adoConsulta.Recordset.EOF
            If IsNull(adoConsulta.Recordset!CodigoFormPG) = False And Len(Trim(adoConsulta.Recordset!CodigoFormPG)) > 0 Then
                vLetras = Replace(vLetras, adoConsulta.Recordset!CodigoFormPG & ",", "")
            End If
            adoConsulta.Recordset.MoveNext
        Wend
        arrLetras = Split(vLetras, ",")
        lsIdentific.Clear
        For Contador = 0 To UBound(arrLetras, 1)
            lsIdentific.AddItem arrLetras(Contador)
        Next
    Else
        lsIdentific.Clear
    End If
    
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  Check1.SetFocus
End If
End Sub

Private Sub dcFilial_LostFocus()
On Error GoTo skjdskjd
With datPrimaryRs.Recordset
    If CaixaPodeSerExcluido(False) Then
        If Not IsNumeric(dcFilial.BoundText) Then
            MsgBox "O local de estoque é obrigatoria", vbExclamation
            dcFilial.SetFocus
        End If
    Else
        If IIf(IsNull(datPrimaryRs.Recordset.Fields("filial").Value), 0, datPrimaryRs.Recordset.Fields("filial").Value) <> dcFilial.BoundText Then
            MsgBox "O caixa já inicializado e possui movimentos. Alteração da filial Negada", vbExclamation
            dcFilial.BoundText = datPrimaryRs.Recordset.Fields("filial").Value
        End If
    End If

End With

Exit Sub
skjdskjd:
MsgBox Err.Description
End Sub

Private Sub dgFormPG_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DFKJFDKJ

    With datPrimaryRs.Recordset
        If ColIndex = 1 And .AbsolutePosition > 0 Then
            lsIdentific.Top = 230 + dgFormPG.Top + (230 * dgFormPG.Row)
            lsIdentific.Left = dgFormPG.Left + dgFormPG.Columns(1).Left
            lsIdentific.Visible = True
            lsIdentific.SetFocus
        End If
    End With

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dgFormPG_KeyPress(KeyAscii As Integer)
On Error GoTo DFKJFDKJ

If dgFormPG.Col = 1 Then
    KeyAscii = 0
    With datPrimaryRs.Recordset
        If .AbsolutePosition > 0 Then
            lsIdentific.Top = 230 + dgFormPG.Top + (230 * dgFormPG.Row)
            lsIdentific.Left = dgFormPG.Left + dgFormPG.Columns(1).Left
            lsIdentific.Visible = True
            lsIdentific.SetFocus
        End If
    End With
End If

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dgFormPG_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DFKJFDKJ

If dgFormPG.Col = 1 Then
    If KeyCode = 46 Then
        If adoFormPG.Recordset.AbsolutePosition > 0 Then
            adoFormPG.Recordset!CodigoFormPG = Null
            adoFormPG.Recordset.Update
        End If
    End If
End If

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo DFKJFDKJ

nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

datPrimaryRs.RecordSource = "SELECT * FROM caixas WHERE LOJA=" & RetornaCodigoLojaMatriz & " ORDER BY CODIGO"
datPrimaryRs.Refresh

AdoFilial.RecordSource = "select * from filial where codigoloja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, AdoFilial.ConnectionString) & ")"
AdoFilial.Refresh

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
PortaAberta = False
AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
  FechaConexaoUniversal , True
End Sub

Private Sub lsIdentific_DblClick()
On Error GoTo kjskdjsk

    With adoFormPG.Recordset
        If .AbsolutePosition > 0 Then
            If Len(Trim(lsIdentific.Text)) > 0 Then
                adoFormPG.Recordset!CodigoFormPG = lsIdentific.Text
                adoFormPG.Recordset.Update
                Atualiza_List
                lsIdentific.Visible = False
                dgFormPG.SetFocus
            End If
        End If
    End With

Exit Sub
kjskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub lsIdentific_KeyPress(KeyAscii As Integer)
On Error GoTo kjskdjsk

    If KeyAscii = 27 Then
        lsIdentific.Visible = False
        dgFormPG.SetFocus
    ElseIf KeyAscii = 13 Then
        With adoFormPG.Recordset
            If .AbsolutePosition > 0 Then
                If Len(Trim(lsIdentific.Text)) > 0 Then
                    adoFormPG.Recordset!CodigoFormPG = lsIdentific.Text
                    adoFormPG.Recordset.Update
                    Atualiza_List
                    lsIdentific.Visible = False
                    dgFormPG.SetFocus
                End If
            End If
        End With
    End If

Exit Sub
kjskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo kjskdjsk
If Index = 2 Then
   If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   'txtFields(0) = IIf(IsNull(datPrimaryRs.Recordset!codigo), "", datPrimaryRs.Recordset!codigo)
    '  dcFilial.BoundText = IIf(IsNull(datPrimaryRs.Recordset!filial), 0, datPrimaryRs.Recordset!filial)
   End If
ElseIf Index = 0 Then
       If IsNumeric(txtFields(0)) Then
            CarregarDadosAliquotaCondicoes txtFields(0)
       End If

End If

Exit Sub
kjskdjsk:
MsgBox Err.Description
Resume Next
End Sub
Private Function CarregarDadosAliquotaCondicoes(nCodigoCaixa As Integer)
On Error GoTo skjskk

Adodc1.RecordSource = "select * from aliquotas where codcaixa=" & nCodigoCaixa
Adodc1.Refresh


adoFormPG.RecordSource = "SELECT * FROM CondicoesdeVenda where codcaixa=" & nCodigoCaixa
adoFormPG.Refresh


Exit Function
skjskk:
MsgBox Err.Description

End Function
Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index = 0 Then
                  If Index = 0 Then
                    If Len(Trim(txtFields(0))) = 0 Then
                        MsgBox "Campo codigo não pode ser vazio"
                         
                        Exit Sub
                    End If
                  End If
                  
               Else
                  SendKeys "{tab}"
                  '`Combo3.SetFocus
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
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
If Index = 3 Then
    dcFilial.SetFocus
End If
End Sub
Function Sweda_CarregaFormPG(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim vFormPG As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    
    vFormPG = Space(275)
    nRet = ECF_VerificaDescricaoFormasPagamento(vFormPG)
    
    vFormPG = Replace(vFormPG, ".", "")
    
    If Len(Trim(vFormPG)) > 0 And nRet > 0 Then
        arr = Split(vFormPG, ",")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If (arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0) Then
                If Len(Trim(arr(vIndex))) > 0 And Trim(arr(vIndex)) <> "Valor Recebido" And Trim(arr(vIndex)) <> "Troco" Then
                    adoFormPG.Recordset.AddNew
                    adoFormPG.Recordset!id = GerarNovoCodigoTabela(adoFormPG.ConnectionString, "CondicoesdeVenda")
                    adoFormPG.Recordset!descricao = Trim(arr(vIndex))
                    adoFormPG.Recordset!CODCAIXA = idCaixa
                    adoFormPG.Recordset!LOJA = vCodigoLoja
                    adoFormPG.Recordset.Update
                End If
            End If
        Next
        Atualiza_List
        Sweda_CarregaFormPG = True
    End If
    ECF_FechaPortaSerial
    
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Sweda_CarregaFormPG = False
Resume Next
End Function



Function Darumaframework_CarregaFormPG(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim vFormPG As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    
    vFormPG = Space(330)
    nRet = rLerMeiosPagto_ECF_Daruma(vFormPG)
    
    If Len(Trim(vFormPG)) > 0 And nRet > 0 Then
        arr = Split(vFormPG, ";")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If (arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0) Then
                If Len(Trim(arr(vIndex))) > 0 And Trim(arr(vIndex)) <> "Valor Recebido" And Trim(arr(vIndex)) <> "Troco" Then
                    adoFormPG.Recordset.AddNew
                    adoFormPG.Recordset!id = GerarNovoCodigoTabela(adoFormPG.ConnectionString, "CondicoesdeVenda")
                    adoFormPG.Recordset!descricao = Trim(arr(vIndex))
                    adoFormPG.Recordset!CODCAIXA = idCaixa
                    adoFormPG.Recordset!LOJA = vCodigoLoja
                    adoFormPG.Recordset.Update
                End If
            End If
        Next
        Atualiza_List
        Darumaframework_CarregaFormPG = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Darumaframework_CarregaFormPG = False
Resume Next
End Function

Function DarumaFramework_CarregaAliquota(idCaixa As Double) As Boolean
On Error GoTo DKFJDKFJDK

Dim aliquotas As String
Dim nRet, vTotalArr, vIndex As Integer
Dim vAliquota As Double
Dim arr As Variant
    aliquotas = Space(150)
    nRet = rLerAliquotas_ECF_Daruma(aliquotas)
    aliquotas = Left(Trim(aliquotas), Len(Trim(aliquotas)) - 1)

    If Len(Trim(aliquotas)) > 0 And nRet > 0 Then
        arr = Split(aliquotas, ";")
        vTotalArr = UBound(arr, 1)
        For vIndex = 0 To vTotalArr
            If arr(vIndex) <> Empty Or Len(Trim(arr(vIndex))) > 0 Then
                
                cTextoAliquota = arr(vIndex)
                If cTextoAliquota Like "T*" And Len(Trim(cTextoAliquota)) > 0 Then
                    cTextoAliquota = Right(cTextoAliquota, 4)
                    cTextoAliquota = Left(cTextoAliquota, 2) & "," & Right(cTextoAliquota, 2)
                End If
                If IsNumeric(cTextoAliquota) Then
                    vAliquota = CDbl(cTextoAliquota)
                    If vAliquota > 0 Then
                        Adodc1.Recordset.AddNew
                        Adodc1.Recordset!Codigo = Padl(CStr((vIndex + 1)), 2, "0")
                        Adodc1.Recordset!icms = IIf(vAliquota < 0, 0, vAliquota)
                        Adodc1.Recordset!CODCAIXA = idCaixa
                        Adodc1.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                        Adodc1.Recordset!ChavePrimaria = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
                        Adodc1.Recordset.Update
                    End If
                End If
            End If
        Next
        DarumaFramework_CarregaAliquota = True
    End If
    
Exit Function
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
DarumaFramework_CarregaAliquota = False
End Function

