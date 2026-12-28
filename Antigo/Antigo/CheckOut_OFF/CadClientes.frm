VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form cadclientes 
   Caption         =   "Cadastro de Clientes"
   ClientHeight    =   8490
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "CadClientes.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame6 
      Height          =   8480
      Left            =   10440
      TabIndex        =   106
      Top             =   0
      Width           =   1335
      Begin VB.CommandButton command1 
         Caption         =   "&Imprimir - F5"
         Height          =   765
         Index           =   3
         Left            =   120
         Picture         =   "CadClientes.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   112
         Top             =   5295
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Index           =   1
         Left            =   100
         Picture         =   "CadClientes.frx":298E
         Style           =   1  'Graphical
         TabIndex        =   110
         Top             =   6780
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Index           =   4
         Left            =   120
         Picture         =   "CadClientes.frx":3590
         Style           =   1  'Graphical
         TabIndex        =   109
         Top             =   3810
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Index           =   2
         Left            =   100
         Picture         =   "CadClientes.frx":4206
         Style           =   1  'Graphical
         TabIndex        =   108
         Top             =   2325
         Width           =   1095
      End
      Begin VB.CommandButton command1 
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
         Index           =   0
         Left            =   100
         Picture         =   "CadClientes.frx":4C7A
         Style           =   1  'Graphical
         TabIndex        =   107
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Height          =   8310
         Left            =   30
         TabIndex        =   111
         Top             =   120
         Width           =   1260
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID1 
      Bindings        =   "CadClientes.frx":5839
      Height          =   2325
      Left            =   120
      TabIndex        =   74
      Top             =   90
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   4101
      _Version        =   393216
      AllowUpdate     =   -1  'True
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "LISTAGEM DE CLIENTES"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "CODIGO"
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
         DataField       =   "CPF"
         Caption         =   "CPF/CNPJ"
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
         DataField       =   "ENDERECO"
         Caption         =   "ENDEREÇO"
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
            ColumnWidth     =   975,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3479,811
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3449,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtcli1 
      Height          =   330
      Left            =   1140
      Top             =   1230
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
      RecordSource    =   "select * from clientes where codigo = null order by CODIGO"
      Caption         =   ""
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
   Begin TabDlg.SSTab sstab1 
      Height          =   4545
      Left            =   120
      TabIndex        =   0
      Top             =   3915
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   8017
      _Version        =   393216
      Style           =   1
      Tabs            =   6
      TabsPerRow      =   6
      TabHeight       =   520
      TabCaption(0)   =   "&Geral"
      TabPicture(0)   =   "CadClientes.frx":584E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblLabels(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblLabels(1)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblLabels(2)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblLabels(3)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblLabels(4)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "lblLabels(5)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblLabels(6)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "lblLabels(7)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "lblLabels(8)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "lblLabels(9)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "lblLabels(10)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "lblLabels(11)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "lblLabels(12)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "lblLabels(15)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "CPF(17)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "CPF(0)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "lblLabels(38)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "lblLabels(13)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "CPF(1)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "CPF(2)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "MaskEdBox6"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "MaskEdBox5"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "MaskEdBox4"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "MaskEdBox2"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Frame1"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtFields(0)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtFields(1)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtFields(2)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtFields(3)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtFields(4)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "txtFields(5)"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "txtFields(6)"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtFields(7)"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "txtFields(8)"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "txtFields(9)"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "txtFields(12)"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "txtFields(14)"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Check1"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "txtFields(16)"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "MaskEdBox1"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Combo1"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "bloquear"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "txtFields(10)"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).ControlCount=   43
      TabCaption(1)   =   "&Complemento"
      TabPicture(1)   =   "CadClientes.frx":586A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label5"
      Tab(1).Control(1)=   "lblLabels(22)"
      Tab(1).Control(2)=   "lblLabels(23)"
      Tab(1).Control(3)=   "lblLabels(24)"
      Tab(1).Control(4)=   "lblLabels(25)"
      Tab(1).Control(5)=   "lblLabels(26)"
      Tab(1).Control(6)=   "lblLabels(27)"
      Tab(1).Control(7)=   "lblLabels(28)"
      Tab(1).Control(8)=   "lblLabels(29)"
      Tab(1).Control(9)=   "lblLabels(30)"
      Tab(1).Control(10)=   "lblLabels(31)"
      Tab(1).Control(11)=   "lblLabels(39)"
      Tab(1).Control(12)=   "txtFields(23)"
      Tab(1).Control(13)=   "txtFields(24)"
      Tab(1).Control(14)=   "txtFields(25)"
      Tab(1).Control(15)=   "txtFields(26)"
      Tab(1).Control(16)=   "txtFields(27)"
      Tab(1).Control(17)=   "txtFields(28)"
      Tab(1).Control(18)=   "txtFields(29)"
      Tab(1).Control(19)=   "txtFields(30)"
      Tab(1).Control(20)=   "txtFields(31)"
      Tab(1).Control(21)=   "Combo2"
      Tab(1).Control(22)=   "DataCombo1"
      Tab(1).Control(23)=   "txtFields(11)"
      Tab(1).ControlCount=   24
      TabCaption(2)   =   "&Referências"
      TabPicture(2)   =   "CadClientes.frx":5886
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "&Fiador"
      TabPicture(3)   =   "CadClientes.frx":58A2
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame2"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "&Historico"
      TabPicture(4)   =   "CadClientes.frx":58BE
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "historico"
      Tab(4).Control(1)=   "gradehistorico"
      Tab(4).ControlCount=   2
      TabCaption(5)   =   "&Detalhes"
      TabPicture(5)   =   "CadClientes.frx":58DA
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Label3"
      Tab(5).Control(1)=   "Line1"
      Tab(5).Control(2)=   "tabstatus"
      Tab(5).Control(3)=   "status"
      Tab(5).Control(4)=   "DataGrid1"
      Tab(5).Control(5)=   "Frame5"
      Tab(5).Control(6)=   "Command2"
      Tab(5).Control(7)=   "Command3"
      Tab(5).Control(8)=   "Command4"
      Tab(5).ControlCount=   9
      Begin VB.TextBox txtFields 
         DataField       =   "salario"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   11
         Left            =   -70395
         TabIndex        =   116
         Top             =   3810
         Width           =   1965
      End
      Begin VB.CommandButton Command4 
         Caption         =   "A&tualizar Campos"
         Height          =   360
         Left            =   -66675
         TabIndex        =   113
         Top             =   3405
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Remover"
         Height          =   360
         Left            =   -74865
         TabIndex        =   105
         Top             =   3735
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Adicionar Status ao Cliente"
         Height          =   360
         Left            =   -68805
         TabIndex        =   104
         Top             =   3405
         Width           =   2130
      End
      Begin VB.Frame Frame5 
         Caption         =   "Status Disponíveis"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2580
         Left            =   -68820
         TabIndex        =   102
         Top             =   795
         Width           =   3780
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "CadClientes.frx":58F6
            Height          =   2145
            Left            =   180
            TabIndex        =   103
            Top             =   315
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   3784
            _Version        =   393216
            AllowUpdate     =   -1  'True
            BackColor       =   14680062
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            AllowAddNew     =   -1  'True
            AllowDelete     =   -1  'True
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
               DataField       =   "DESCRICAO"
               Caption         =   "Status"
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
                  ColumnWidth     =   659,906
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2369,764
               EndProperty
            EndProperty
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "CadClientes.frx":590E
         Height          =   2895
         Left            =   -74865
         TabIndex        =   100
         Top             =   840
         Width           =   5550
         _ExtentX        =   9790
         _ExtentY        =   5106
         _Version        =   393216
         AllowUpdate     =   -1  'True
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "codstatus"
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
            DataField       =   "data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yy"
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
               ColumnWidth     =   629,858
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2745,071
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1409,953
            EndProperty
         EndProperty
      End
      Begin VB.TextBox txtFields 
         DataField       =   "NATURALIDADE"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   10
         Left            =   5040
         TabIndex        =   96
         Top             =   2265
         Width           =   1575
      End
      Begin VB.CommandButton bloquear 
         Caption         =   "&Bloquear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   375
         TabIndex        =   95
         Top             =   4065
         Width           =   1380
      End
      Begin VB.Frame Frame2 
         Caption         =   "Dados do Fiador"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2865
         Left            =   -74790
         TabIndex        =   80
         Top             =   540
         Width           =   9480
         Begin VB.TextBox txtFields 
            DataField       =   "FIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   38
            Left            =   240
            TabIndex        =   86
            Top             =   570
            Width           =   6000
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ENDERECOFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   39
            Left            =   210
            TabIndex        =   85
            Top             =   1095
            Width           =   8985
         End
         Begin VB.TextBox txtFields 
            DataField       =   "MAEFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   40
            Left            =   195
            TabIndex        =   84
            Top             =   1650
            Width           =   4635
         End
         Begin VB.TextBox txtFields 
            DataField       =   "MAEFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   41
            Left            =   4890
            TabIndex        =   83
            Top             =   1650
            Width           =   4470
         End
         Begin VB.TextBox txtFields 
            DataField       =   "RGFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   42
            Left            =   180
            TabIndex        =   82
            Top             =   2175
            Width           =   2460
         End
         Begin VB.TextBox txtFields 
            DataField       =   "CPFFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   43
            Left            =   2700
            TabIndex        =   81
            Top             =   2175
            Width           =   2280
         End
         Begin MSMask.MaskEdBox MaskEdBox3 
            DataField       =   "NASCFIADOR"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   5040
            TabIndex        =   94
            Top             =   2175
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   529
            _Version        =   393216
            BackColor       =   16777215
            Format          =   "dd/mm/yyyy"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            Caption         =   "Data Nasc:"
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
            Index           =   37
            Left            =   5085
            TabIndex        =   93
            Top             =   1965
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Nome:"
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
            Index           =   21
            Left            =   255
            TabIndex        =   92
            Top             =   390
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Endereço"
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
            Index           =   20
            Left            =   210
            TabIndex        =   91
            Top             =   885
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Pai:"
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
            Index           =   19
            Left            =   210
            TabIndex        =   90
            Top             =   1455
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Mãe:"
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
            Index           =   18
            Left            =   4890
            TabIndex        =   89
            Top             =   1455
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "RG:"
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
            Index           =   17
            Left            =   195
            TabIndex        =   88
            Top             =   1950
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "CPF:"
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
            Index           =   14
            Left            =   2745
            TabIndex        =   87
            Top             =   1950
            Width           =   1815
         End
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "CadClientes.frx":5923
         Height          =   285
         Left            =   -69000
         TabIndex        =   76
         Top             =   3090
         Visible         =   0   'False
         Width           =   3360
         _ExtentX        =   5927
         _ExtentY        =   503
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame Frame3 
         Caption         =   "Referências Comerciais"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1920
         Left            =   -74775
         TabIndex        =   58
         Top             =   450
         Width           =   9480
         Begin VB.TextBox txtFields 
            DataField       =   "FONER3"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   37
            Left            =   5985
            TabIndex        =   64
            Top             =   1485
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER3"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   36
            Left            =   195
            TabIndex        =   63
            Top             =   1485
            Width           =   5760
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER2"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   35
            Left            =   6000
            TabIndex        =   62
            Top             =   960
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER2"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   34
            Left            =   210
            TabIndex        =   61
            Top             =   960
            Width           =   5775
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER1"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   33
            Left            =   5985
            TabIndex        =   60
            Top             =   480
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER1"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   32
            Left            =   195
            TabIndex        =   59
            Top             =   465
            Width           =   5745
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone:"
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
            Index           =   16
            Left            =   6000
            TabIndex        =   70
            Top             =   1245
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Banco:"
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
            Index           =   32
            Left            =   210
            TabIndex        =   69
            Top             =   1260
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone:"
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
            Index           =   33
            Left            =   6000
            TabIndex        =   68
            Top             =   765
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Empresa:"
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
            Index           =   34
            Left            =   180
            TabIndex        =   67
            Top             =   765
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone"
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
            Index           =   35
            Left            =   5985
            TabIndex        =   66
            Top             =   270
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Empresa:"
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
            Index           =   36
            Left            =   210
            TabIndex        =   65
            Top             =   285
            Width           =   1815
         End
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00FFFFFF&
         DataField       =   "TIPORESIDENCIA"
         DataSource      =   "dtcli1"
         Height          =   315
         ItemData        =   "CadClientes.frx":593F
         Left            =   -74550
         List            =   "CadClientes.frx":594F
         TabIndex        =   57
         Text            =   "Combo2"
         Top             =   900
         Width           =   2595
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00FFFFFF&
         DataField       =   "ESTADOCIVIL"
         DataSource      =   "dtcli1"
         Height          =   315
         ItemData        =   "CadClientes.frx":5979
         Left            =   2025
         List            =   "CadClientes.frx":5989
         TabIndex        =   56
         Top             =   2820
         Width           =   2445
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "NASC"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   330
         TabIndex        =   55
         Top             =   2820
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtFields 
         DataField       =   "salarioatual"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   31
         Left            =   -67358
         TabIndex        =   54
         Top             =   3930
         Width           =   1410
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TEMPOSERVICO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   30
         Left            =   -72375
         TabIndex        =   52
         Top             =   3810
         Width           =   1965
      End
      Begin VB.TextBox txtFields 
         DataField       =   "BAIRROTRABALHO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   29
         Left            =   -74550
         TabIndex        =   50
         Top             =   3810
         Width           =   2070
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ENDERECOTRABALHO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   28
         Left            =   -74550
         TabIndex        =   48
         Top             =   3090
         Width           =   5460
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cargo"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   27
         Left            =   -69000
         TabIndex        =   46
         Top             =   2370
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ONDETRABALHA"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   26
         Left            =   -74550
         TabIndex        =   44
         Top             =   2370
         Width           =   5475
      End
      Begin VB.TextBox txtFields 
         DataField       =   "mae"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   25
         Left            =   -70080
         TabIndex        =   42
         Top             =   1650
         Width           =   4455
      End
      Begin VB.TextBox txtFields 
         DataField       =   "PAI"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   24
         Left            =   -74550
         TabIndex        =   40
         Top             =   1650
         Width           =   4455
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TEMPORESIDENCIA"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   23
         Left            =   -71940
         TabIndex        =   38
         Top             =   900
         Width           =   1860
      End
      Begin VB.TextBox txtFields 
         DataField       =   "rg"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   16
         Left            =   7800
         TabIndex        =   35
         Top             =   4065
         Width           =   2055
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Bloqueio Cliente"
         DataField       =   "BLOQUEIO"
         DataSource      =   "dtcli1"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   390
         TabIndex        =   31
         Top             =   3720
         Width           =   2070
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00FFFFFF&
         DataField       =   "MOTIVO"
         DataSource      =   "dtcli1"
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
         Height          =   285
         Index           =   14
         Left            =   2490
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   4065
         Width           =   2910
      End
      Begin VB.TextBox txtFields 
         DataField       =   "conjuge"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   12
         Left            =   4455
         TabIndex        =   25
         Top             =   2820
         Width           =   3705
      End
      Begin VB.TextBox txtFields 
         DataField       =   "celular"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   9
         Left            =   3435
         TabIndex        =   21
         Top             =   2280
         Width           =   1575
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone2"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   8
         Left            =   1845
         TabIndex        =   19
         Top             =   2280
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone1"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   7
         Left            =   300
         TabIndex        =   17
         Top             =   2265
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cep"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   6
         Left            =   6225
         TabIndex        =   15
         Top             =   1665
         Width           =   1725
      End
      Begin VB.TextBox txtFields 
         DataField       =   "uf"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   5
         Left            =   5640
         TabIndex        =   13
         Top             =   1665
         Width           =   570
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cidade"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   4
         Left            =   3705
         TabIndex        =   11
         Top             =   1665
         Width           =   1935
      End
      Begin VB.TextBox txtFields 
         DataField       =   "bairro"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   3
         Left            =   315
         TabIndex        =   9
         Top             =   1665
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "endereco"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   2
         Left            =   2415
         TabIndex        =   7
         Top             =   1095
         Width           =   7380
      End
      Begin VB.TextBox txtFields 
         DataField       =   "nome"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   1
         Left            =   3480
         TabIndex        =   5
         Top             =   615
         Width           =   6330
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00FFFFFF&
         DataField       =   "CODIGO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   0
         Left            =   2430
         TabIndex        =   3
         Top             =   615
         Width           =   1035
      End
      Begin VB.Frame Frame1 
         Caption         =   "Tipo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   945
         Left            =   285
         TabIndex        =   1
         Top             =   450
         Width           =   2055
         Begin VB.TextBox Text1 
            BackColor       =   &H00FFFFFF&
            DataField       =   "TIPOCLI"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   210
            MaxLength       =   1
            TabIndex        =   73
            Top             =   405
            Width           =   345
         End
         Begin VB.Label Label2 
            Caption         =   "&Fisica"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   660
            TabIndex        =   72
            Top             =   600
            Width           =   1305
         End
         Begin VB.Label Label1 
            Caption         =   "&Juridica"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   660
            TabIndex        =   71
            Top             =   300
            Width           =   1260
         End
      End
      Begin MSDataGridLib.DataGrid gradehistorico 
         Bindings        =   "CadClientes.frx":59B1
         Height          =   3975
         Left            =   -74610
         TabIndex        =   79
         Top             =   360
         Width           =   9360
         _ExtentX        =   16510
         _ExtentY        =   7011
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         Enabled         =   0   'False
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   1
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "Data da Ocorrencia"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Ocorrencia"
            Caption         =   "Ocorrência"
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
            DataField       =   "Detalhes"
            Caption         =   "Detalhes"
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
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1904,882
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   5685,166
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc status 
         Height          =   375
         Left            =   -70560
         Top             =   600
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   661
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
         RecordSource    =   "select * from status where codigo = null ORDER BY DESCRICAO"
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc tabstatus 
         Height          =   375
         Left            =   -66840
         Top             =   480
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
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
         RecordSource    =   $"CadClientes.frx":59C9
         Caption         =   ""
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
         Height          =   375
         Left            =   -66420
         Top             =   3960
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   661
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
         RecordSource    =   $"CadClientes.frx":5A08
         Caption         =   "cliente 1"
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
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "NASCONJUGE"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   8160
         TabIndex        =   27
         Top             =   2820
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox4 
         DataField       =   "CPF"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   5385
         TabIndex        =   34
         Top             =   4065
         Width           =   2430
         _ExtentX        =   4286
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         DataField       =   "cpfconjuge"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   330
         TabIndex        =   28
         Top             =   3360
         Width           =   2430
         _ExtentX        =   4286
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox6 
         DataField       =   "rgconjuge"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   2790
         TabIndex        =   29
         Top             =   3360
         Width           =   2430
         _ExtentX        =   4286
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label CPF 
         Caption         =   "RG Conjuge"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   2
         Left            =   2805
         TabIndex        =   119
         Top             =   3150
         Width           =   2295
      End
      Begin VB.Label CPF 
         Caption         =   "C.P.F. Conjuge"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   1
         Left            =   345
         TabIndex        =   118
         Top             =   3150
         Width           =   2295
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Salario"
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
         Index           =   39
         Left            =   -70395
         TabIndex        =   117
         Top             =   3510
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Nasc. Conjuge"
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
         Index           =   13
         Left            =   8160
         TabIndex        =   114
         Top             =   2595
         Width           =   1260
      End
      Begin VB.Line Line1 
         X1              =   -68355
         X2              =   -69330
         Y1              =   2115
         Y2              =   2115
      End
      Begin VB.Label Label3 
         Caption         =   "Status do Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74880
         TabIndex        =   101
         Top             =   450
         Width           =   4335
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Naturalidade:"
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
         Index           =   38
         Left            =   4995
         TabIndex        =   97
         Top             =   2055
         Width           =   1155
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Limite de Compra"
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
         Index           =   31
         Left            =   -67388
         TabIndex        =   53
         Top             =   3615
         Width           =   1470
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tempo de Servico:"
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
         Index           =   30
         Left            =   -72405
         TabIndex        =   51
         Top             =   3495
         Width           =   1620
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Bairro:"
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
         Index           =   29
         Left            =   -74550
         TabIndex        =   49
         Top             =   3495
         Width           =   570
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Endereço"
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
         Index           =   28
         Left            =   -74550
         TabIndex        =   47
         Top             =   2775
         Width           =   825
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cargo:"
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
         Index           =   27
         Left            =   -69000
         TabIndex        =   45
         Top             =   2055
         Width           =   570
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Empresa onde Trabalha:"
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
         Index           =   26
         Left            =   -74550
         TabIndex        =   43
         Top             =   2055
         Width           =   2085
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Mãe:"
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
         Index           =   25
         Left            =   -70050
         TabIndex        =   41
         Top             =   1335
         Width           =   435
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Pai:"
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
         Index           =   24
         Left            =   -74550
         TabIndex        =   39
         Top             =   1335
         Width           =   345
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tempo de Residencia:"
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
         Index           =   23
         Left            =   -71940
         TabIndex        =   37
         Top             =   585
         Width           =   1920
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Residencia:"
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
         Index           =   22
         Left            =   -74550
         TabIndex        =   36
         Top             =   585
         Width           =   1725
      End
      Begin VB.Label CPF 
         AutoSize        =   -1  'True
         Caption         =   "R.G./Insc. Estadual"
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
         Left            =   7845
         TabIndex        =   33
         Top             =   3855
         Width           =   1710
      End
      Begin VB.Label CPF 
         Caption         =   "C.P.F./C.N.P.J."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Index           =   17
         Left            =   5400
         TabIndex        =   30
         Top             =   3840
         Width           =   2295
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Motivo Bloqueio:"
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
         Index           =   15
         Left            =   2475
         TabIndex        =   26
         Top             =   3840
         Width           =   1440
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Conjuge:"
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
         Index           =   12
         Left            =   4440
         TabIndex        =   24
         Top             =   2595
         Width           =   765
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Estado Civil:"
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
         Index           =   11
         Left            =   2055
         TabIndex        =   23
         Top             =   2595
         Width           =   1080
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Dt.Nascimento:"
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
         Index           =   10
         Left            =   345
         TabIndex        =   22
         Top             =   2595
         Width           =   1320
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Celular:"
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
         Index           =   9
         Left            =   3405
         TabIndex        =   20
         Top             =   2055
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Fone2:"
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
         Index           =   8
         Left            =   1875
         TabIndex        =   18
         Top             =   2025
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Fone1:"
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
         Index           =   7
         Left            =   330
         TabIndex        =   16
         Top             =   2055
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cep:"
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
         Index           =   6
         Left            =   6210
         TabIndex        =   14
         Top             =   1440
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "UF:"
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
         Left            =   5640
         TabIndex        =   12
         Top             =   1455
         Width           =   315
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cidade:"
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
         Left            =   3690
         TabIndex        =   10
         Top             =   1455
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Bairro:"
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
         Index           =   3
         Left            =   360
         TabIndex        =   8
         Top             =   1455
         Width           =   570
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Endereco:"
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
         Left            =   2415
         TabIndex        =   6
         Top             =   885
         Width           =   885
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Nome:"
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
         Left            =   3495
         TabIndex        =   4
         Top             =   405
         Width           =   555
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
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
         Left            =   2445
         TabIndex        =   2
         Top             =   390
         Width           =   660
      End
      Begin VB.Label Label5 
         BorderStyle     =   1  'Fixed Single
         Height          =   855
         Left            =   -67680
         TabIndex        =   115
         Top             =   3480
         Width           =   2055
      End
   End
   Begin VB.TextBox CODCONSULTA 
      Height          =   285
      Left            =   2520
      Locked          =   -1  'True
      TabIndex        =   75
      Top             =   1965
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox novo 
      Height          =   285
      Left            =   3045
      Locked          =   -1  'True
      TabIndex        =   77
      Top             =   1365
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc DTCLI2 
      Height          =   375
      Left            =   5760
      Top             =   1320
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   661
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
      RecordSource    =   "select IDUNICO from clientes where codigo = null order by CODIGO"
      Caption         =   "cliente 1"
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
   Begin MSComDlg.CommonDialog seleimpressora 
      Left            =   3600
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Crystal.CrystalReport FichaCadastral 
      Left            =   2880
      Top             =   1080
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "fichacadastral.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.TextBox idcliente 
      BackColor       =   &H00FFFFFF&
      DataField       =   "idunico"
      DataSource      =   "dtcli1"
      Height          =   285
      Left            =   7680
      TabIndex        =   78
      Top             =   1320
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Frame Frame4 
      Caption         =   "Procurar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   105
      TabIndex        =   98
      Top             =   2400
      Width           =   10095
      Begin VB.OptionButton opCNPJ 
         Caption         =   "CN&PJ"
         Height          =   195
         Left            =   165
         TabIndex        =   127
         Top             =   1110
         Width           =   870
      End
      Begin VB.OptionButton opCPF 
         Caption         =   "&CPF"
         Height          =   195
         Left            =   180
         TabIndex        =   126
         Top             =   810
         Value           =   -1  'True
         Width           =   600
      End
      Begin VB.TextBox txtRG 
         Height          =   285
         Left            =   3450
         TabIndex        =   123
         Top             =   1035
         Width           =   2055
      End
      Begin VB.TextBox txtCodCliente 
         Height          =   300
         Left            =   75
         TabIndex        =   120
         Top             =   450
         Width           =   945
      End
      Begin VB.TextBox Text2 
         Height          =   300
         Left            =   1050
         TabIndex        =   99
         Top             =   450
         Width           =   8280
      End
      Begin MSMask.MaskEdBox txtCPFCNPJ 
         Height          =   300
         Left            =   1035
         TabIndex        =   124
         Top             =   1035
         Width           =   2430
         _ExtentX        =   4286
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label CPF 
         AutoSize        =   -1  'True
         Caption         =   "R.G./Insc. Estadual"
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
         Index           =   3
         Left            =   3495
         TabIndex        =   125
         Top             =   825
         Width           =   1710
      End
      Begin VB.Label Label7 
         Caption         =   "Nome"
         Height          =   225
         Left            =   1080
         TabIndex        =   122
         Top             =   195
         Width           =   795
      End
      Begin VB.Label Label6 
         Caption         =   "Codigo"
         Height          =   225
         Left            =   120
         TabIndex        =   121
         Top             =   195
         Width           =   795
      End
   End
End
Attribute VB_Name = "cadclientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub FRM_0002F9(KeyAscii As Integer)
         If KeyAscii = 13 Then
            SendKeys vbKeyTab
         End If
End Sub


Private Sub bloquear_Click()
On Error GoTo SDODFKJ
With dtcli1.Recordset


 
If bloquear.Caption = "Bloquear" Then
  cRetorno = InputBox("Informe o Motivo do Bloqueio", "Bloqueio de Cliente")
  If MsgBox("Confirma o Bloqueio do Clientes " & txtFields(1) & " ?", vbYesNo, "Bloqueio") = vbNo Then
     Exit Sub
  End If
  !Bloqueio = 1
  !motivo = IIf(Len(Trim(cRetorno)) = 0, "Bloqueado por DEBITO. Consultar Extrato do Cliente", cRetorno)
  !ultimaocorrencia = Date
  !codultimaocorrencia = 1
  .Update
  nCodCliente = !idunico
  With historico.Recordset
       .AddNew
       !idcliente = nCodCliente
       !Codigo = 1
       ![Data da Ocorrencia] = Date
       !Detalhes = "Cliente Bloqueado"
       .Update
  End With
  bloquear.Caption = "Desbloquear"
  txtFields(14).BackColor = &HFF&
  txtFields(14).ForeColor = &HFFFF&
  historico.Refresh
  
Else
  
  If MsgBox("Confirma o Desbloqueio do Cliente " & txtFields(1) & " ?", vbInformation, "Bloqueio") = vbNo Then
     Exit Sub
  End If
  !Bloqueio = 0
  !motivo = ""
  !ultimaocorrencia = Date
  !codultimaocorrencia = 5
  .Update
  nCodCliente = !idunico
  With historico.Recordset
       .AddNew
       !idcliente = nCodCliente
       !Codigo = 5
       ![Data da Ocorrencia] = Date
       !Detalhes = "Cliente Desbloqueado"
       .Update
  End With
  bloquear.Caption = "Bloquear"
  txtFields(14).BackColor = &HFFFFFF
  txtFields(14).ForeColor = &H0&
  historico.Refresh
End If
End With
Exit Sub
SDODFKJ:
MsgBox Err.Description
Resume Next
End Sub







Private Sub Check1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(14).SetFocus
            End If
End Sub


Private Sub Combo1_GotFocus()
Combo1.BackColor = &HC0FFFF
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(12).SetFocus
            End If
End Sub

Private Sub Combo1_LostFocus()
Combo1.BackColor = &HFFFFFF
End Sub

Private Sub Combo2_GotFocus()
            Combo2.BackColor = &HC0FFFF
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(23).SetFocus
            End If
            
End Sub
Function maiorCodigo() As String
         If Data1.Recordset.RecordCount = 0 Then
            maiorCodigo = 0
         Else
            Data1.Recordset.MoveFirst
            cCodigoMaior = Data1.Recordset!Codigo
            While Not Data1.Recordset.EOF
                  If Not IsNull(Data1.Recordset!Codigo) Then
                    If Data1.Recordset!Codigo > cCodigoMaior Then
                       cCodigoMaior = Data1.Recordset!Codigo
                    End If
                  End If
                  Data1.Recordset.MoveNext
            Wend
            maiorCodigo = cCodigoMaior
          End If
         
End Function

Private Sub Combo2_LostFocus()
Combo2.BackColor = &H80000005
End Sub

Private Sub Command1_Click(Index As Integer)
 On Error GoTo eroror
 If Index = 0 Then
    dtcli1.RecordSource = "select max(codigo) as expr1 from clientes where loja=" & Form1.lojaAtual.Recordset!Codigo
    dtcli1.Refresh
    dtcli1.Recordset.MoveLast
    If IsNull(dtcli1.Recordset!EXPR1) Then
       nCodcli = 1
    Else
       nCodcli = dtcli1.Recordset!EXPR1 + 1
    End If
    dtcli1.RecordSource = "select * from clientes where codigo=null"
    dtcli1.Refresh
    status.RecordSource = "select * from status where codigo=null"
    status.Refresh
  
 End If
With dtcli1.Recordset

Select Case Index
       Case 0
            Dim cCodigo As String
            
            .AddNew
            !LOJA = Form1.lojaAtual.Recordset!Codigo
            !Codigo = nCodcli
            !dataad = Date
            !NASC = Date
            !NASCONJUGE = Date
            !descf1 = 0
            !descf2 = 0
            .Update
            SSTab1.Tab = 0
            Text1.SetFocus
    
            status.RecordSource = "select * from status where codigo =" & Val(dtcli1.Recordset!idunico)
            status.Refresh
            
       Case 2
            With dtcli1.Recordset
                If .AbsolutePosition <= 0 Then
                    Exit Sub
                End If
                SendKeys "{right}"
                
                .Update
                If MsgBox("Confirma a impressão da Ficha de cadastro ?", vbYesNo, "Ficha Cadastral") = vbYes Then
                 
                   seleimpressora.ShowPrinter
                   ret = FichaCadastral.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
                   'FichaCadastral.WindowState = crptMaximized
                   'FichaCadastral.Destination = crptToPrinter
                   'FichaCadastral.PrinterName = Printer.DriverName
                   'FichaCadastral.PrinterPort = Printer.port
                   'FichaCadastral.PrinterDriver = Printer.DriverName
                   FichaCadastral.Destination = crptToPrinter
                   FichaCadastral.ReportFileName = "fichacad.rpt"
                   FichaCadastral.SelectionFormula = "{clientes.codigo}=" & Val(txtFields(0))
                   FichaCadastral.RetrieveDataFiles
                
                   FichaCadastral.Action = 1
                   
                End If
                .MoveLast
                status.RecordSource = "select * from status where codigo =NULL"
                status.Refresh
                dtcli1.RecordSource = "select * from clientes where codigo=null"
                dtcli1.Refresh
                    
            
            End With
       Case 1
            Unload Me
       Case 3
            Relclientes.Show 1
       Case 4
            nRet = MsgBox("Confirma a exclusão do cadastro ?", vbYesNo, "Clientes")
            If nRet = 6 Then
            If .AbsolutePosition + 1 > 0 Then
               dtcli1.Refresh
               .Delete
               dtcli1.Refresh
                
            End If
            End If
            

End Select
End With
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub Command1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
   Select Case KeyCode
                   Case vbKeyF2
                        Command1_Click (0)
                   Case vbKeyF3
                        Command1_Click (2)
                   Case vbKeyF4
                        Command1_Click (4)
                   Case vbKeyEscape
                         Command1_Click (1)
            End Select
 
End Sub

Private Sub Command2_Click()
On Error GoTo dfkjdfjk
     With tabstatus.Recordset
          If .AbsolutePosition > 0 Then
             nCodigoStatus = !Codigo
             cDescricao = !descricao
             With status.Recordset
                  If .RecordCount > 0 Then
                     .MoveFirst
                     .Find ("codstatus=" & nCodigoStatus)
                  End If
 
                  
                  If .EOF Then
                     dtcli1.Recordset.Update
                     .AddNew
                     !Codigo = dtcli1.Recordset!idunico
                     !codstatus = nCodigoStatus
                     !Data = Date
                     !descricao = Trim(cDescricao)
                     .Update
                  Else
                      MsgBox "Status ja incluido na ficha do cliente", vbInformation, "Status"
                  End If
             End With
             status.Refresh
          End If
     End With
     
Exit Sub
dfkjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()
On Error GoTo DFKDFJK

With status.Recordset
     If .AbsolutePosition > 0 Then
        .Delete
     End If
End With
status.Refresh

Exit Sub
DFKDFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Data1_Reposition()
            Data1.Caption = "Registro " & Data1.Recordset.AbsolutePosition + 1
            If Data1.Recordset.AbsolutePosition + 1 > 0 Then
          
            End If
            
End Sub

Private Sub Command4_Click()
On Error GoTo sjsjhs
    tabstatus.Refresh
Exit Sub
sjsjhs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo sjsjhs
If KeyAscii = 13 Then
  

If dtcli1.Recordset.RecordCount > 0 Then
TabProfissoes.Refresh
 With TabProfissoes.Recordset
      .MoveFirst
      .Find ("nome='" & DataCombo1 & "'")
      If .EOF Then
         MsgBox "Não achei a profissao"
         ProfClientes.Recordset!codprofissao = 0
      Else
         If ProfClientes.Recordset.AbsolutePosition <= 0 Then
         ProfClientes.Recordset.AddNew
         End If
         ProfClientes.Recordset!codprofissao = !Codigo
         ProfClientes.Recordset!Codigo = Val(txtFields(0))
         ProfClientes.Recordset!nomeprofissao = DataCombo1
         ProfClientes.Recordset.Update
         
      End If
 End With
 End If
 DataCombo1.Visible = False
Exit Sub
sjsjhs:
MsgBox Err.Description
End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode > 40 Then
               SendKeys "{" & Chr(KeyCode) & "}"
               Text2.SetFocus
            End If
            If KeyCode = 8 Then
               Text2.SetFocus
               SendKeys "{backspace}"
            End If
End Sub

Private Sub Form_Activate()
On Error GoTo ddfkjdf
nRet = VerificaAcesso(Me.Name)
           If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
           End If
           
           Text1.SetFocus
           SSTab1.Tab = 0
           Command1(0).SetFocus
           tabstatus.Refresh

           If Len(Trim(CODCONSULTA)) > 0 Then
              dtcli1.RecordSource = "SELECT * FROM CLIENTES WHERE CODIGO=" & Val(CODCONSULTA)
              dtcli1.Refresh
              status.RecordSource = "select * from status where codigo =" & Val(CODCONSULTA)
              status.Refresh
              
           End If
           If Len(Trim(novo)) > 0 Then
              novo = ""
              Text1.SetFocus
           End If
Exit Sub
ddfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradehistorico_KeyPress(KeyAscii As Integer)
If gradehistorico.Enabled = False Then
    If KeyAscii = 13 Then
        KeyAscii = 0
        Command1_Click (2)
    End If
Else
    If gradehistorico.Col = 0 Then
        KeyAscii = 0
    End If
End If
End Sub

Private Sub idcliente_Change()
On Error GoTo fdkjdjk

historico.Refresh

If dtcli1.Recordset.AbsolutePosition > 0 Then
If dtcli1.Recordset!Bloqueio = True Then
  bloquear.Caption = "Desbloquear"
  txtFields(14).BackColor = &HFF&
  txtFields(14).ForeColor = &HFFFF&
Else
  bloquear.Caption = "Bloquear"
  txtFields(14).BackColor = &HFFFFFF
  txtFields(14).ForeColor = &H0&
End If
End If
Exit Sub
fdkjdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub imprimir_Click()

End Sub



Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.BackColor = &HC0FFFF
            
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Combo1.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
            MaskEdBox1.Mask = ""
            MaskEdBox1.BackColor = &HFFFFFF
            If Not IsDate(MaskEdBox1) Then MaskEdBox1 = "01/01/01"
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.Mask = "99/99/99"
MaskEdBox2.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
            MaskEdBox5.SetFocus
            End If
End Sub

Private Sub MaskEdBox2_LostFocus()
    MaskEdBox2.Mask = ""
    MaskEdBox2.BackColor = &HFFFFFF
    If Not IsDate(MaskEdBox2) Then MaskEdBox2 = "01/01/01"
    
End Sub

Private Sub Option1_Click()
           
          With Data1.Recordset
               If .AbsolutePosition + 1 > 0 Then
                  .Edit
                  If Option1.Value = True Then
                     !TIPO = True
                     
                  Else
                     !TIPO = False
                  End If
                  .Update
               End If
          End With
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(1).SetFocus
            End If
            
End Sub

Private Sub Option1_KeyUp(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
                   Case vbKeyF2
                        Command1_Click (0)
                   Case vbKeyF3
                        Command1_Click (2)
                   Case vbKeyF4
                        Command1_Click (4)
                   Case vbKeyEscape
                         Command1_Click (1)
            End Select
End Sub


Private Sub Option2_KeyUp(KeyCode As Integer, Shift As Integer)
 Select Case KeyCode
                   Case vbKeyF2
                        Command1_Click (0)
                   Case vbKeyF3
                        Command1_Click (2)
                   Case vbKeyF4
                        Command1_Click (4)
                   Case vbKeyEscape
                         Command1_Click (1)
            End Select
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.Mask = "99/99/99"
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(Trim(MaskEdBox3))
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SSTab1.Tab = 4
    
    
   ' gradehistorico.SetFocus
End If
End Sub

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.Mask = ""
If Not IsDate(MaskEdBox3) Then
    MaskEdBox3 = "01/01/1901"
End If
End Sub

Private Sub MaskEdBox4_GotFocus()
If Text1 = "F" Then
   MaskEdBox4.Mask = "999.999.999-99"
Else
  MaskEdBox4.Mask = "99.999.999/9999-99"
End If
End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtFields(16).SetFocus
End Sub

Private Sub MaskEdBox4_LostFocus()
MaskEdBox4.Mask = ""
If Text1 = "F" Then
    cDigito = ValidaCpf(Replace(Replace(Replace(Left(Trim(MaskEdBox4), Len(MaskEdBox4) - 2), ".", ""), "/", ""), "-", ""))
    If Len(Trim(cDigito)) = 1 Then cDigito = cDigito & "0"
    If cDigito <> Right(Trim(MaskEdBox4), 2) Then
       MsgBox "CPF Invalido !!!!", vbInformation
    End If
Else
    
End If
End Sub

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
            MaskEdBox6.SetFocus
            End If
End Sub

Private Sub MaskEdBox6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
            MaskEdBox4.SetFocus
            End If
End Sub

Private Sub opCNPJ_Click()
txtCPFCNPJ.Mask = "99.999.999/9999-99"
End Sub

Private Sub opCNPJ_GotFocus()
txtCPFCNPJ.SetFocus
txtCPFCNPJ.SelLength = Len(Trim(txtCPFCNPJ))
txtCPFCNPJ.SelStart = 0
End Sub

Private Sub opCPF_GotFocus()
txtCPFCNPJ.Mask = "999.999.999-99"
txtCPFCNPJ.SetFocus
txtCPFCNPJ.SelLength = Len(Trim(txtCPFCNPJ))
txtCPFCNPJ.SelStart = 0

End Sub

Private Sub Text1_GotFocus()
Text1.BackColor = &HC0FFFF
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtFields(0).SetFocus
    End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
                   Case vbKeyF2
                        Command1_Click (0)
                   Case vbKeyF3
                        Command1_Click (2)
                   Case vbKeyF4
                        Command1_Click (4)
                   Case vbKeyEscape
                         Command1_Click (1)
            End Select

End Sub

Private Sub Text1_LostFocus()
Text1.BackColor = &HFFFFFF
End Sub

Private Sub Text2_GotFocus()
If dtcli1.Recordset.RecordCount > 0 Then
   dtcli1.Recordset.MoveFirst
End If
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode >= 32 Then
               With dtcli1.Recordset
                  dtcli1.RecordSource = "select * from clientes where nome like '" & Text2 & "%' and loja = " & Form1.lojaAtual.Recordset!Codigo & " order by nome "
                  dtcli1.Refresh
               End With
            End If
If KeyCode = vbKeyDown Then
    DBGRID1.SetFocus
End If
End Sub

Private Sub txtCodCliente_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 And IsNumeric(txtCodCliente) Then
    With dtcli1.Recordset
         dtcli1.RecordSource = "select * from clientes where codigo =" & txtCodCliente & " and loja = " & Form1.lojaAtual.Recordset!Codigo
         dtcli1.Refresh
    End With
End If

End Sub

Private Sub txtCPFCNPJ_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 And Len(Trim(txtCPFCNPJ)) > 0 Then
    With dtcli1.Recordset
         
         dtcli1.RecordSource = "select * from clientes where cpf ='" & txtCPFCNPJ & "' and loja = " & Form1.lojaAtual.Recordset!Codigo
         dtcli1.Refresh
    End With
End If

End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sksjsdk


If Index = 0 Then
   If dtcli1.Recordset.AbsolutePosition > 0 Then
        status.RecordSource = "select * from status where codigo =" & Val(dtcli1.Recordset!idunico)
        status.Refresh
        historico.Refresh
        gradehistorico.Enabled = False
   End If
End If


 Exit Sub
sksjsdk:
MsgBox Err.Description
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
        txtFields(Index).BackColor = &HC0FFFF
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If Index = 15 Then
               If KeyAscii >= 32 Then
                  If UCase(Trim(Text1)) = "F" Then
                     'If Len(Trim(txtFields(15))) = 9 Then
                        'cDigito = ValidaCpf(txtFields(15))
                        'txtFields(15) = txtFields(15) '& "-" & cDigito
                        'KeyAscii = 0
                        'txtFields(16).SetFocus
'                        Exit Sub
                     'End If
                  Else

                     If Len(Trim(txtFields(15))) = 12 Then
                        
                        'cDigito = CalcCGC(txtFields(15) & "00")
                        'txtFields(15) = txtFields(15) & "-" & cDigito
                        'KeyAscii = 0
                        'Exit Sub
                     End If
                  End If
                  
                  Exit Sub
               End If
            End If
            If KeyAscii >= 32 Then
               KeyAscii = Asc(UCase(Chr(KeyAscii)))
               Exit Sub
            End If
            If KeyAscii = 13 Then
            Select Case Index
                   Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9
                        txtFields(Index + 1).SetFocus
                   Case 10
                        MaskEdBox1.SetFocus
                   Case 11
                        txtFields(31).SetFocus
                   Case 12
                        MaskEdBox2.SetFocus
                   Case 14
                        MaskEdBox4.SetFocus
                   Case 15, 17, 18, 19, 20, 21
                        If Index = 15 Then
                           If UCase(Trim(Text1)) = "F" Then
                              If Len(Trim(txtFields(15))) < 9 Then
                                 MsgBox "CPF inconsistente !!!!!!!", vbInformation
                              ElseIf Len(Trim(txtFields(15))) = 9 Then
                                     'cDigito = ValidaCpf(txtFields(15))
                                     txtFields(15) = txtFields(15) '& "-" & cDigito
                              End If
                           Else
                               If Len(Trim(txtFields(15))) = 12 Then
                                  'cDigito = CalcCGC(txtFields(15) & "00")
                                  txtFields(15) = txtFields(15) '& "-" & cDigito
                               ElseIf Len(Trim(txtFields(15))) < 12 Then
                                      'MsgBox "CGC inconsistente !!!!!!!", vbInformation
                               End If
                           End If
                            If VerSejaExiste(txtFields(15), 1) > 0 Then
                              txtFields(15).SetFocus
                              Exit Sub
                            End If
                        End If
                        
                        txtFields(Index + 1).SetFocus
                   Case 16
                        If VerSejaExiste(txtFields(16), 2) = 0 Then
                            SSTab1.Tab = 1
                            Combo2.SetFocus
                        End If
                        
                   Case 22
                   Case 30
                        txtFields(11).SetFocus
                      
                   Case 23, 24, 25, 26, 27, 28, 29
                        txtFields(Index + 1).SetFocus
                   Case 31
                        SSTab1.Tab = 2
                        txtFields(32).SetFocus
                   Case 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42
                        txtFields(Index + 1).SetFocus
                        If Index = 37 Then
                           SSTab1.Tab = 3
                        End If
                        
                   Case 43
                        MaskEdBox3.SetFocus
                        

                        
                   Case 10
                        txtFields(55).SetFocus
                   Case 55
                        txtFields(54).SetFocus
                   Case 54
                        txtFields(13).SetFocus
                   Case 13
                        txtFields(11).SetFocus
                   Case 11
                        Command1(2).SetFocus
                   Case 17, 18, 19, 20, 21
                        txtFields(Index + 1).SetFocus
                   Case 22
                        txtFields(39).SetFocus
                   Case 39, 40, 41, 42
                        txtFields(Index + 1).SetFocus
                   Case 43
                        txtFields(10).SetFocus
                         
            End Select
            
            End If
         
End Sub
Function VerSejaExiste(cBusca As Variant, nTipo As Integer) As Integer
On Error GoTo dfkjdfkj
        VerSejaExiste = 0
        Exit Function
     If Len(Trim(cBusca)) > 0 Then
        If nTipo = 1 Then
           
           DTCLI2.RecordSource = "select codigo,nome from clientes where cpf='" & Trim(cBusca) & "' AND LOJA='" & Form1.lojaAtual.Recordset!Codigo & " AND CODIGO<>" & dtcli1.Recordset!Codigo
           DTCLI2.Refresh
           If DTCLI2.Recordset.RecordCount > 0 Then
              MsgBox "Cliente já cadastrado no codigo << " & DTCLI2.Recordset!Codigo & " >> com o nome de <<" & DTCLI2.Recordset!nome & " >>", vbInformation, "Consulta de CPF"
              VerSejaExiste = 1
           Else
              VerSejaExiste = 0
           End If
        Else
           DTCLI2.RecordSource = "select codigo,nome from clientes where RG='" & Trim(cBusca) & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " AND CODIGO<>" & dtcli1.Recordset!Codigo
           DTCLI2.Refresh
           If DTCLI2.Recordset.RecordCount > 0 Then
              MsgBox "Cliente já cadastrado no codigo << " & DTCLI2.Recordset!Codigo & ">> com o nome de <<" & DTCLI2.Recordset!nome & " >>", vbInformation, "Consulta de RG"
              VerSejaExiste = 1
           Else
              VerSejaExiste = 0
           End If
        End If
    End If
Exit Function
dfkjdfkj:
MsgBox Err.Description
Resume Next

End Function
Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
            Select Case KeyCode
                   Case vbKeyF2
                        Command1_Click (0)
                   Case vbKeyF3
                        Command1_Click (2)
                   Case vbKeyF4
                        Command1_Click (4)
                   Case vbKeyEscape
                         Command1_Click (1)
            End Select
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
txtFields(Index).BackColor = &HFFFFFF
If Index = 31 And Len(Trim(txtFields(31))) = 0 Then txtFields(31) = 0

 
End Sub

Private Sub txtRG_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 And Len(Trim(txtRG)) > 0 Then
    With dtcli1.Recordset
         
         dtcli1.RecordSource = "select * from clientes where rg ='" & txtRG & "' and loja = " & Form1.lojaAtual.Recordset!Codigo
         dtcli1.Refresh
    End With
End If

End Sub
