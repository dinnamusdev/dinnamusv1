VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form cadclientes 
   Caption         =   "Cadastro de Clientes"
   ClientHeight    =   8490
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11835
   Icon            =   "CadClientes.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   8490
   ScaleWidth      =   11835
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CheckBox chkExibirFoto 
      Caption         =   "Exibir Foto"
      Height          =   270
      Left            =   5775
      TabIndex        =   133
      Top             =   4020
      Value           =   1  'Checked
      Width           =   1470
   End
   Begin VB.Frame Frame6 
      Height          =   8480
      Left            =   10440
      TabIndex        =   111
      Top             =   0
      Width           =   1335
      Begin VB.CommandButton command1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Etiquetas"
         Height          =   765
         Index           =   6
         Left            =   120
         Picture         =   "CadClientes.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   126
         Top             =   5085
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Ficha"
         Height          =   765
         Index           =   5
         Left            =   120
         Picture         =   "CadClientes.frx":213C
         Style           =   1  'Graphical
         TabIndex        =   125
         Top             =   3900
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Relatório"
         Height          =   765
         Index           =   3
         Left            =   120
         Picture         =   "CadClientes.frx":2DD0
         Style           =   1  'Graphical
         TabIndex        =   116
         Top             =   6270
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Index           =   1
         Left            =   120
         Picture         =   "CadClientes.frx":3212
         Style           =   1  'Graphical
         TabIndex        =   114
         Top             =   7455
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Index           =   4
         Left            =   120
         Picture         =   "CadClientes.frx":3E14
         Style           =   1  'Graphical
         TabIndex        =   113
         Top             =   2730
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         BackColor       =   &H00000031&
         Caption         =   "&Gravar - F3"
         Height          =   765
         Index           =   2
         Left            =   120
         Picture         =   "CadClientes.frx":4A8A
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   1545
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
         Left            =   120
         Picture         =   "CadClientes.frx":54FE
         Style           =   1  'Graphical
         TabIndex        =   112
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Height          =   8310
         Left            =   30
         TabIndex        =   115
         Top             =   120
         Width           =   1260
      End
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
      Height          =   615
      Left            =   150
      TabIndex        =   108
      Top             =   3210
      Width           =   10080
      Begin MSMask.MaskEdBox txtBuscaCliente 
         Height          =   315
         Left            =   2145
         TabIndex        =   122
         Top             =   210
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cbCamposBusca 
         Height          =   315
         ItemData        =   "CadClientes.frx":60BD
         Left            =   120
         List            =   "CadClientes.frx":60D6
         TabIndex        =   121
         Text            =   "Nome"
         Top             =   195
         Width           =   1920
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8295
         Picture         =   "CadClientes.frx":6116
         Top             =   105
         Width           =   480
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID1 
      Bindings        =   "CadClientes.frx":7E10
      Height          =   3060
      Left            =   120
      TabIndex        =   94
      Top             =   90
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   5398
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      Left            =   285
      Top             =   2730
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
      Top             =   3990
      Width           =   10140
      _ExtentX        =   17886
      _ExtentY        =   8017
      _Version        =   393216
      Style           =   1
      Tabs            =   6
      Tab             =   1
      TabsPerRow      =   6
      TabHeight       =   520
      TabCaption(0)   =   "&Geral"
      TabPicture(0)   =   "CadClientes.frx":7E25
      Tab(0).ControlEnabled=   0   'False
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
      Tab(0).Control(18)=   "lblLabels(39)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "MaskEdBox4"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "MaskEdBox2"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtFields(0)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtFields(1)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtFields(2)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtFields(3)"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtFields(4)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtFields(5)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtFields(6)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtFields(7)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtFields(8)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "txtFields(9)"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "txtFields(12)"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtFields(14)"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Check1"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "txtFields(16)"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "MaskEdBox1"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Combo1"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "bloquear"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "txtFields(10)"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "frmCartao"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Frame1"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "txtFields(11)"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "Frame7"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "Frame8"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).ControlCount=   44
      TabCaption(1)   =   "&Complemento"
      TabPicture(1)   =   "CadClientes.frx":7E41
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label5"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "lblLabels(22)"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "lblLabels(23)"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lblLabels(24)"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "lblLabels(25)"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "lblLabels(26)"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "lblLabels(27)"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "lblLabels(28)"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "lblLabels(29)"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "lblLabels(30)"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "lblLabels(31)"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "lblLabels(42)"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "txtFields(23)"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "txtFields(24)"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "txtFields(25)"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "txtFields(26)"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "txtFields(27)"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "txtFields(28)"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).Control(18)=   "txtFields(29)"
      Tab(1).Control(18).Enabled=   0   'False
      Tab(1).Control(19)=   "txtFields(30)"
      Tab(1).Control(19).Enabled=   0   'False
      Tab(1).Control(20)=   "txtFields(31)"
      Tab(1).Control(20).Enabled=   0   'False
      Tab(1).Control(21)=   "Combo2"
      Tab(1).Control(21).Enabled=   0   'False
      Tab(1).Control(22)=   "txtFields(15)"
      Tab(1).Control(22).Enabled=   0   'False
      Tab(1).ControlCount=   23
      TabCaption(2)   =   "&Referências/Obs."
      TabPicture(2)   =   "CadClientes.frx":7E5D
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "&Fiador"
      TabPicture(3)   =   "CadClientes.frx":7E79
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame2"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "&Historico"
      TabPicture(4)   =   "CadClientes.frx":7E95
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "gradehistorico"
      Tab(4).Control(1)=   "historico"
      Tab(4).ControlCount=   2
      TabCaption(5)   =   "&Detalhes"
      TabPicture(5)   =   "CadClientes.frx":7EB1
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Command4"
      Tab(5).Control(1)=   "Command3"
      Tab(5).Control(2)=   "Command2"
      Tab(5).Control(3)=   "Frame5"
      Tab(5).Control(4)=   "DataGrid1"
      Tab(5).Control(5)=   "status"
      Tab(5).Control(6)=   "tabstatus"
      Tab(5).Control(7)=   "Line1"
      Tab(5).Control(8)=   "Label3"
      Tab(5).ControlCount=   9
      Begin VB.TextBox txtFields 
         DataField       =   "OBS"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   15
         Left            =   2670
         TabIndex        =   33
         Top             =   3825
         Width           =   4965
      End
      Begin VB.Frame Frame8 
         Caption         =   "Foto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2370
         Left            =   -68490
         TabIndex        =   129
         Top             =   960
         Width           =   3450
         Begin VB.CommandButton cmdLimpar 
            Caption         =   "Limpar"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   2595
            TabIndex        =   132
            Top             =   1770
            Width           =   780
         End
         Begin VB.CommandButton cmdLimparFoto 
            Caption         =   "Ampliar"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   2588
            TabIndex        =   131
            Top             =   1102
            Width           =   780
         End
         Begin VB.CommandButton cmdCapturarFoto 
            Caption         =   "Capturar"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   2580
            TabIndex        =   130
            Top             =   435
            Width           =   780
         End
         Begin VB.Image pbFoto 
            BorderStyle     =   1  'Fixed Single
            DataField       =   "Foto"
            Height          =   2040
            Left            =   105
            Stretch         =   -1  'True
            Top             =   240
            Width           =   2445
         End
      End
      Begin VB.Frame Frame7 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   -72390
         TabIndex        =   123
         Top             =   1335
         Width           =   3870
         Begin MSMask.MaskEdBox MaskEdBox5 
            DataField       =   "DATAAD"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   1695
            TabIndex        =   124
            Top             =   120
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   529
            _Version        =   393216
            BackColor       =   16777215
            Enabled         =   0   'False
            Format          =   "dd/mm/yyyy"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Data do Cadastro"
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
            Index           =   41
            Left            =   90
            TabIndex        =   128
            Top             =   195
            Width           =   1500
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "apelido"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   11
         Left            =   -69975
         TabIndex        =   6
         Top             =   960
         Width           =   1470
      End
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   -74760
         TabIndex        =   10
         Top             =   1335
         Width           =   2355
         Begin VB.TextBox Text1 
            BackColor       =   &H00FFFFFF&
            DataField       =   "TIPOCLI"
            DataSource      =   "dtcli1"
            Height          =   240
            Left            =   510
            MaxLength       =   1
            TabIndex        =   7
            Top             =   165
            Width           =   360
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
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
            Height          =   195
            Index           =   40
            Left            =   45
            TabIndex        =   127
            Top             =   165
            Width           =   390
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
            Left            =   1695
            TabIndex        =   93
            Top             =   180
            Width           =   570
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
            Left            =   915
            TabIndex        =   92
            Top             =   180
            Width           =   720
         End
      End
      Begin VB.Frame frmCartao 
         Caption         =   "Cartão Fidelidade"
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
         Height          =   855
         Left            =   -74760
         TabIndex        =   118
         Top             =   420
         Width           =   3690
         Begin VB.TextBox txtFields 
            BackColor       =   &H00FFFFFF&
            DataField       =   "cartaofidelidade"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   13
            Left            =   1890
            TabIndex        =   3
            Top             =   450
            Width           =   1575
         End
         Begin VB.OptionButton opClienteFidelidade 
            Caption         =   "Cliente Fidelidade"
            Enabled         =   0   'False
            Height          =   210
            Left            =   120
            TabIndex        =   2
            Top             =   585
            Width           =   2025
         End
         Begin VB.OptionButton opSolicitar 
            Caption         =   "Solicitação Cartão"
            Height          =   210
            Left            =   120
            TabIndex        =   1
            Top             =   300
            Width           =   1725
         End
         Begin VB.Label Label6 
            Caption         =   "Identificação Cartão"
            Height          =   300
            Left            =   1920
            TabIndex        =   119
            Top             =   225
            Width           =   1710
         End
      End
      Begin VB.CommandButton Command4 
         Caption         =   "A&tualizar Campos"
         Height          =   360
         Left            =   -66675
         TabIndex        =   57
         Top             =   3405
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Remover"
         Height          =   360
         Left            =   -74865
         TabIndex        =   54
         Top             =   3735
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Adicionar Status ao Cliente"
         Height          =   360
         Left            =   -68805
         TabIndex        =   56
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
         TabIndex        =   110
         Top             =   795
         Width           =   3780
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "CadClientes.frx":7ECD
            Height          =   2145
            Left            =   180
            TabIndex        =   55
            Top             =   315
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   3784
            _Version        =   393216
            AllowUpdate     =   -1  'True
            AllowArrows     =   -1  'True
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
         Bindings        =   "CadClientes.frx":7EE5
         Height          =   2895
         Left            =   -74865
         TabIndex        =   53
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
         Left            =   -70005
         TabIndex        =   17
         Top             =   3030
         Width           =   1515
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
         Left            =   -73005
         TabIndex        =   106
         Top             =   4035
         Width           =   1005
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
         TabIndex        =   98
         Top             =   540
         Width           =   9480
         Begin VB.TextBox txtFields 
            DataField       =   "FIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   38
            Left            =   240
            TabIndex        =   44
            Top             =   570
            Width           =   6000
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ENDERECOFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   39
            Left            =   210
            TabIndex        =   45
            Top             =   1095
            Width           =   8985
         End
         Begin VB.TextBox txtFields 
            DataField       =   "PAIFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   40
            Left            =   195
            TabIndex        =   46
            Top             =   1650
            Width           =   4635
         End
         Begin VB.TextBox txtFields 
            DataField       =   "MAEFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   41
            Left            =   4890
            TabIndex        =   47
            Top             =   1650
            Width           =   4470
         End
         Begin VB.TextBox txtFields 
            DataField       =   "RGFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   42
            Left            =   180
            TabIndex        =   48
            Top             =   2175
            Width           =   2460
         End
         Begin VB.TextBox txtFields 
            DataField       =   "CPFFIADOR"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   43
            Left            =   2700
            TabIndex        =   49
            Top             =   2175
            Width           =   2280
         End
         Begin MSMask.MaskEdBox MaskEdBox3 
            DataField       =   "NASCFIADOR"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   5040
            TabIndex        =   50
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
            TabIndex        =   105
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
            TabIndex        =   104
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
            TabIndex        =   103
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
            TabIndex        =   102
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
            TabIndex        =   101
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
            TabIndex        =   100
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
            TabIndex        =   99
            Top             =   1950
            Width           =   1815
         End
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
         Height          =   3855
         Left            =   -74775
         TabIndex        =   85
         Top             =   450
         Width           =   9480
         Begin VB.TextBox txtObs 
            DataField       =   "OBS"
            DataSource      =   "dtcli1"
            Height          =   1710
            Left            =   180
            MaxLength       =   2000
            MultiLine       =   -1  'True
            TabIndex        =   43
            Top             =   2055
            Width           =   9180
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER3"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   37
            Left            =   5985
            TabIndex        =   42
            Top             =   1485
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER3"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   36
            Left            =   195
            TabIndex        =   41
            Top             =   1485
            Width           =   5760
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER2"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   35
            Left            =   6000
            TabIndex        =   40
            Top             =   960
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER2"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   34
            Left            =   210
            TabIndex        =   39
            Top             =   960
            Width           =   5775
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER1"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   33
            Left            =   5985
            TabIndex        =   38
            Top             =   480
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER1"
            DataSource      =   "dtcli1"
            Height          =   285
            Index           =   32
            Left            =   210
            TabIndex        =   37
            Top             =   465
            Width           =   5745
         End
         Begin VB.Label lblLabels 
            Caption         =   "OBS:"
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
            Index           =   43
            Left            =   195
            TabIndex        =   135
            Top             =   1815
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
            Index           =   16
            Left            =   6000
            TabIndex        =   91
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
            TabIndex        =   90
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
            TabIndex        =   89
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
            Left            =   210
            TabIndex        =   88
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
            TabIndex        =   87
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
            Left            =   225
            TabIndex        =   86
            Top             =   270
            Width           =   1815
         End
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00FFFFFF&
         DataField       =   "TIPORESIDENCIA"
         DataSource      =   "dtcli1"
         Height          =   315
         ItemData        =   "CadClientes.frx":7EFA
         Left            =   450
         List            =   "CadClientes.frx":7F0A
         TabIndex        =   24
         Text            =   "Combo2"
         Top             =   900
         Width           =   2595
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00FFFFFF&
         DataField       =   "ESTADOCIVIL"
         DataSource      =   "dtcli1"
         Height          =   315
         ItemData        =   "CadClientes.frx":7F34
         Left            =   -73035
         List            =   "CadClientes.frx":7F44
         TabIndex        =   19
         Top             =   3540
         Width           =   2445
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "NASC"
         DataSource      =   "dtcli1"
         Height          =   300
         Left            =   -74730
         TabIndex        =   18
         Top             =   3540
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
         Left            =   8160
         TabIndex        =   34
         Top             =   3945
         Width           =   1410
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TEMPOSERVICO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   30
         Left            =   465
         TabIndex        =   32
         Top             =   3825
         Width           =   1965
      End
      Begin VB.TextBox txtFields 
         DataField       =   "BAIRROTRABALHO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   29
         Left            =   5985
         TabIndex        =   31
         Top             =   3090
         Width           =   2070
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ENDERECOTRABALHO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   28
         Left            =   450
         TabIndex        =   30
         Top             =   3090
         Width           =   5460
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cargo"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   27
         Left            =   6000
         TabIndex        =   29
         Top             =   2370
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ONDETRABALHA"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   26
         Left            =   450
         TabIndex        =   28
         Top             =   2370
         Width           =   5475
      End
      Begin VB.TextBox txtFields 
         DataField       =   "mae"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   25
         Left            =   4920
         TabIndex        =   27
         Top             =   1650
         Width           =   4455
      End
      Begin VB.TextBox txtFields 
         DataField       =   "PAI"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   24
         Left            =   450
         TabIndex        =   26
         Top             =   1650
         Width           =   4455
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TEMPORESIDENCIA"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   23
         Left            =   3060
         TabIndex        =   25
         Top             =   900
         Width           =   1860
      End
      Begin VB.TextBox txtFields 
         DataField       =   "rg"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   16
         Left            =   -67230
         TabIndex        =   23
         Top             =   4125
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
         Height          =   465
         Left            =   -74775
         TabIndex        =   71
         Top             =   3975
         Width           =   1920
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
         Left            =   -71670
         Locked          =   -1  'True
         TabIndex        =   70
         Top             =   4125
         Width           =   2040
      End
      Begin VB.TextBox txtFields 
         DataField       =   "conjuge"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   12
         Left            =   -70605
         TabIndex        =   20
         Top             =   3540
         Width           =   3705
      End
      Begin VB.TextBox txtFields 
         DataField       =   "celular"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   9
         Left            =   -71610
         TabIndex        =   16
         Top             =   3045
         Width           =   1575
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone2"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   8
         Left            =   -73200
         TabIndex        =   15
         Top             =   3045
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone1"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   7
         Left            =   -74745
         TabIndex        =   14
         Top             =   3030
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cep"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   6
         Left            =   -70125
         TabIndex        =   13
         Top             =   2505
         Width           =   1635
      End
      Begin VB.TextBox txtFields 
         DataField       =   "uf"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   5
         Left            =   -70710
         TabIndex        =   12
         Top             =   2505
         Width           =   570
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cidade"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   4
         Left            =   -72645
         TabIndex        =   11
         Top             =   2505
         Width           =   1935
      End
      Begin VB.TextBox txtFields 
         DataField       =   "bairro"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   3
         Left            =   -74745
         TabIndex        =   9
         Top             =   2505
         Width           =   2070
      End
      Begin VB.TextBox txtFields 
         DataField       =   "endereco"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   2
         Left            =   -74745
         TabIndex        =   8
         Top             =   2010
         Width           =   6255
      End
      Begin VB.TextBox txtFields 
         DataField       =   "nome"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   1
         Left            =   -69960
         TabIndex        =   5
         Top             =   660
         Width           =   4830
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00FFFFFF&
         DataField       =   "CODIGO"
         DataSource      =   "dtcli1"
         Height          =   285
         Index           =   0
         Left            =   -71040
         TabIndex        =   4
         Top             =   645
         Width           =   1035
      End
      Begin MSDataGridLib.DataGrid gradehistorico 
         Bindings        =   "CadClientes.frx":7F6C
         Height          =   3975
         Left            =   -74610
         TabIndex        =   52
         Top             =   360
         Width           =   9360
         _ExtentX        =   16510
         _ExtentY        =   7011
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         Enabled         =   -1  'True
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
               ColumnWidth     =   3674,835
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   3899,906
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
         Top             =   435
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   $"CadClientes.frx":7F84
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   $"CadClientes.frx":7FBA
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
         Left            =   -66900
         TabIndex        =   21
         Top             =   3540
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
         Left            =   -69615
         TabIndex        =   22
         Top             =   4125
         Width           =   2430
         _ExtentX        =   4286
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Email:"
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
         Index           =   42
         Left            =   2700
         TabIndex        =   134
         Top             =   3540
         Width           =   525
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Apelido"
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
         Left            =   -70950
         TabIndex        =   120
         Top             =   1020
         Width           =   645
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
         Left            =   -66900
         TabIndex        =   117
         Top             =   3315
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
         TabIndex        =   109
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
         Left            =   -70050
         TabIndex        =   107
         Top             =   2820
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
         Left            =   8130
         TabIndex        =   84
         Top             =   3630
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
         Left            =   435
         TabIndex        =   83
         Top             =   3510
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
         Left            =   5985
         TabIndex        =   82
         Top             =   2775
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
         Left            =   450
         TabIndex        =   81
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
         Left            =   6000
         TabIndex        =   80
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
         Left            =   450
         TabIndex        =   79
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
         Left            =   4950
         TabIndex        =   78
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
         Left            =   450
         TabIndex        =   77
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
         Left            =   3060
         TabIndex        =   76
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
         Left            =   450
         TabIndex        =   75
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
         Left            =   -67185
         TabIndex        =   74
         Top             =   3915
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
         Left            =   -69630
         TabIndex        =   72
         Top             =   3900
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
         Left            =   -71670
         TabIndex        =   69
         Top             =   3900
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
         Left            =   -70620
         TabIndex        =   68
         Top             =   3315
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
         Left            =   -73005
         TabIndex        =   67
         Top             =   3315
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
         Left            =   -74715
         TabIndex        =   66
         Top             =   3315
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
         Left            =   -71640
         TabIndex        =   65
         Top             =   2820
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
         Left            =   -73170
         TabIndex        =   64
         Top             =   2790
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
         Left            =   -74685
         TabIndex        =   63
         Top             =   2790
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
         Left            =   -70140
         TabIndex        =   62
         Top             =   2280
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
         Left            =   -70710
         TabIndex        =   61
         Top             =   2295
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
         Left            =   -72660
         TabIndex        =   60
         Top             =   2295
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
         Left            =   -74700
         TabIndex        =   59
         Top             =   2295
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
         Left            =   -74730
         TabIndex        =   58
         Top             =   1815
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
         Left            =   -69945
         TabIndex        =   36
         Top             =   435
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
         Left            =   -71040
         TabIndex        =   35
         Top             =   420
         Width           =   660
      End
      Begin VB.Label Label5 
         BorderStyle     =   1  'Fixed Single
         Height          =   855
         Left            =   7815
         TabIndex        =   73
         Top             =   3510
         Width           =   2055
      End
   End
   Begin VB.TextBox CODCONSULTA 
      Height          =   285
      Left            =   2520
      Locked          =   -1  'True
      TabIndex        =   95
      Top             =   1965
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox novo 
      Height          =   285
      Left            =   3045
      Locked          =   -1  'True
      TabIndex        =   96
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      CancelError     =   -1  'True
      DefaultExt      =   "*.jpg;*.gif;*.gif"
      DialogTitle     =   "Localizar Foto"
      FileName        =   "*.jpg;*.gif;*.gif"
      Filter          =   "*.jpg;*.gif;*.gif"
   End
   Begin Crystal.CrystalReport FichaCadastral 
      Left            =   2880
      Top             =   1080
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "fichacadastral.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox idcliente 
      BackColor       =   &H00FFFFFF&
      DataField       =   "idunico"
      DataSource      =   "dtcli1"
      Height          =   285
      Left            =   7680
      TabIndex        =   97
      Top             =   1320
      Visible         =   0   'False
      Width           =   1035
   End
End
Attribute VB_Name = "cadclientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cPrimeiraCarga As String
Public dDaoDinnamuSCliente As New DAO_DinnamuS.Conexao
Dim clCamposBusca As New Collection
Private bCartaoFidelidade As Boolean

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
  
  If MsgBox("Confirma o Desbloqueio do Cliente " & txtFields(1) & " ?", vbInformation + vbYesNo, "Bloqueio") = vbNo Then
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







Function PodeInserirForo() As Boolean
On Error GoTo skdjskj


If dtcli1.Recordset.AbsolutePosition > 0 Then
    PodeInserirForo = True
Else
   MsgBox "Não existe um registro selecionado para realizar esta operação!!!", vbExclamation
End If

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub cmdCapturarFoto_Click()
On Error GoTo sdfkjskdj

If Not GerenciaFoto(1) Then
   MsgBox "Não foi possível capturar a foto", vbExclamation
End If
   

Exit Sub
sdfkjskdj:

   MsgBox Err.Description

End Sub
Function GerenciaFoto(nAcao As Integer) As Boolean
On Error GoTo skjdkjf
If Not PodeInserirForo Then
   GerenciaFoto = True
   Exit Function
End If
' 1 - Capturar  / 2 - Substituir

Dim cNomeArquivo As String
Dim cCaminhoAtual As String
cCaminhoAtual = CurDir
seleimpressora.filename = "*.jpg;*.gif;*.gif"
seleimpressora.ShowOpen
cNomeArquivo = UCase(seleimpressora.filename)

ChDir cCaminhoAtual

ChDrive cCaminhoAtual

If Len(Trim(Dir(cNomeArquivo))) = 0 Then
   MsgBox "Arquivo não localizado !!!", vbExclamation, "Capturar Foto"
Else
    If InStr(cNomeArquivo, ".JPG") = 0 And InStr(cNomeArquivo, ".BMP") = 0 And InStr(cNomeArquivo, ".GIF") = 0 Then
       MsgBox "O arquivo não possui uma extensão adequada para este função", vbExclamation, "Capturar Foto"
    Else
    
       Dim rstTmp As New ADODB.Recordset
       
       Set rstTmp = CarregarFotosCliente(dDaoDinnamuSCliente, dtcli1.Recordset!idunico)
       
       If nAcao = 1 Then
          If rstTmp.RecordCount = 0 Then
             rstTmp.AddNew
          End If
       Else
          If rstTmp.RecordCount = 0 Then
             MsgBox "Não existe um foto para ser substituida", vbExclamation, "Substituir Foto"
          End If
       End If
       rstTmp!codigocliente = dtcli1.Recordset!idunico
       FileToBlob rstTmp!foto, cNomeArquivo
       rstTmp.Update
       Set pbFoto.DataSource = rstTmp
    End If
End If
GerenciaFoto = True


Exit Function
skjdkjf:
If Err.Number <> 32755 Then
   MsgBox Err.Description
End If
End Function

Private Sub cmdLimpar_Click()
On Error GoTo skdjskj

If Not PodeInserirForo() Then Exit Sub

Dim rstTmp As New ADODB.Recordset

Set rstTmp = pbFoto.DataSource
If rstTmp.RecordCount > 0 Then
    If MsgBox("Deseja remover a foto do cliente?", vbInformation + vbYesNo, "Remover Foto") = vbYes Then
       If ExcluirFoto(rstTmp!Id) Then
          Set pbFoto.DataSource = CarregarFotosCliente(dDaoDinnamuSCliente, dtcli1.Recordset!idunico)
          MsgBox "Foto excluida com sucesso", vbInformation, "Exclusão de Foto"
       Else
         MsgBox "Não foi possível excluir a foto do cliente"
       End If
    End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Function ExcluirFoto(nIdFoto As Long) As Boolean
On Error GoTo sdkjsk

ExcluirFoto = dDaoDinnamuSCliente.ExecutaSQL("delete from clientes_foto where id=" & nIdFoto)

Exit Function
sdkjsk:
MsgBox Err.Description
End Function
Private Sub cmdLimparFoto_Click()
On Error GoTo sdkjsjk
If PodeInserirForo() Then
   Set frmFotoAmpliada.iFoto.DataSource = pbFoto.DataSource
   frmFotoAmpliada.Show 1
End If

Exit Sub

sdkjsjk:
MsgBox Err.Description

End Sub

Private Sub cmdSubstituirFoto_Click()
If Not GerenciaFoto(2) Then
   MsgBox "Não foi possível substituir a foto", vbExclamation
End If

End Sub

Private Sub Combo1_GotFocus()
Combo1.BackColor = &HC0FFFF
End Sub


Private Sub Combo1_LostFocus()
Combo1.BackColor = &HFFFFFF
End Sub

Private Sub Combo2_GotFocus()
            Combo2.BackColor = &HC0FFFF
End Sub

Function maiorCodigo() As String
         If data1.Recordset.RecordCount = 0 Then
            maiorCodigo = 0
         Else
            data1.Recordset.MoveFirst
            cCodigoMaior = data1.Recordset!Codigo
            While Not data1.Recordset.EOF
                  If Not IsNull(data1.Recordset!Codigo) Then
                    If data1.Recordset!Codigo > cCodigoMaior Then
                       cCodigoMaior = data1.Recordset!Codigo
                    End If
                  End If
                  data1.Recordset.MoveNext
            Wend
            maiorCodigo = cCodigoMaior
          End If
         
End Function

Private Sub Combo2_LostFocus()
Combo2.BackColor = &H80000005
End Sub

Private Sub Combo3_Change()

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
            If Not bCartaoFidelidade Then
              !Codigo = nCodcli
               txtFields(1).SetFocus
               txtFields(0).Enabled = True
               txtFields(0).BackColor = &HFFFFFF
               txtFields(13).Enabled = False
            Else
              !Codigo = 0
              txtFields(0).Enabled = False
              opSolicitar.Enabled = True
              opSolicitar.Value = True
              txtFields(0).BackColor = &HFF&
              frmCartao.Enabled = True
              txtFields(13).Enabled = True
              txtFields(13).SetFocus
              
            End If
            !dataad = Date
            !NASC = Date
            !NASCONJUGE = Date
            !descf1 = 0
            !descf2 = 0
            .Update
            sstab1.Tab = 0
            Set pbFoto.DataSource = CarregarFotosCliente(dDaoDinnamuSCliente, dtcli1.Recordset!idunico)
            
            status.RecordSource = "select * from status where codigo =" & Val(dtcli1.Recordset!idunico)
            status.Refresh
            
       Case 2
            With dtcli1.Recordset
                If .AbsolutePosition <= 0 Then
                    Exit Sub
                End If
                SendKeys "{right}"
                
                .Update
                
                ImprimirFicha
                
                .MoveLast
                status.RecordSource = "select * from status where codigo =NULL"
                status.Refresh
                dtcli1.RecordSource = "select * from clientes where codigo=null"
                dtcli1.Refresh
                Set pbFoto.Picture = Nothing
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
       Case 5
            If dtcli1.Recordset.AbsolutePosition > 0 Then
               ImprimirFicha
            End If
       Case 6
            frmEtiquetaCliente.Show 1

End Select
End With
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub



 Sub ImprimirFicha()
 On Error GoTo dskdjskj
 
If MsgBox("Confirma a impressão da Ficha de cadastro ?", vbYesNo, "Ficha Cadastral") = vbYes Then

   FichaCadastral.Reset
   
   FichaCadastral.WindowState = crptMaximized
   FichaCadastral.Destination = crptToWindow
   
   FichaCadastral.ReportFileName = "fichacad.rpt"
         
   LogarRelatorio FichaCadastral
   
   FichaCadastral.SelectionFormula = "{clientes.codigo}=" & Val(txtFields(0))
   
   FichaCadastral.Action = 1
   
End If

Exit Sub
dskdjskj:
MsgBox Err.Description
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
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
            If data1.Recordset.AbsolutePosition + 1 > 0 Then
          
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

Private Sub Command5_Click()

End Sub

Private Sub DataGrid2_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
On Error GoTo asdjaskdjask


If KeyAscii = 13 And DataGrid2.Col = 1 Then
    SendKeys "{UP}" + "{down}"
End If



Exit Sub
asdjaskdjask:
MsgBox Err.Description
End Sub

Private Sub DataGrid2_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjskj

If KeyCode > 40 Then
   SendKeys "{" & Chr(KeyCode) & "}"
   Text2.SetFocus
End If
If KeyCode = 8 Then
   Text2.SetFocus
   SendKeys "{backspace}"
End If

Exit Sub

skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo ddfkjdf
           
Text1.SetFocus
sstab1.Tab = 0
command1(0).SetFocus
tabstatus.Refresh

If Len(Trim(novo)) > 0 Then
   novo = ""
   txtFields(1).SetFocus
End If
If cPrimeiraCarga = "S" Then

    If Len(Trim(CODCONSULTA)) > 0 Then
       dtcli1.RecordSource = "SELECT * FROM CLIENTES WHERE CODIGO=" & Val(CODCONSULTA)
       dtcli1.Refresh
       status.RecordSource = "select * from status where codigo =" & Val(CODCONSULTA)
       status.Refresh
       
    End If
End If
cPrimeiraCarga = "N"

Exit Sub
ddfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
On Error GoTo sldsj
nRet = VerificaAcesso(Me.Name)
cPrimeiraCarga = "S"
If nRet = 0 Then
     MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
     Unload Me
     Exit Sub
End If


  With clCamposBusca
     .Add "Nome"
     .Add "Codigo"
     .Add "CPF"
     .Add "CPF"
     .Add "RG"
     .Add "CartaoFidelidade"
     .Add "Apelido"
   End With
     
  
  bCartaoFidelidade = IIf(IsNull(Form1.lojaAtual.Recordset!AtivarCartaoFidelidade), False, Form1.lojaAtual.Recordset!AtivarCartaoFidelidade)
  
  frmCartao.Enabled = bCartaoFidelidade
       
   If Not dDaoDinnamuSCliente.AbrirConexaoUniversal(True) Then
      MsgBox "Conexão não pode ser iniciada !!!", vbExclamation
   End If

   

Exit Sub
sldsj:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)

dDaoDinnamuSCliente.FechaConexaoUniversal , True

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
    If bCartaoFidelidade Then
       txtFields(0).Enabled = False
       If txtFields(0) <> "0" Then 'Cliente Fidelidade(Sincronizado)'
            
          opClienteFidelidade.Value = True
          opClienteFidelidade.Enabled = True
          opSolicitar.Enabled = False
          
          txtFields(0).BackColor = &HFFFFFF
           
       Else 'Solicitacao de Cartão fidelidade
          opSolicitar.Enabled = True
          opSolicitar.Value = True
          txtFields(0).BackColor = &HFF&
          opClienteFidelidade.Enabled = False
          txtFields(13).Enabled = True
          txtFields(0).BackColor = &HFF&
       End If
    Else
       txtFields(0).Enabled = True
    End If
    If chkExibirFoto.Value = 1 Then
        If Not Inicializar_UI_Foto(dtcli1.Recordset!idunico) Then
            MsgBox "Não foi possível carregar a Foto ", vbExclamation
        End If
    Else
       Set pbFoto.Picture = Nothing
    End If
Else
   Set pbFoto.Picture = Nothing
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


Private Sub MaskEdBox1_LostFocus()
            MaskEdBox1.Mask = ""
            MaskEdBox1.BackColor = &HFFFFFF
            If Not IsDate(MaskEdBox1) Then MaskEdBox1 = "01/01/01"
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.Mask = "99/99/99"
MaskEdBox2.BackColor = &HC0FFFF
End Sub


Private Sub MaskEdBox2_LostFocus()
    MaskEdBox2.Mask = ""
    MaskEdBox2.BackColor = &HFFFFFF
    If Not IsDate(MaskEdBox2) Then MaskEdBox2 = "01/01/01"
    
End Sub

Private Sub Option1_Click()
           
          With data1.Recordset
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

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.Mask = ""
If Not IsDate(MaskEdBox3) Then
    MaskEdBox3 = "01/01/1901"
End If
End Sub

Private Sub MaskEdBox4_GotFocus()
If UCase(Text1) = "F" Then
   MaskEdBox4.Mask = "999.999.999-99"
ElseIf UCase(Text1) = "J" Then
  MaskEdBox4.Mask = "99.999.999/9999-99"
End If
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

Private Sub Text1_GotFocus()
Text1.BackColor = &HC0FFFF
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

Private Sub txtBuscaCliente_GotFocus()
On Error GoTo dsjdkjs
    txtBuscaCliente.Mask = ""
    txtBuscaCliente = ""
    If cbCamposBusca = "CPF" Then
       txtBuscaCliente.Mask = "999.999.999-99"
    ElseIf cbCamposBusca = "CNPJ" Then
           txtBuscaCliente.Mask = "99.999.999/9999-99"
    Else
       txtBuscaCliente.Mask = ""
    End If
    
    Exit Sub
dsjdkjs:
    MsgBox Err.Description
End Sub

Private Sub txtBuscaCliente_KeyPress(KeyAscii As Integer)
On Error GoTo kdjjsdkj
If KeyAscii = 13 Then
   If cbCamposBusca.ListIndex = -1 Then cbCamposBusca.ListIndex = 0
   With dtcli1.Recordset
      If cbCamposBusca.ListIndex = 1 And Not IsNumeric(txtBuscaCliente) Then    'Codigo
         MsgBox "Informação digitada inválida . Digite um valor numérico", vbInformation, Me.Caption
         Exit Sub
      End If
      dtcli1.RecordSource = "select * from clientes where  " & clCamposBusca(cbCamposBusca.ListIndex + 1) & IIf(cbCamposBusca.ListIndex + 1 <> 2, " like '" & txtBuscaCliente & "%'", "=" & txtBuscaCliente) & " and loja = " & Form1.lojaAtual.Recordset!Codigo & " order by nome "
      dtcli1.Refresh
      If dtcli1.Recordset.RecordCount = 0 Then
         MsgBox "Não foi encontrado nenhum registro que satisfação critério de busca informado!", vbInformation, Me.Caption
      End If
   End With
End If

If KeyCode = vbKeyDown Then
    DBGRID1.SetFocus
End If

Exit Sub
kdjjsdkj:
MsgBox Err.Description

End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sksjsdk


If Index = 0 Then
   If dtcli1.Recordset.AbsolutePosition > 0 Then
        status.RecordSource = "select * from status where codigo =" & Val(dtcli1.Recordset!idunico)
        status.Refresh
        historico.RecordSource = "SELECT     OcorrenciasDosClientes.codocorrencia AS Codigo, TabelaDeOcorrenciaClientes.descricao AS Ocorrencia, " & _
        " OcorrenciasDosClientes.Data AS [Data da Ocorrencia], OcorrenciasDosClientes.idcliente, OcorrenciasDosClientes.Detalhes " & _
        " FROM  OcorrenciasDosClientes INNER JOIN TabelaDeOcorrenciaClientes ON OcorrenciasDosClientes.codocorrencia = TabelaDeOcorrenciaClientes.idunico where OcorrenciasDosClientes.idcliente = " & Val(dtcli1.Recordset!idunico) & " ORDER BY OcorrenciasDosClientes.Data"
        historico.Refresh
        'gradehistorico.Enabled = False
        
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
               KeyAscii = asc(UCase(Chr(KeyAscii)))
               Exit Sub
            End If
            If KeyAscii = 13 Then
               If Index = 16 Then
                  sstab1.Tab = 1
               ElseIf Index = 31 Then
                      sstab1.Tab = 2
               End If
            End If
         
End Sub
Function VerSejaExiste(cBusca As Variant, nTipo As Integer) As Integer
On Error GoTo dfkjdfkj
        VerSejaExiste = 0
        Exit Function
     If Len(Trim(cBusca)) > 0 Then
        If nTipo = 1 Then
           
           DTCLI2.RecordSource = "select codigo,nome from clientes where replace(replace(cpf,'.',''),'-','')='" & Replace(Replace(Trim(cBusca), ".", ""), "-", "") & "' AND LOJA='" & Form1.lojaAtual.Recordset!Codigo & " AND CODIGO<>" & dtcli1.Recordset!Codigo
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
Function Inicializar_UI_Foto(nCodigoCliente As Long) As Boolean
On Error GoTo skdjsjkd

If nCodigoCliente > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = CarregarFotosCliente(dDaoDinnamuSCliente, nCodigoCliente)
   If rstTmp.RecordCount > 0 Then
      Set pbFoto.DataSource = rstTmp
   Else
      Set pbFoto.Picture = Nothing
      pbFoto.Refresh
   End If
Else
   Set pbFoto.DataSource = Nothing
End If

Inicializar_UI_Foto = True

Exit Function
skdjsjkd:
MsgBox Err.Description
End Function

Private Sub txtObs_GotFocus()
        txtObs.BackColor = &HC0FFFF
End Sub

Private Sub txtObs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   sstab1.Tab = 3
End If

End Sub

Private Sub txtObs_LostFocus()
txtObs.BackColor = &HFFFFFF
End Sub
