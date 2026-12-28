VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "dblist32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form CadastroProdutos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Produtos"
   ClientHeight    =   9105
   ClientLeft      =   1920
   ClientTop       =   1950
   ClientWidth     =   11865
   Icon            =   "CadastroProdutos.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9105
   ScaleWidth      =   11865
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdVisualizarPadrao 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Visualizar padrão"
      BeginProperty Font 
         Name            =   "Small Fonts"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10605
      Style           =   1  'Graphical
      TabIndex        =   290
      Top             =   8535
      Width           =   1155
   End
   Begin VB.CommandButton cmdDefinirCadPadrao 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Definir cadastro padrão"
      BeginProperty Font 
         Name            =   "Small Fonts"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   289
      Top             =   8535
      Width           =   1485
   End
   Begin VB.CheckBox chkUsarValoresPadrao 
      BackColor       =   &H00C0FFFF&
      Caption         =   "USAR VALORES PADRÃO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9195
      TabIndex        =   288
      ToolTipText     =   "Apenas para produtos novos"
      Top             =   8190
      Width           =   2580
   End
   Begin VB.CommandButton cmdBasic 
      Caption         =   "Cad.Basico"
      Height          =   750
      Left            =   8160
      Picture         =   "CadastroProdutos.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   273
      Top             =   8265
      Width           =   930
   End
   Begin VB.Frame Frame8 
      Height          =   495
      Left            =   9675
      TabIndex        =   118
      Top             =   2190
      Width           =   2070
      Begin VB.CommandButton btNavegacao 
         Caption         =   "<<"
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   127
         ToolTipText     =   "Primeiro Registro"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   ">>"
         Height          =   285
         Index           =   3
         Left            =   1530
         TabIndex        =   126
         ToolTipText     =   "Último Registro"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   "<"
         Height          =   285
         Index           =   1
         Left            =   590
         TabIndex        =   125
         ToolTipText     =   "Registro Anterior"
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton btNavegacao 
         Caption         =   ">"
         Height          =   285
         Index           =   2
         Left            =   1060
         TabIndex        =   124
         ToolTipText     =   "Registro Próximo"
         Top             =   150
         Width           =   420
      End
   End
   Begin VB.CommandButton Command18 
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
      Height          =   450
      Left            =   5325
      Style           =   1  'Graphical
      TabIndex        =   47
      Top             =   8520
      Width           =   1335
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00C8E4EA&
      Caption         =   "Movimentação de Estoque- F11"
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
      Left            =   6675
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   8505
      Width           =   1360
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
      Picture         =   "CadastroProdutos.frx":23C7
      Style           =   1  'Graphical
      TabIndex        =   44
      Top             =   8220
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "Gra&var - F3"
      Height          =   765
      Left            =   1335
      Picture         =   "CadastroProdutos.frx":2F86
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   8220
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   2430
      Picture         =   "CadastroProdutos.frx":39FA
      Style           =   1  'Graphical
      TabIndex        =   46
      Top             =   8220
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   3525
      Picture         =   "CadastroProdutos.frx":4670
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   8235
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadastroProdutos.frx":5272
      Height          =   2115
      Left            =   90
      TabIndex        =   58
      Top             =   60
      Width           =   7065
      _ExtentX        =   12462
      _ExtentY        =   3731
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14810879
      HeadLines       =   1
      RowHeight       =   15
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
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Listagem Geral"
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "Codigo"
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
         Caption         =   "Descricao"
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
         DataField       =   "unidade"
         Caption         =   "Unid.Venda"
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
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4919,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   929,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtprod1 
      Height          =   390
      Left            =   1290
      Top             =   1785
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "select * from cadproduto where codigo=null order by codigo"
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
   Begin VB.Frame Frame4 
      Caption         =   "Procurar (F12)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2180
      Left            =   7185
      TabIndex        =   54
      Top             =   45
      Width           =   4545
      Begin VB.TextBox Text9 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1260
         TabIndex        =   120
         Top             =   945
         Width           =   3195
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1260
         TabIndex        =   117
         Top             =   240
         Width           =   3195
      End
      Begin VB.TextBox Text7 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1260
         TabIndex        =   123
         Top             =   1670
         Width           =   3195
      End
      Begin VB.TextBox Text6 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   3210
         TabIndex        =   122
         Top             =   1305
         Width           =   1275
      End
      Begin VB.TextBox Text5 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   1260
         TabIndex        =   119
         Top             =   595
         Width           =   3195
      End
      Begin VB.TextBox Nome 
         CausesValidation=   0   'False
         Height          =   345
         HideSelection   =   0   'False
         Left            =   1260
         TabIndex        =   121
         Top             =   1320
         Width           =   825
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Codigo Adic."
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
         Left            =   75
         TabIndex        =   140
         Top             =   990
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Descricao:"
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
         Left            =   75
         TabIndex        =   66
         Top             =   1710
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Referencia:"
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
         Left            =   2160
         TabIndex        =   62
         Top             =   1380
         Width           =   1440
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cod.Barra Int"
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
         Left            =   75
         TabIndex        =   61
         Top             =   645
         Width           =   1140
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Barra Forn"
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
         Left            =   75
         TabIndex        =   60
         Top             =   285
         Width           =   900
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
         Index           =   22
         Left            =   75
         TabIndex        =   59
         Top             =   1350
         Width           =   900
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5325
      Left            =   105
      TabIndex        =   0
      Top             =   2775
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   9393
      _Version        =   393216
      Tabs            =   6
      Tab             =   2
      TabsPerRow      =   6
      TabHeight       =   520
      Enabled         =   0   'False
      BackColor       =   14150640
      TabCaption(0)   =   "&Geral"
      TabPicture(0)   =   "CadastroProdutos.frx":5288
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "lblLabels(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblLabels(1)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblLabels(2)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblLabels(3)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblLabels(28)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "MaskEdBox1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Frame6"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Frame5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Frame3"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "TXTFIELDS(0)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "TXTFIELDS(1)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "TXTFIELDS(2)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Frame2"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "TXTFIELDS(4)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Frame16"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).ControlCount=   15
      TabCaption(1)   =   "Outras Info."
      TabPicture(1)   =   "CadastroProdutos.frx":52A4
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame28"
      Tab(1).Control(1)=   "Frame7"
      Tab(1).Control(2)=   "btLimpar"
      Tab(1).Control(3)=   "picimagem"
      Tab(1).Control(4)=   "cdlimagem"
      Tab(1).Control(5)=   "cbEscolherFoto"
      Tab(1).Control(6)=   "lblLabels(36)"
      Tab(1).ControlCount=   7
      TabCaption(2)   =   "&Fiscal"
      TabPicture(2)   =   "CadastroProdutos.frx":52C0
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "SSTab4"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "G&rade"
      TabPicture(3)   =   "CadastroProdutos.frx":52DC
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label11"
      Tab(3).Control(1)=   "Label14"
      Tab(3).Control(2)=   "txtChaveunica_GradeProduto"
      Tab(3).Control(3)=   "codigotabelapadrao"
      Tab(3).Control(4)=   "nometabelapadrao"
      Tab(3).Control(5)=   "Command6"
      Tab(3).Control(6)=   "Command8"
      Tab(3).Control(7)=   "Command9"
      Tab(3).Control(8)=   "Command12"
      Tab(3).Control(9)=   "Command13"
      Tab(3).Control(10)=   "tabeladegrades"
      Tab(3).Control(11)=   "gradedeprodutos"
      Tab(3).Control(12)=   "SSTab2"
      Tab(3).Control(13)=   "cmdMovEstoque"
      Tab(3).Control(14)=   "tabEstoque"
      Tab(3).ControlCount=   15
      TabCaption(4)   =   "&Preços"
      TabPicture(4)   =   "CadastroProdutos.frx":52F8
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Label13"
      Tab(4).Control(1)=   "Frame13"
      Tab(4).Control(2)=   "Command16"
      Tab(4).Control(3)=   "DataGrid3"
      Tab(4).Control(4)=   "Frame20"
      Tab(4).ControlCount=   5
      TabCaption(5)   =   "F&ornecedores"
      TabPicture(5)   =   "CadastroProdutos.frx":5314
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Command10"
      Tab(5).Control(1)=   "Command11"
      Tab(5).Control(2)=   "Command15"
      Tab(5).Control(3)=   "DataGrid2"
      Tab(5).Control(4)=   "Label17"
      Tab(5).Control(5)=   "Label12"
      Tab(5).ControlCount=   6
      Begin VB.Frame Frame28 
         Height          =   2175
         Left            =   -69015
         TabIndex        =   267
         Top             =   2610
         Width           =   5535
         Begin VB.TextBox TXTFIELDS 
            BackColor       =   &H00FFFFFF&
            CausesValidation=   0   'False
            DataField       =   "codif"
            DataSource      =   "dtprod1"
            Height          =   310
            Index           =   15
            Left            =   2790
            MaxLength       =   21
            TabIndex        =   109
            Top             =   1095
            Width           =   960
         End
         Begin VB.TextBox TXTFIELDS 
            BackColor       =   &H00FFFFFF&
            CausesValidation=   0   'False
            DataField       =   "cProdANP"
            DataSource      =   "dtprod1"
            Height          =   310
            Index           =   14
            Left            =   2775
            MaxLength       =   9
            TabIndex        =   108
            Top             =   585
            Width           =   960
         End
         Begin MSMask.MaskEdBox mskAliquota 
            DataField       =   "cide"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2805
            TabIndex        =   110
            Top             =   1605
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            _Version        =   393216
            Format          =   "#,##0.00;(#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "% Aliquota da CIDE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   55
            Left            =   90
            TabIndex        =   272
            Top             =   1605
            Width           =   2040
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "(*) Obrigatório"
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
            Index           =   53
            Left            =   4125
            TabIndex        =   271
            Top             =   1665
            Width           =   1200
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Codigo Auto/ Reg. CODIF"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   52
            Left            =   90
            TabIndex        =   270
            Top             =   1125
            Width           =   2655
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Combustivel"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   315
            Index           =   56
            Left            =   45
            TabIndex        =   269
            Top             =   120
            Width           =   5640
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Codigo Produto ANP(*)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   54
            Left            =   105
            TabIndex        =   268
            Top             =   600
            Width           =   2400
         End
      End
      Begin TabDlg.SSTab tabEstoque 
         Height          =   4710
         Left            =   -67245
         TabIndex        =   256
         Top             =   420
         Width           =   3840
         _ExtentX        =   6773
         _ExtentY        =   8308
         _Version        =   393216
         Style           =   1
         Tab             =   1
         TabHeight       =   520
         TabCaption(0)   =   "Estoque"
         TabPicture(0)   =   "CadastroProdutos.frx":5330
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame21"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Movimentação"
         TabPicture(1)   =   "CadastroProdutos.frx":534C
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Label3"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "Filial"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "dcFilial"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "dbgMovimentacao"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "dcTipoMovimentacao"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).ControlCount=   5
         TabCaption(2)   =   "Atacado por Cor"
         TabPicture(2)   =   "CadastroProdutos.frx":5368
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "chkDeskAtacadoCor"
         Tab(2).ControlCount=   1
         Begin VB.CheckBox chkDeskAtacadoCor 
            Caption         =   "Produto utiliza desconto atacado"
            DataField       =   "desc_atacado_cor"
            DataSource      =   "dtprod1"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   540
            Left            =   -74925
            TabIndex        =   287
            Top             =   630
            Width           =   3660
         End
         Begin MSDataListLib.DataCombo dcTipoMovimentacao 
            Height          =   315
            Left            =   1110
            TabIndex        =   262
            Top             =   450
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "descricao"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin VB.Frame Frame21 
            Caption         =   "Estoque nas Lojas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4230
            Left            =   -74940
            TabIndex        =   257
            Top             =   435
            Width           =   3705
            Begin VB.Frame Frame9 
               Caption         =   "Detalhamento da Localização do Estoque"
               Height          =   1290
               Left            =   30
               TabIndex        =   258
               Top             =   2805
               Width           =   3555
               Begin MSDataGridLib.DataGrid dbgEstoqueFilial 
                  Height          =   915
                  Left            =   135
                  TabIndex        =   259
                  Top             =   270
                  Width           =   3180
                  _ExtentX        =   5609
                  _ExtentY        =   1614
                  _Version        =   393216
                  BackColor       =   14810879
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
                     DataField       =   "NomeFilial"
                     Caption         =   "Local"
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
                     DataField       =   "Estoque"
                     Caption         =   "Estoque"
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
                        ColumnWidth     =   1544,882
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   989,858
                     EndProperty
                  EndProperty
               End
            End
            Begin MSDataGridLib.DataGrid dbgEstoqueLojas 
               Height          =   2505
               Left            =   60
               TabIndex        =   260
               Top             =   255
               Width           =   3525
               _ExtentX        =   6218
               _ExtentY        =   4419
               _Version        =   393216
               BackColor       =   14810879
               HeadLines       =   1
               RowHeight       =   19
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
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   "NomeLoja"
                  Caption         =   "Loja"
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
                  DataField       =   "Estoque"
                  Caption         =   "Estoque"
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
                     ColumnWidth     =   2264,882
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   794,835
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgMovimentacao 
            Height          =   3195
            Left            =   105
            TabIndex        =   261
            Top             =   1365
            Width           =   3525
            _ExtentX        =   6218
            _ExtentY        =   5636
            _Version        =   393216
            BackColor       =   14810879
            HeadLines       =   1
            RowHeight       =   17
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
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "nomemov"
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
               DataField       =   "tipomov"
               Caption         =   "Tipo"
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
               DataField       =   "quantidade"
               Caption         =   "Qt"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   1814,74
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   524,976
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   569,764
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1170,142
               EndProperty
            EndProperty
         End
         Begin MSDataListLib.DataCombo dcFilial 
            Height          =   315
            Left            =   1110
            TabIndex        =   291
            Top             =   795
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "nomefilial"
            BoundColumn     =   "codigofilial"
            Text            =   ""
         End
         Begin VB.Label Filial 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Filial"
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
            Left            =   150
            TabIndex        =   292
            Top             =   825
            Width           =   930
         End
         Begin VB.Label Label3 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Tipo Mov"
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
            Left            =   150
            TabIndex        =   263
            Top             =   480
            Width           =   945
         End
      End
      Begin TabDlg.SSTab SSTab4 
         Height          =   4650
         Left            =   105
         TabIndex        =   178
         Top             =   510
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   8202
         _Version        =   393216
         Tabs            =   4
         Tab             =   3
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "ICMS"
         TabPicture(0)   =   "CadastroProdutos.frx":5384
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "lblLabels(20)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblLabels(19)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblLabels(17)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblLabels(16)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblLabels(15)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "lblLabels(57)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "SSTab3"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "dcOrigemMercadoria"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "DBCombo4"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "dbcombo7"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Frame(0)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Text3"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Command4"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Command3"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "nbn"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Frame17"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Text14"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).ControlCount=   17
         TabCaption(1)   =   "IPI"
         TabPicture(1)   =   "CadastroProdutos.frx":53A0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame25"
         Tab(1).Control(1)=   "Frame26"
         Tab(1).ControlCount=   2
         TabCaption(2)   =   "PIS/COFINS"
         TabPicture(2)   =   "CadastroProdutos.frx":53BC
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame29"
         Tab(2).Control(1)=   "Frame30"
         Tab(2).ControlCount=   2
         TabCaption(3)   =   "CBS/IBS"
         TabPicture(3)   =   "CadastroProdutos.frx":53D8
         Tab(3).ControlEnabled=   -1  'True
         Tab(3).Control(0)=   "Frame32"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         Begin VB.Frame Frame32 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3030
            Left            =   300
            TabIndex        =   293
            Top             =   780
            Width           =   10710
            Begin MSDataListLib.DataCombo dcCbsCst 
               DataField       =   "ibs_cbs_cst"
               DataSource      =   "dtProd1"
               Height          =   360
               Left            =   195
               TabIndex        =   279
               Top             =   780
               Width           =   10275
               _ExtentX        =   18124
               _ExtentY        =   635
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "cst"
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSDataListLib.DataCombo dcCsbClass 
               DataField       =   "ibs_cbs_cclasstrib"
               DataSource      =   "dtProd1"
               Height          =   360
               Left            =   240
               TabIndex        =   280
               Top             =   2100
               Width           =   10230
               _ExtentX        =   18045
               _ExtentY        =   635
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "cclasstrib"
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Label Label40 
               Caption         =   "Classif Trib"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   255
               TabIndex        =   295
               Top             =   1830
               Width           =   1725
            End
            Begin VB.Label Label39 
               Caption         =   "Situação Trib."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   225
               TabIndex        =   294
               Top             =   465
               Width           =   1725
            End
         End
         Begin VB.TextBox Text14 
            DataField       =   "cest"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   -69525
            MaxLength       =   10
            TabIndex        =   189
            Top             =   735
            Width           =   1500
         End
         Begin VB.Frame Frame30 
            Caption         =   "COFINS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   870
            Left            =   -74880
            TabIndex        =   277
            Top             =   1590
            Width           =   11250
            Begin MSDataListLib.DataCombo dcConfins 
               DataField       =   "cofins_cst"
               DataSource      =   "dtProd1"
               Height          =   315
               Left            =   1995
               TabIndex        =   278
               Top             =   225
               Width           =   9090
               _ExtentX        =   16034
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "ID"
               Text            =   ""
            End
            Begin VB.Label Label36 
               Caption         =   "Situação Trib."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   180
               TabIndex        =   281
               Top             =   255
               Width           =   1725
            End
         End
         Begin VB.Frame Frame29 
            Caption         =   "PIS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   870
            Left            =   -74895
            TabIndex        =   274
            Top             =   570
            Width           =   11250
            Begin MSDataListLib.DataCombo dcPIS 
               DataField       =   "pis_cst"
               DataSource      =   "dtProd1"
               Height          =   315
               Left            =   1995
               TabIndex        =   275
               Top             =   240
               Width           =   9090
               _ExtentX        =   16034
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "ID"
               Text            =   ""
            End
            Begin VB.Label Label35 
               Caption         =   "Situação Trib."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   180
               TabIndex        =   276
               Top             =   255
               Width           =   1725
            End
         End
         Begin VB.Frame Frame17 
            Caption         =   "Faturamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   720
            Left            =   -74865
            TabIndex        =   218
            Top             =   1125
            Width           =   11280
            Begin MSDataListLib.DataCombo dcSTFaturamento 
               DataField       =   "Fiscal_STFaturamento"
               DataSource      =   "dtProd1"
               Height          =   315
               Left            =   4740
               TabIndex        =   192
               Top             =   255
               Width           =   6375
               _ExtentX        =   11245
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo dcRegimeTributario 
               DataField       =   "regimetributario"
               DataSource      =   "dtProd1"
               Height          =   315
               Left            =   1335
               TabIndex        =   191
               Top             =   270
               Width           =   2040
               _ExtentX        =   3598
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin VB.Label Label18 
               Caption         =   "Situação Trib."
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
               Left            =   3465
               TabIndex        =   220
               Top             =   300
               Width           =   1725
            End
            Begin VB.Label Label25 
               Caption         =   "Regime Trib."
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
               Left            =   135
               TabIndex        =   219
               Top             =   330
               Width           =   1725
            End
         End
         Begin VB.TextBox nbn 
            DataField       =   "Codigonbn"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   -73365
            TabIndex        =   188
            Top             =   780
            Width           =   1200
         End
         Begin VB.CommandButton Command3 
            Caption         =   "+"
            Height          =   300
            Left            =   -68385
            TabIndex        =   212
            Top             =   360
            Width           =   285
         End
         Begin VB.CommandButton Command4 
            Caption         =   "+"
            Height          =   300
            Left            =   -63930
            TabIndex        =   241
            Top             =   390
            Width           =   285
         End
         Begin VB.TextBox Text3 
            DataField       =   "Codaliquota"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   -73365
            TabIndex        =   185
            Top             =   405
            Width           =   315
         End
         Begin VB.Frame Frame 
            Caption         =   "Tributação do ICMS - ECF"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1440
            Index           =   0
            Left            =   -74850
            TabIndex        =   179
            Top             =   2205
            Visible         =   0   'False
            Width           =   3105
            Begin VB.TextBox Text2 
               DataField       =   "Tributaçãoicms"
               DataSource      =   "dtprod1"
               Height          =   360
               Left            =   240
               MaxLength       =   1
               TabIndex        =   180
               Top             =   750
               Width           =   345
            End
            Begin VB.Label Label5 
               Caption         =   "1 - Tributado"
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
               Left            =   795
               TabIndex        =   184
               Top             =   345
               Width           =   1350
            End
            Begin VB.Label Label6 
               Caption         =   "2 - Isento"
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
               Left            =   795
               TabIndex        =   183
               Top             =   630
               Width           =   1260
            End
            Begin VB.Label Label7 
               Caption         =   "4 - Substiruição Tributária"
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
               Left            =   795
               TabIndex        =   182
               Top             =   1155
               Width           =   2235
            End
            Begin VB.Label Label8 
               Caption         =   "3 - Não Incidencia"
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
               Left            =   780
               TabIndex        =   181
               Top             =   885
               Width           =   1650
            End
         End
         Begin MSDataListLib.DataCombo dbcombo7 
            Bindings        =   "CadastroProdutos.frx":53F4
            DataField       =   "Percentualdeicms"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   -69510
            TabIndex        =   186
            Top             =   360
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "icms"
            Text            =   ""
         End
         Begin MSDBCtls.DBCombo DBCombo4 
            Bindings        =   "CadastroProdutos.frx":540F
            DataField       =   "Classificaçãofiscal"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   -65595
            TabIndex        =   187
            Top             =   390
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "Codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcOrigemMercadoria 
            DataField       =   "Origemdoproduto"
            DataSource      =   "dtProd1"
            Height          =   315
            Left            =   -65625
            TabIndex        =   190
            Top             =   750
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            BoundColumn     =   "Codigo"
            Text            =   ""
         End
         Begin TabDlg.SSTab SSTab3 
            Height          =   2535
            Left            =   -74895
            TabIndex        =   221
            Top             =   1935
            Width           =   11250
            _ExtentX        =   19844
            _ExtentY        =   4471
            _Version        =   393216
            Tabs            =   2
            TabsPerRow      =   2
            TabHeight       =   520
            TabCaption(0)   =   "Tributação Normal"
            TabPicture(0)   =   "CadastroProdutos.frx":542C
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Frame18"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Frame23"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "Frame24"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).ControlCount=   3
            TabCaption(1)   =   "Simples Nacional"
            TabPicture(1)   =   "CadastroProdutos.frx":5448
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "tbSN"
            Tab(1).ControlCount=   1
            Begin VB.Frame Frame24 
               Caption         =   "ICMS Substituição Tributaria"
               Height          =   1920
               Left            =   4740
               TabIndex        =   230
               Top             =   510
               Width           =   6345
               Begin VB.TextBox txtICMSSTret 
                  DataField       =   "vICMSSTRet"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   5460
                  MaxLength       =   2
                  TabIndex        =   202
                  Top             =   1545
                  Width           =   765
               End
               Begin VB.TextBox txtValorBCICMSRetAnt 
                  DataField       =   "vBCSTRet"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   3045
                  MaxLength       =   2
                  TabIndex        =   201
                  Top             =   1515
                  Width           =   735
               End
               Begin VB.TextBox txtPercMargAdic_ST 
                  DataField       =   "perc_margem_valor_adic_st"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   3045
                  MaxLength       =   2
                  TabIndex        =   199
                  Top             =   1215
                  Width           =   735
               End
               Begin VB.TextBox txtPercAliq_ICMS_ST 
                  DataField       =   "aliquota_icms_st"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   3045
                  MaxLength       =   2
                  TabIndex        =   196
                  Top             =   240
                  Width           =   735
               End
               Begin VB.TextBox txtPercRedBC_ST 
                  DataField       =   "perc_reducao_bc_st"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   3045
                  MaxLength       =   2
                  TabIndex        =   198
                  Top             =   915
                  Width           =   735
               End
               Begin MSDataListLib.DataCombo cbModDetBS_ST 
                  DataField       =   "modalidade_determina_bc_st"
                  DataSource      =   "dtProd1"
                  Height          =   315
                  Left            =   3045
                  TabIndex        =   197
                  Top             =   585
                  Width           =   3045
                  _ExtentX        =   5371
                  _ExtentY        =   556
                  _Version        =   393216
                  Style           =   2
                  BoundColumn     =   "Codigo"
                  Text            =   ""
               End
               Begin MSDataListLib.DataCombo dcUF_ST 
                  DataField       =   "uf_icms_st"
                  DataSource      =   "dtProd1"
                  Height          =   315
                  Left            =   5460
                  TabIndex        =   200
                  Top             =   1200
                  Width           =   795
                  _ExtentX        =   1402
                  _ExtentY        =   556
                  _Version        =   393216
                  Style           =   2
                  BoundColumn     =   "Codigo"
                  Text            =   ""
               End
               Begin VB.Label Label32 
                  Caption         =   "ICMS ST Ret.Ante"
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
                  Left            =   3810
                  TabIndex        =   237
                  Top             =   1605
                  Width           =   2205
               End
               Begin VB.Label Label31 
                  Caption         =   "Valor BC ICMS ST Retido Antecip"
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
                  Left            =   90
                  TabIndex        =   236
                  Top             =   1575
                  Width           =   3090
               End
               Begin VB.Label Label30 
                  Caption         =   "%Margem  de Vlr Adic. Subst. Trib"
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
                  Left            =   105
                  TabIndex        =   235
                  Top             =   1275
                  Width           =   3000
               End
               Begin VB.Label Label29 
                  Caption         =   "UF ICM Subst.Trib"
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
                  Left            =   3810
                  TabIndex        =   234
                  Top             =   1275
                  Width           =   2220
               End
               Begin VB.Label Label28 
                  Caption         =   "%Aliquota ICMS Subst"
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
                  Left            =   135
                  TabIndex        =   233
                  Top             =   330
                  Width           =   2835
               End
               Begin VB.Label Label27 
                  Caption         =   "Mod. Det. Cálculo BC Subst. Trib"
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
                  Left            =   120
                  TabIndex        =   232
                  Top             =   630
                  Width           =   3150
               End
               Begin VB.Label Label26 
                  Caption         =   "%Red. Base Calc. Subst. Trib"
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
                  Left            =   105
                  TabIndex        =   231
                  Top             =   975
                  Width           =   2835
               End
            End
            Begin VB.Frame Frame23 
               Caption         =   "ICMS Normal"
               Height          =   1095
               Left            =   135
               TabIndex        =   227
               Top             =   495
               Width           =   4515
               Begin VB.TextBox txtPercRedBaseCalc 
                  DataField       =   "Fiscal_ReducaoBaseCalcICMS"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   2655
                  MaxLength       =   2
                  TabIndex        =   194
                  Top             =   630
                  Width           =   735
               End
               Begin MSDataListLib.DataCombo dcModalidadeCalcBC 
                  DataField       =   "modalidade_determina_bc"
                  DataSource      =   "dtProd1"
                  Height          =   315
                  Left            =   2655
                  TabIndex        =   193
                  Top             =   240
                  Width           =   1815
                  _ExtentX        =   3201
                  _ExtentY        =   556
                  _Version        =   393216
                  Style           =   2
                  BoundColumn     =   "Codigo"
                  Text            =   ""
               End
               Begin VB.Label Label19 
                  Caption         =   "%Red. Base Calc."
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
                  Left            =   105
                  TabIndex        =   229
                  Top             =   690
                  Width           =   1545
               End
               Begin VB.Label Label24 
                  Caption         =   "Mod. Det. Cálculo Base Calc"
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
                  Left            =   135
                  TabIndex        =   228
                  Top             =   345
                  Width           =   2700
               End
            End
            Begin VB.Frame Frame18 
               Caption         =   "Lei Fiscal (Convênio)"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   780
               Left            =   135
               TabIndex        =   225
               Top             =   1635
               Width           =   4545
               Begin VB.CommandButton cmdConvenio 
                  Caption         =   "&Consultar Convênios"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   510
                  Left            =   3345
                  TabIndex        =   226
                  Top             =   195
                  Width           =   1140
               End
               Begin VB.TextBox txtConvenio 
                  DataField       =   "Fiscal_Convenio"
                  DataSource      =   "dtProd1"
                  Height          =   465
                  Left            =   120
                  MultiLine       =   -1  'True
                  TabIndex        =   195
                  Top             =   210
                  Width           =   3210
               End
            End
            Begin TabDlg.SSTab tbSN 
               Height          =   1755
               Left            =   -74700
               TabIndex        =   222
               Top             =   570
               Width           =   10770
               _ExtentX        =   18997
               _ExtentY        =   3096
               _Version        =   393216
               Tabs            =   1
               TabsPerRow      =   1
               TabHeight       =   520
               TabCaption(0)   =   "101"
               TabPicture(0)   =   "CadastroProdutos.frx":5464
               Tab(0).ControlEnabled=   -1  'True
               Tab(0).Control(0)=   "Label34"
               Tab(0).Control(0).Enabled=   0   'False
               Tab(0).Control(1)=   "Label33"
               Tab(0).Control(1).Enabled=   0   'False
               Tab(0).Control(2)=   "txtValorCred101"
               Tab(0).Control(2).Enabled=   0   'False
               Tab(0).Control(3)=   "txtAliquotaSN101"
               Tab(0).Control(3).Enabled=   0   'False
               Tab(0).ControlCount=   4
               Begin VB.TextBox txtAliquotaSN101 
                  DataField       =   "icms_sn_101_aliqaplic"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   4365
                  TabIndex        =   203
                  Top             =   570
                  Width           =   660
               End
               Begin VB.TextBox txtValorCred101 
                  DataField       =   "icms_sn_101_vlrcred"
                  DataSource      =   "dtprod1"
                  Height          =   315
                  Left            =   8535
                  TabIndex        =   204
                  Top             =   555
                  Width           =   945
               End
               Begin VB.Label Label33 
                  Caption         =   "Aliquota Aplicavel de Calc. de Credito ICMS"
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
                  Left            =   420
                  TabIndex        =   224
                  Top             =   600
                  Width           =   3915
               End
               Begin VB.Label Label34 
                  Caption         =   "Valor Crédito ICMS(Art 23 LC 123)"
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
                  Left            =   5220
                  TabIndex        =   223
                  Top             =   585
                  Width           =   3240
               End
            End
         End
         Begin VB.Frame Frame25 
            Caption         =   "Tipo de Tributação de IPI"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   750
            Left            =   -74880
            TabIndex        =   238
            Top             =   405
            Width           =   11250
            Begin VB.TextBox pipi 
               DataField       =   "Percentualipi"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   9945
               TabIndex        =   206
               Top             =   240
               Width           =   1125
            End
            Begin MSDataListLib.DataCombo dcSituacaoIPI 
               DataField       =   "SituacaoTributariaIPI"
               DataSource      =   "dtProd1"
               Height          =   315
               Left            =   1800
               TabIndex        =   205
               Top             =   240
               Width           =   6075
               _ExtentX        =   10716
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin VB.Label Label1 
               Caption         =   "Situação Trib."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   210
               TabIndex        =   240
               Top             =   255
               Width           =   1725
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Percentual de IPI:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   18
               Left            =   8025
               TabIndex        =   239
               Top             =   270
               Width           =   2715
            End
         End
         Begin VB.Frame Frame26 
            Caption         =   "Detalhes do IPI"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3045
            Left            =   -74895
            TabIndex        =   242
            Top             =   1245
            Width           =   11295
            Begin VB.TextBox Text1 
               DataField       =   "clEnq"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   2910
               MaxLength       =   5
               TabIndex        =   207
               Top             =   465
               Width           =   2745
            End
            Begin VB.TextBox Text10 
               DataField       =   "cEnq"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   7995
               MaxLength       =   3
               TabIndex        =   208
               Top             =   450
               Width           =   2790
            End
            Begin VB.TextBox Text11 
               DataField       =   "CNPJProd"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   2910
               TabIndex        =   211
               Top             =   2205
               Width           =   2775
            End
            Begin VB.TextBox Text12 
               DataField       =   "cSelo"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   2910
               MaxLength       =   60
               TabIndex        =   209
               Top             =   1305
               Width           =   2760
            End
            Begin VB.TextBox Text13 
               DataField       =   "qSelo"
               DataSource      =   "dtprod1"
               Height          =   300
               Left            =   8025
               TabIndex        =   210
               Top             =   1305
               Width           =   1185
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Classe de Enquadramento"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   46
               Left            =   105
               TabIndex        =   247
               Top             =   495
               Width           =   2760
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Cod. Enquadramento"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   47
               Left            =   5760
               TabIndex        =   246
               Top             =   480
               Width           =   2190
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "CNPJ Produtor"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   48
               Left            =   120
               TabIndex        =   245
               Top             =   2235
               Width           =   1545
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Cod. Selo Controle"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   49
               Left            =   105
               TabIndex        =   244
               Top             =   1365
               Width           =   1965
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Qtd Selo Controle"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   50
               Left            =   5790
               TabIndex        =   243
               Top             =   1350
               Width           =   1845
            End
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "CEST"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   57
            Left            =   -70335
            TabIndex        =   282
            Top             =   780
            Width           =   615
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Class.Fiscal:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   15
            Left            =   -66960
            TabIndex        =   217
            Top             =   405
            Width           =   1350
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Origem do Prod"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   16
            Left            =   -67320
            TabIndex        =   216
            Top             =   780
            Width           =   1680
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "N.C.M.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   17
            Left            =   -74820
            TabIndex        =   215
            Top             =   810
            Width           =   750
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cod.Aliquota:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   19
            Left            =   -74820
            TabIndex        =   214
            Top             =   405
            Width           =   1410
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "% de ICMS:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   20
            Left            =   -70770
            TabIndex        =   213
            Top             =   360
            Width           =   1200
         End
      End
      Begin VB.CommandButton cmdMovEstoque 
         Caption         =   "&Mov.Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -68670
         TabIndex        =   152
         Top             =   2655
         Width           =   1290
      End
      Begin VB.Frame Frame20 
         Caption         =   "Regras para venda no atacado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   -74670
         TabIndex        =   146
         Top             =   3195
         Width           =   7890
         Begin VB.TextBox txtQtUsarTabela 
            DataField       =   "qtparatabelasubstituta"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   5055
            TabIndex        =   149
            Top             =   480
            Width           =   750
         End
         Begin MSDataListLib.DataCombo dcTabelaSubstituta 
            DataField       =   "tabelasubstituta"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   1470
            TabIndex        =   148
            Top             =   480
            Width           =   1920
            _ExtentX        =   3387
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcTabelaUsamPrecoAtacado 
            DataField       =   "tabelabaseatacado"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   3405
            TabIndex        =   150
            Top             =   915
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin VB.Label Label37 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Tabela(s) que usarão preço de atac."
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
            Left            =   180
            TabIndex        =   283
            Top             =   945
            Width           =   3195
         End
         Begin VB.Label Label21 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Se Vender Acima"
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
            Left            =   3405
            TabIndex        =   151
            Top             =   480
            Width           =   1650
         End
         Begin VB.Label Label20 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Usar Tabela"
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
            Left            =   195
            TabIndex        =   147
            Top             =   480
            Width           =   1275
         End
      End
      Begin VB.Frame Frame16 
         Caption         =   "Ativado?"
         Height          =   600
         Left            =   -73800
         TabIndex        =   141
         Top             =   465
         Width           =   840
         Begin VB.CheckBox chkAtivar 
            CausesValidation=   0   'False
            DataField       =   "ativado"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   75
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   142
            Top             =   225
            Width           =   675
         End
      End
      Begin TabDlg.SSTab SSTab2 
         Height          =   1920
         Left            =   -74925
         TabIndex        =   136
         Top             =   3210
         Width           =   7605
         _ExtentX        =   13414
         _ExtentY        =   3387
         _Version        =   393216
         Style           =   1
         Tabs            =   6
         Tab             =   5
         TabsPerRow      =   6
         TabHeight       =   520
         TabCaption(0)   =   "Controle de Lote"
         TabPicture(0)   =   "CadastroProdutos.frx":5480
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame14"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Balança"
         TabPicture(1)   =   "CadastroProdutos.frx":549C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame10"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Codigo Loc. Adicionais"
         TabPicture(2)   =   "CadastroProdutos.frx":54B8
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame15"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Unidades de Venda"
         TabPicture(3)   =   "CadastroProdutos.frx":54D4
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "dbgOpcoesVenda"
         Tab(3).Control(1)=   "cmdIncluirUnidade"
         Tab(3).Control(2)=   "cmdEditarUnidade"
         Tab(3).Control(3)=   "cmdRemoverUnidade"
         Tab(3).Control(4)=   "Frame22"
         Tab(3).ControlCount=   5
         TabCaption(4)   =   "Aplicação"
         TabPicture(4)   =   "CadastroProdutos.frx":54F0
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "txtAplicacao"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Similares"
         TabPicture(5)   =   "CadastroProdutos.frx":550C
         Tab(5).ControlEnabled=   -1  'True
         Tab(5).Control(0)=   "Label2"
         Tab(5).Control(0).Enabled=   0   'False
         Tab(5).Control(1)=   "txtCodProdutoSimilar"
         Tab(5).Control(1).Enabled=   0   'False
         Tab(5).Control(2)=   "txtNomeProdutoSimilar"
         Tab(5).Control(2).Enabled=   0   'False
         Tab(5).Control(3)=   "dbgSimilar"
         Tab(5).Control(3).Enabled=   0   'False
         Tab(5).Control(4)=   "cmdRemoverSimilar"
         Tab(5).Control(4).Enabled=   0   'False
         Tab(5).Control(5)=   "cmdLocalizarSimilar"
         Tab(5).Control(5).Enabled=   0   'False
         Tab(5).ControlCount=   6
         Begin MSDataGridLib.DataGrid dbgOpcoesVenda 
            Height          =   1080
            Left            =   -74805
            TabIndex        =   167
            Top             =   405
            Width           =   7335
            _ExtentX        =   12938
            _ExtentY        =   1905
            _Version        =   393216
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
               DataField       =   "Unidade"
               Caption         =   "Unidade de Venda"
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
               DataField       =   "Quantidade"
               Caption         =   "Quantidade"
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
               DataField       =   "codigobarra"
               Caption         =   "Cod barra"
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
                  ColumnWidth     =   2415,118
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1769,953
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   2489,953
               EndProperty
            EndProperty
         End
         Begin VB.CommandButton cmdIncluirUnidade 
            Caption         =   "Incluir"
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
            Left            =   -74835
            TabIndex        =   286
            Top             =   1515
            Width           =   1740
         End
         Begin VB.CommandButton cmdEditarUnidade 
            Caption         =   "Editar"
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
            Left            =   -73095
            TabIndex        =   285
            Top             =   1515
            Width           =   1740
         End
         Begin VB.CommandButton cmdLocalizarSimilar 
            Caption         =   "Localizar"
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
            Left            =   6435
            TabIndex        =   254
            Top             =   450
            Width           =   990
         End
         Begin VB.CommandButton cmdRemoverSimilar 
            Caption         =   "Remover"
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
            TabIndex        =   253
            Top             =   1455
            Width           =   945
         End
         Begin MSDataGridLib.DataGrid dbgSimilar 
            Height          =   1485
            Left            =   75
            TabIndex        =   250
            Top             =   330
            Width           =   6270
            _ExtentX        =   11060
            _ExtentY        =   2619
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
               Size            =   9.75
               Charset         =   0
               Weight          =   700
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
               DataField       =   "Nome"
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
                  ColumnWidth     =   1065,26
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4394,835
               EndProperty
            EndProperty
         End
         Begin VB.TextBox txtAplicacao 
            DataField       =   "finalidade"
            DataSource      =   "dtprod1"
            Height          =   1350
            Left            =   -74925
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   248
            Top             =   420
            Width           =   7440
         End
         Begin VB.CommandButton cmdRemoverUnidade 
            Caption         =   "Remover"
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
            Left            =   -71325
            TabIndex        =   175
            Top             =   1515
            Width           =   1740
         End
         Begin VB.Frame Frame22 
            Caption         =   "Adicionar Unidade Venda"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1080
            Left            =   -71460
            TabIndex        =   168
            Top             =   405
            Visible         =   0   'False
            Width           =   3975
            Begin VB.CommandButton cmdIncluirOpcaoVEnda 
               Caption         =   "Incluir"
               Height          =   315
               Left            =   2880
               TabIndex        =   171
               Top             =   675
               Width           =   960
            End
            Begin VB.TextBox txtQt 
               Height          =   300
               Left            =   975
               TabIndex        =   170
               Top             =   660
               Width           =   1890
            End
            Begin VB.CommandButton cmdAddUnidade 
               Caption         =   "+"
               Height          =   285
               Left            =   3495
               TabIndex        =   172
               Top             =   270
               Width           =   330
            End
            Begin MSDataListLib.DataCombo dcUnidade 
               Height          =   315
               Left            =   975
               TabIndex        =   169
               Top             =   270
               Width           =   2490
               _ExtentX        =   4392
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin VB.Label Label23 
               Caption         =   "Quantidade"
               Height          =   240
               Left            =   75
               TabIndex        =   174
               Top             =   705
               Width           =   840
            End
            Begin VB.Label Label22 
               Caption         =   "Unidade"
               Height          =   240
               Left            =   60
               TabIndex        =   173
               Top             =   315
               Width           =   855
            End
         End
         Begin VB.Frame Frame15 
            Caption         =   "TABELA DE CÓDIGOS (Vinculada ao Item da Grade)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1440
            Left            =   -74940
            TabIndex        =   162
            Top             =   390
            Width           =   7410
            Begin VB.CommandButton cmdIncLote 
               Caption         =   "Inc.Serie"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   6450
               Style           =   1  'Graphical
               TabIndex        =   284
               Top             =   210
               Width           =   885
            End
            Begin VB.CommandButton cmdExcluirCodigoBusca 
               Caption         =   "Excluir"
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
               Left            =   5850
               Style           =   1  'Graphical
               TabIndex        =   165
               Top             =   1035
               Width           =   1350
            End
            Begin VB.CommandButton cmdIncluirCodigo 
               Caption         =   "Incluir"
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
               Left            =   5700
               Style           =   1  'Graphical
               TabIndex        =   164
               Top             =   240
               Width           =   735
            End
            Begin VB.CommandButton cmdEditarCodigo 
               Caption         =   "Editar"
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
               Left            =   5850
               Style           =   1  'Graphical
               TabIndex        =   163
               Top             =   630
               Width           =   1350
            End
            Begin MSDataGridLib.DataGrid dbgCodigoAdicionais 
               Height          =   1125
               Left            =   105
               TabIndex        =   166
               Top             =   255
               Width           =   5505
               _ExtentX        =   9710
               _ExtentY        =   1984
               _Version        =   393216
               AllowUpdate     =   0   'False
               BackColor       =   14810879
               HeadLines       =   1
               RowHeight       =   17
               FormatLocked    =   -1  'True
               AllowAddNew     =   -1  'True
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
                  DataField       =   "Descricao"
                  Caption         =   "Descrição do Codigo"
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
                  DataField       =   "Codigo"
                  Caption         =   "Codigo Busca"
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
                  MarqueeStyle    =   3
                  BeginProperty Column00 
                     ColumnWidth     =   3030,236
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   1785,26
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame10 
            Caption         =   "Informações para Balança"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1305
            Left            =   -74880
            TabIndex        =   155
            Top             =   450
            Width           =   5850
            Begin VB.TextBox txCodBalanca 
               Alignment       =   1  'Right Justify
               DataField       =   "REF"
               DataSource      =   "dtprod1"
               Height          =   330
               Left            =   3180
               MaxLength       =   6
               TabIndex        =   159
               Top             =   615
               Width           =   1215
            End
            Begin VB.CommandButton btGeraCodBalanca 
               Caption         =   "&Gerar Código"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   310
               Left            =   4380
               TabIndex        =   158
               Top             =   645
               Width           =   1335
            End
            Begin VB.TextBox Text8 
               Alignment       =   1  'Right Justify
               DataField       =   "NomeBalanca"
               DataSource      =   "dtprod1"
               Height          =   330
               Left            =   60
               MaxLength       =   20
               TabIndex        =   157
               Top             =   615
               Width           =   3015
            End
            Begin VB.CheckBox Check7 
               Caption         =   "Produto Usa Quantidade Na Etiqueta"
               DataField       =   "produtousaqtetiquetabalanca"
               DataSource      =   "dtprod1"
               Height          =   315
               Left            =   75
               TabIndex        =   156
               Top             =   960
               Width           =   3465
            End
            Begin VB.Label Label15 
               BackColor       =   &H00000000&
               Caption         =   " Código para Balanças"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C0FFFF&
               Height          =   255
               Left            =   3180
               TabIndex        =   161
               Top             =   360
               Width           =   2535
            End
            Begin VB.Label Label16 
               Alignment       =   2  'Center
               BackColor       =   &H00000000&
               Caption         =   "Nome para Balanças"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C0FFFF&
               Height          =   255
               Left            =   60
               TabIndex        =   160
               Top             =   360
               Width           =   3000
            End
         End
         Begin VB.Frame Frame14 
            Caption         =   "Controle de Estoque por Lote/Vencimento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1440
            Left            =   -74895
            TabIndex        =   153
            Top             =   390
            Width           =   7170
            Begin MSDataGridLib.DataGrid dbgDetalhesLote 
               Height          =   1110
               Left            =   105
               TabIndex        =   154
               Top             =   255
               Width           =   6840
               _ExtentX        =   12065
               _ExtentY        =   1958
               _Version        =   393216
               BackColor       =   14810879
               HeadLines       =   1
               RowHeight       =   17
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
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   5
               BeginProperty Column00 
                  DataField       =   "idLote"
                  Caption         =   "Lote"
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
                  DataField       =   "Fabricante"
                  Caption         =   "Fabricante"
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
                  DataField       =   "DataFabricacao"
                  Caption         =   "Fabricação"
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
                  DataField       =   "DataValidade"
                  Caption         =   "Validade"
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
                  DataField       =   "qtUnidadeProduto"
                  Caption         =   "Estoque"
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
                  MarqueeStyle    =   3
                  BeginProperty Column00 
                     ColumnWidth     =   975,118
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2129,953
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1335,118
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   1184,882
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   734,74
                  EndProperty
               EndProperty
            End
         End
         Begin VB.TextBox txtNomeProdutoSimilar 
            BackColor       =   &H00E0E0E0&
            Height          =   300
            Left            =   2325
            Locked          =   -1  'True
            TabIndex        =   252
            Top             =   330
            Width           =   3945
         End
         Begin VB.TextBox txtCodProdutoSimilar 
            BackColor       =   &H00E0E0E0&
            Height          =   285
            Left            =   1605
            Locked          =   -1  'True
            TabIndex        =   255
            Top             =   330
            Width           =   705
         End
         Begin VB.Label Label2 
            Caption         =   "Localizar Produto"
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
            Left            =   60
            TabIndex        =   251
            Top             =   375
            Width           =   1590
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid3 
         Bindings        =   "CadastroProdutos.frx":5528
         Height          =   2220
         Left            =   -74670
         TabIndex        =   74
         Top             =   945
         Width           =   7875
         _ExtentX        =   13891
         _ExtentY        =   3916
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "tamanho"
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
         BeginProperty Column01 
            DataField       =   "Cor"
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
            DataField       =   "Codbarraint"
            Caption         =   "Cod.Barra Int."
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
            DataField       =   "tabela"
            Caption         =   "Tabela"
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
               Format          =   "###,##0.00"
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
               ColumnWidth     =   1049,953
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   1560,189
            EndProperty
            BeginProperty Column03 
               Locked          =   -1  'True
               ColumnWidth     =   1920,189
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1154,835
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame7 
         Height          =   2175
         Left            =   -69000
         TabIndex        =   102
         Top             =   360
         Width           =   5535
         Begin VB.CheckBox Check5 
            CausesValidation=   0   'False
            DataField       =   "PermitirDesconto"
            DataSource      =   "dtprod1"
            Height          =   285
            Left            =   3360
            TabIndex        =   104
            Top             =   600
            Width           =   195
         End
         Begin MSMask.MaskEdBox MaskEdBox5 
            DataField       =   "DescPermitido"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2880
            TabIndex        =   105
            Top             =   1080
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox6 
            DataField       =   "DescPermitidoDe"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   1875
            TabIndex        =   106
            Top             =   1605
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox7 
            DataField       =   "DescPermitidoA"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   3765
            TabIndex        =   107
            Top             =   1605
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "% Desconto Permitido"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   13
            Left            =   120
            TabIndex        =   114
            Top             =   1080
            Width           =   2310
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Vigorando De:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   38
            Left            =   120
            TabIndex        =   113
            Top             =   1635
            Width           =   1515
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Utilizar Desconto Promocional"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   39
            Left            =   120
            TabIndex        =   112
            Top             =   600
            Width           =   3150
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "À"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   40
            Left            =   3360
            TabIndex        =   111
            Top             =   1635
            Width           =   165
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Promocional"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   315
            Index           =   35
            Left            =   45
            TabIndex        =   103
            Top             =   120
            Width           =   5640
         End
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         Height          =   285
         Index           =   4
         Left            =   -71400
         MaxLength       =   100
         TabIndex        =   3
         Top             =   795
         Width           =   5490
      End
      Begin VB.Frame Frame2 
         Height          =   800
         Left            =   -74880
         TabIndex        =   79
         Top             =   1110
         Width           =   11500
         Begin MSMask.MaskEdBox MaskEdBox4 
            DataField       =   "ultimopreco"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   7560
            TabIndex        =   8
            Top             =   420
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox2 
            DataField       =   "comissaoadicional"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   5400
            TabIndex        =   7
            Top             =   420
            Width           =   630
            _ExtentX        =   1111
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox3 
            DataField       =   "margemdelucro"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2595
            TabIndex        =   6
            Top             =   420
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox8 
            DataField       =   "Precodecompra"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   10320
            TabIndex        =   9
            Top             =   420
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "% Comissão Adicional"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   12
            Left            =   3285
            TabIndex        =   84
            Top             =   450
            Width           =   2085
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "% Margem de Lucro Ideal"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   14
            Left            =   45
            TabIndex        =   83
            Top             =   450
            Width           =   2430
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Preço de Custo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   21
            Left            =   6120
            TabIndex        =   82
            Top             =   450
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Preço de Compra"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   41
            Left            =   8520
            TabIndex        =   81
            Top             =   450
            Width           =   1665
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Política de Venda"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   34
            Left            =   45
            TabIndex        =   80
            Top             =   120
            Width           =   11400
         End
      End
      Begin VB.CommandButton btLimpar 
         Caption         =   "&Limpar"
         Height          =   390
         Left            =   -72960
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   4290
         Width           =   1785
      End
      Begin VB.PictureBox picimagem 
         DataField       =   "FOTO"
         DataSource      =   "dtprod1"
         Height          =   3495
         Left            =   -74880
         ScaleHeight     =   3435
         ScaleWidth      =   5475
         TabIndex        =   77
         Top             =   720
         Width           =   5535
      End
      Begin MSComDlg.CommonDialog cdlimagem 
         Left            =   -70200
         Top             =   4080
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.CommandButton Command10 
         Caption         =   "Selecionar"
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
         Left            =   -72570
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   3975
         Width           =   1560
      End
      Begin VB.CommandButton Command11 
         Caption         =   "Cadastra"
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
         Left            =   -69705
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   3975
         Width           =   1665
      End
      Begin VB.CommandButton Command15 
         Caption         =   "Remover"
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
         Left            =   -66735
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   3975
         Width           =   1560
      End
      Begin VB.CommandButton Command16 
         Caption         =   "&Remover Preço"
         Height          =   315
         Left            =   -68580
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   2385
         Width           =   1560
      End
      Begin MSDataGridLib.DataGrid gradedeprodutos 
         Bindings        =   "CadastroProdutos.frx":5542
         Height          =   1980
         Left            =   -74880
         TabIndex        =   34
         Top             =   465
         Width           =   7530
         _ExtentX        =   13282
         _ExtentY        =   3493
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   14810879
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
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "cor"
            Caption         =   "Cor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "#.##0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "tamanho"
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
         BeginProperty Column02 
            DataField       =   "codbarraint"
            Caption         =   "Cod.Barra Int"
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
            DataField       =   "codbarraforn"
            Caption         =   "Cod.Barra Forn."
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
            DataField       =   "precocompra"
            Caption         =   "Preço/Compra"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#####.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "precovenda"
            Caption         =   "Preço/Venda"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#####.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "estoqueinicial"
            Caption         =   "Estoque"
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
         BeginProperty Column07 
            DataField       =   "referencia"
            Caption         =   "Referência"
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
            MarqueeStyle    =   2
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   1530,142
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   870,236
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   1454,74
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1649,764
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column06 
               Locked          =   -1  'True
               Object.Visible         =   -1  'True
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   1409,953
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc tabeladegrades 
         Height          =   330
         Left            =   -69945
         Top             =   1395
         Width           =   2310
         _ExtentX        =   4075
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
         RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
         Caption         =   "grade do produto"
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
      Begin VB.CommandButton Command13 
         Caption         =   "&Confirma  (F5)"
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
         Left            =   -74850
         TabIndex        =   35
         Top             =   2670
         Width           =   1350
      End
      Begin VB.CommandButton Command12 
         Caption         =   "&Tam.  (F6)"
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
         Left            =   -73500
         TabIndex        =   36
         Top             =   2670
         Width           =   1020
      End
      Begin VB.CommandButton Command9 
         Caption         =   "Ap. Grade (F9)"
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
         Left            =   -70080
         TabIndex        =   39
         ToolTipText     =   "Apagar toda a grade não confirmada"
         Top             =   2670
         Width           =   1410
      End
      Begin VB.CommandButton Command8 
         Caption         =   "Ap.Item (F8)"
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
         Left            =   -71385
         TabIndex        =   38
         ToolTipText     =   "Apagar o item"
         Top             =   2685
         Width           =   1305
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Core&s  (F7)"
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
         Left            =   -72480
         TabIndex        =   37
         Top             =   2670
         Width           =   1095
      End
      Begin VB.CommandButton cbEscolherFoto 
         Caption         =   "&Escolher Foto"
         Height          =   390
         Left            =   -74880
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   4275
         Width           =   1785
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         DataField       =   "unidade"
         DataSource      =   "dtprod1"
         Height          =   285
         Index           =   2
         Left            =   -64680
         TabIndex        =   4
         Top             =   465
         Width           =   495
      End
      Begin VB.TextBox TXTFIELDS 
         CausesValidation=   0   'False
         Height          =   285
         Index           =   1
         Left            =   -71400
         MaxLength       =   100
         TabIndex        =   2
         Top             =   480
         Width           =   5490
      End
      Begin VB.TextBox TXTFIELDS 
         BackColor       =   &H00FFFFFF&
         CausesValidation=   0   'False
         DataField       =   "codigo"
         DataSource      =   "dtprod1"
         Height          =   310
         Index           =   0
         Left            =   -74820
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   750
         Width           =   960
      End
      Begin MSDataListLib.DataCombo nometabelapadrao 
         Bindings        =   "CadastroProdutos.frx":555F
         Height          =   330
         Left            =   -74145
         TabIndex        =   33
         Top             =   1410
         Visible         =   0   'False
         Width           =   2685
         _ExtentX        =   4736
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
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "CadastroProdutos.frx":5579
         Height          =   2760
         Left            =   -72825
         TabIndex        =   75
         Top             =   1080
         Width           =   7905
         _ExtentX        =   13944
         _ExtentY        =   4868
         _Version        =   393216
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   1
         BeginProperty Column00 
            DataField       =   "fornecedor"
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
               ColumnWidth     =   7244,788
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame3 
         Height          =   3315
         Left            =   -74880
         TabIndex        =   85
         Top             =   1935
         Width           =   2655
         Begin VB.CheckBox Check9 
            CausesValidation=   0   'False
            DataField       =   "bloquearnegativo"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2250
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   17
            Top             =   2835
            Width           =   240
         End
         Begin VB.CheckBox Check6 
            CausesValidation=   0   'False
            DataField       =   "Lote"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2235
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   16
            Top             =   2490
            Width           =   240
         End
         Begin VB.TextBox TXTFIELDS 
            Alignment       =   1  'Right Justify
            CausesValidation=   0   'False
            DataField       =   "Localizacao"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   11
            Left            =   1440
            TabIndex        =   15
            Top             =   2160
            Width           =   990
         End
         Begin VB.TextBox TXTFIELDS 
            Alignment       =   1  'Right Justify
            CausesValidation=   0   'False
            DataField       =   "Validade"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   9
            Left            =   1830
            TabIndex        =   13
            Top             =   1470
            Width           =   600
         End
         Begin VB.CheckBox Check4 
            CausesValidation=   0   'False
            DataField       =   "bloqueado"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2235
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   14
            Top             =   1830
            Width           =   240
         End
         Begin VB.CheckBox Check3 
            CausesValidation=   0   'False
            DataField       =   "francionado"
            DataSource      =   "dtprod1"
            Height          =   300
            Left            =   2220
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   12
            Top             =   1155
            Width           =   240
         End
         Begin VB.CheckBox Check1 
            CausesValidation=   0   'False
            DataField       =   "Grade"
            DataSource      =   "dtprod1"
            Height          =   285
            Left            =   2220
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   10
            Top             =   480
            Width           =   195
         End
         Begin VB.CheckBox Check2 
            CausesValidation=   0   'False
            DataField       =   "cor"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   2220
            MaskColor       =   &H00D8E1E7&
            TabIndex        =   11
            Top             =   765
            Width           =   270
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bloq Venda <= 0"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   51
            Left            =   75
            TabIndex        =   249
            Top             =   2865
            Width           =   1575
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Controlar Lote"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   43
            Left            =   60
            TabIndex        =   129
            Top             =   2520
            Width           =   1365
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Localização"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   44
            Left            =   75
            TabIndex        =   128
            Top             =   2205
            Width           =   1155
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Validade (Dias)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   37
            Left            =   75
            TabIndex        =   116
            Top             =   1470
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bloquear Produto:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   27
            Left            =   60
            TabIndex        =   90
            Top             =   1845
            Width           =   1740
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtd. Fracionada"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   7
            Left            =   60
            TabIndex        =   89
            Top             =   1125
            Width           =   1530
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Produto c/ Grade"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   5
            Left            =   90
            TabIndex        =   88
            Top             =   480
            Width           =   1620
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Utiliza Cor:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   6
            Left            =   75
            TabIndex        =   87
            Top             =   795
            Width           =   1050
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Opções do Produtos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   32
            Left            =   45
            TabIndex        =   86
            Top             =   120
            Width           =   2550
         End
      End
      Begin VB.Frame Frame5 
         Height          =   2865
         Left            =   -72150
         TabIndex        =   91
         Top             =   1950
         Width           =   2295
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "EstoqueIdeal"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   7
            Left            =   1080
            TabIndex        =   19
            Top             =   1418
            Width           =   840
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "minimo"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   3
            Left            =   1080
            TabIndex        =   18
            Top             =   600
            Width           =   840
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "maximo"
            DataSource      =   "dtprod1"
            Height          =   285
            Index           =   5
            Left            =   1080
            TabIndex        =   20
            Top             =   2258
            Width           =   840
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ideal"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   42
            Left            =   240
            TabIndex        =   95
            Top             =   1440
            Width           =   480
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Mínimo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   8
            Left            =   240
            TabIndex        =   94
            Top             =   600
            Width           =   705
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Máximo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   29
            Left            =   240
            TabIndex        =   93
            Top             =   2280
            Width           =   765
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Limites do Estoque"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   31
            Left            =   45
            TabIndex        =   92
            Top             =   120
            Width           =   2190
         End
      End
      Begin VB.Frame Frame6 
         Height          =   2865
         Left            =   -69810
         TabIndex        =   96
         Top             =   1965
         Width           =   6375
         Begin VB.CommandButton cmdAddLinha 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   2730
            TabIndex        =   176
            Top             =   1800
            Width           =   270
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "linha"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   13
            Left            =   240
            TabIndex        =   25
            Top             =   1815
            Width           =   450
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "grupo"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   8
            Left            =   240
            TabIndex        =   21
            Top             =   600
            Width           =   675
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "subgrupo"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   10
            Left            =   240
            TabIndex        =   23
            Top             =   1200
            Width           =   675
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "codgrade"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   12
            Left            =   240
            TabIndex        =   29
            Top             =   2415
            Width           =   675
         End
         Begin VB.CommandButton Command1 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   55
            Top             =   600
            Width           =   615
         End
         Begin VB.CommandButton Command2 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   57
            Top             =   2415
            Width           =   615
         End
         Begin VB.TextBox TXTFIELDS 
            CausesValidation=   0   'False
            DataField       =   "FABRICANTE"
            DataSource      =   "dtprod1"
            Height          =   315
            Index           =   6
            Left            =   3015
            TabIndex        =   27
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton Command17 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   310
            Left            =   5640
            TabIndex        =   56
            Top             =   1785
            Width           =   615
         End
         Begin MSDataListLib.DataCombo dbcombo1 
            Bindings        =   "CadastroProdutos.frx":558D
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   960
            TabIndex        =   22
            Top             =   615
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "Descricao"
            BoundColumn     =   "Codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dbcombo2 
            Bindings        =   "CadastroProdutos.frx":55A3
            DataField       =   "nomesub"
            DataSource      =   "dtprod1"
            Height          =   315
            Left            =   960
            TabIndex        =   24
            Top             =   1185
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "Descricao"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dbcombo3 
            Bindings        =   "CadastroProdutos.frx":55BC
            Height          =   315
            Left            =   930
            TabIndex        =   30
            Top             =   2415
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "Descricao"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Bindings        =   "CadastroProdutos.frx":55D2
            CausesValidation=   0   'False
            Height          =   315
            Left            =   3435
            TabIndex        =   28
            Top             =   1800
            Width           =   2160
            _ExtentX        =   3810
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "nome"
            BoundColumn     =   ""
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcLinha 
            Bindings        =   "CadastroProdutos.frx":55ED
            CausesValidation=   0   'False
            Height          =   315
            Left            =   705
            TabIndex        =   26
            Top             =   1815
            Width           =   2040
            _ExtentX        =   3598
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "nome"
            BoundColumn     =   ""
            Text            =   ""
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Linha"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   45
            Left            =   240
            TabIndex        =   177
            Top             =   1530
            Width           =   1425
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Grupo:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   4
            Left            =   240
            TabIndex        =   101
            Top             =   360
            Width           =   1470
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Sub Grupo:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   9
            Left            =   225
            TabIndex        =   100
            Top             =   915
            Width           =   1635
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Grade:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   10
            Left            =   240
            TabIndex        =   99
            Top             =   2145
            Width           =   1425
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Fabricante"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   30
            Left            =   3000
            TabIndex        =   98
            Top             =   1545
            Width           =   1425
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            Caption         =   "Detalhes do Produto"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Index           =   33
            Left            =   45
            TabIndex        =   97
            Top             =   120
            Width           =   6285
         End
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         CausesValidation=   0   'False
         DataField       =   "datacad"
         DataSource      =   "dtprod1"
         Height          =   285
         Left            =   -64680
         TabIndex        =   5
         Top             =   795
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd-mm-yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame13 
         Caption         =   "Opções"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3780
         Left            =   -66735
         TabIndex        =   131
         Top             =   855
         Width           =   3345
         Begin VB.Frame Frame27 
            Caption         =   "Casas Decimais do Preço"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   120
            TabIndex        =   265
            Top             =   2745
            Width           =   2835
            Begin VB.TextBox txtCasasDecimais 
               Alignment       =   2  'Center
               DataField       =   "preco_decimais"
               DataSource      =   "dtprod1"
               Height          =   315
               Left            =   990
               TabIndex        =   266
               Top             =   330
               Width           =   750
            End
         End
         Begin VB.Frame Frame19 
            Caption         =   "Produto com Preço Livre"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   690
            Left            =   120
            TabIndex        =   144
            Top             =   1890
            Width           =   2835
            Begin VB.CheckBox Check8 
               Caption         =   "Ativado"
               CausesValidation=   0   'False
               DataField       =   "precolivre"
               DataSource      =   "dtprod1"
               Height          =   315
               Left            =   225
               MaskColor       =   &H00D8E1E7&
               TabIndex        =   145
               Top             =   270
               Width           =   1260
            End
         End
         Begin VB.Frame Frame12 
            Caption         =   "Repetir Preço nos Itens"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   690
            Left            =   120
            TabIndex        =   134
            Top             =   1110
            Width           =   2835
            Begin VB.CheckBox ckRepetir 
               Caption         =   "Ativado"
               Height          =   255
               Left            =   255
               TabIndex        =   135
               Top             =   285
               Value           =   1  'Checked
               Width           =   945
            End
         End
         Begin VB.Frame Frame11 
            Caption         =   "Atualizar Tabela Dependentes "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   690
            Left            =   135
            TabIndex        =   132
            Top             =   300
            Width           =   2805
            Begin VB.CheckBox ckTabelaDependentes 
               Caption         =   "Ativado"
               Height          =   255
               Left            =   285
               TabIndex        =   133
               Top             =   285
               Value           =   1  'Checked
               Width           =   1095
            End
         End
      End
      Begin VB.TextBox codigotabelapadrao 
         Height          =   330
         Left            =   -66945
         TabIndex        =   70
         Top             =   1230
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.TextBox txtChaveunica_GradeProduto 
         DataField       =   "chaveunica"
         DataSource      =   "tabeladegrades"
         Height          =   285
         Left            =   -74265
         TabIndex        =   139
         Top             =   1305
         Visible         =   0   'False
         Width           =   780
      End
      Begin VB.Label Label17 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   570
         Left            =   -72840
         TabIndex        =   138
         Top             =   3855
         Width           =   7950
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Fornecedores do Produto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   -72825
         TabIndex        =   137
         Top             =   570
         Width           =   7920
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Preços Venda do Produto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   -74670
         TabIndex        =   130
         Top             =   435
         Width           =   7875
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   585
         Left            =   -74925
         TabIndex        =   115
         Top             =   2550
         Width           =   7575
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Foto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   315
         Index           =   36
         Left            =   -74880
         TabIndex        =   76
         Top             =   430
         Width           =   5545
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome Impresso"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   28
         Left            =   -72885
         TabIndex        =   72
         Top             =   810
         Width           =   1470
      End
      Begin VB.Label Label11 
         BackColor       =   &H00404040&
         Caption         =   "Tabela de Preço Padrão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   255
         Left            =   -74145
         TabIndex        =   69
         Top             =   1500
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   3
         Left            =   -65640
         TabIndex        =   53
         Top             =   480
         Width           =   795
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   2
         Left            =   -72885
         TabIndex        =   52
         Top             =   495
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dt.Cadastro"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -65880
         TabIndex        =   51
         Top             =   795
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   555
         Index           =   0
         Left            =   -74820
         TabIndex        =   50
         Top             =   450
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   510
      Left            =   120
      TabIndex        =   63
      Top             =   2180
      Width           =   9495
      Begin VB.Timer Timer1 
         Interval        =   500
         Left            =   45
         Top             =   225
      End
      Begin VB.CommandButton btListarDesativados 
         Caption         =   "Listar &Desativados"
         Height          =   285
         Left            =   7830
         TabIndex        =   143
         ToolTipText     =   "Primeiro Registro"
         Top             =   165
         Width           =   1605
      End
      Begin VB.Label Label9 
         BackColor       =   &H00E1FEFF&
         BorderStyle     =   1  'Fixed Single
         DataField       =   "nome"
         DataSource      =   "dtprod1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1260
         TabIndex        =   65
         Top             =   120
         Width           =   6540
      End
      Begin VB.Label Label10 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Produto:"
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
         Height          =   350
         Left            =   60
         TabIndex        =   64
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.TextBox retorno 
      Height          =   285
      Left            =   1560
      TabIndex        =   67
      Text            =   "Text8"
      Top             =   4680
      Width           =   570
   End
   Begin VB.TextBox CHAVEUNICA 
      CausesValidation=   0   'False
      DataField       =   "chaveunica"
      DataSource      =   "dtprod1"
      Height          =   285
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   68
      Top             =   4320
      Width           =   1065
   End
   Begin VB.TextBox idsub 
      CausesValidation=   0   'False
      DataField       =   "idsubgrupo"
      DataSource      =   "dtprod1"
      Height          =   315
      Left            =   5025
      TabIndex        =   73
      Top             =   1065
      Visible         =   0   'False
      Width           =   675
   End
   Begin VB.TextBox cadastrofeito 
      CausesValidation=   0   'False
      DataField       =   "feito"
      DataSource      =   "dtprod1"
      Height          =   285
      Left            =   840
      TabIndex        =   71
      Top             =   1035
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.CommandButton cmdNotificacao 
      Caption         =   "Notificação PDV"
      Height          =   750
      Left            =   8835
      Picture         =   "CadastroProdutos.frx":5608
      Style           =   1  'Graphical
      TabIndex        =   264
      Top             =   6825
      Width           =   930
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   4680
      Picture         =   "CadastroProdutos.frx":668A
      Top             =   8235
      Width           =   3765
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   870
      Left            =   90
      TabIndex        =   78
      Top             =   8160
      Width           =   11715
   End
End
Attribute VB_Name = "CadastroProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bJaCarregouCombo As Boolean
Private bJaExibiuPendencias As Boolean
Public rstPendencias As New ADODB.Recordset
Private bIgnorarRecargaGridGrade As Boolean
Private bIgnorarFormActive As Boolean
Public ddaoDinnamus As New DAO_DinnamuS.conexao
Private bCienteNomeDuplicado As Boolean
Private nomeProdutoAtual As String



Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyF2 Then
        cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
        cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
        If SSTab1.Tab = 3 Then
            If retorno <> "nao" Then
                cmdClose_Click
            Else
               retorno = ""
            End If
        Else
            cmdClose_Click
        End If
    ElseIf KeyCode = vbKeyF5 And SSTab1.Tab = 3 Then
        Command13_Click
    ElseIf KeyCode = vbKeyF6 And SSTab1.Tab = 3 Then
        If Command12.Enabled = True Then
            Command12_Click
        End If
    ElseIf KeyCode = vbKeyF7 And SSTab1.Tab = 3 Then
        If Command6.Enabled = True Then
            Command6_Click
        End If
    ElseIf KeyCode = vbKeyF8 And SSTab1.Tab = 3 Then
        Command8_Click
    ElseIf KeyCode = vbKeyF9 And SSTab1.Tab = 3 Then
        Command9_Click
    ElseIf KeyCode = vbKeyF10 Then
        Command18_Click
    ElseIf KeyCode = vbKeyF11 Then
        Command7_Click
    ElseIf KeyCode = vbKeyF12 Then
        Text4.SelLength = Len(Text4.Text)
        Text4.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
 
Private Sub Botao_Click(Index As Integer)
Select Case Index
  Case 0
  With data1.Recordset
    If .RecordCount = 0 Then
              nRegnovo = 1
              .AddNew
              !codigo = nRegnovo
              !DATACAD = Date
              .Update
              .MoveLast
              MaskEdBox1.SetFocus
           Else
             .MoveLast
             nCodigo = !codigo + 1
             .AddNew
             !codigo = nCodigo
             !DATACAD = Date
             .Update
             .MoveLast
             MaskEdBox1.SetFocus
            End If
    End With
    Case 1
       With data1.Recordset
         If .AbsolutePosition + 1 > 0 And .RecordCount > 0 Then
             data1.UpdateRecord
             
         End If
       
        End With
    Case 2
        Unload Me
    Case 3
    nRet = MsgBox("Confirma a exclusão do produto?", vbYesNo, "Exclusão")
        If nRet = 6 Then
           With data1.Recordset
                
                If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    .Delete
                    .MoveNext
                 Else
                   If .RecordCount = 0 Then
                       MsgBox "Não existem mais registro para exclusão", vbCritical, "Exclusão"
                   End If
                 End If
           End With
        End If
End Select
End Sub

Private Sub botao_KeyPress(Index As Integer, KeyAscii As Integer)
MsgBox KeyAscii
End Sub

Private Sub btLimpar_Click()
On Error GoTo Cancela_carga
    If Len(dtprod1.Recordset!foto) > 0 Then
        dtprod1.Recordset!foto = ""
        picimagem.Picture = LoadPicture("")
        cdlimagem.Filename = ""
    End If
Exit Sub
Cancela_carga:
    MsgBox Err.Description, vbExclamation
    Exit Sub
End Sub

Private Sub btListarDesativados_Click()
On Error GoTo skdjsk

dtprod1.RecordSource = "select * from cadproduto where isnull(ativado,0)=0 and loja=" & Form1.lojaAtual.Recordset!codigo
dtprod1.Refresh


Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub btNavegacao_Click(Index As Integer)
On Error GoTo sdsjdksjk
If Index = 0 Or Index = 3 Then
   
   dtprod1.ConnectionString = "FILE NAME=cnxdinnamus.cnx"
   dtprod1.RecordSource = "select * from cadproduto where 1>2"
    dtprod1.Refresh
   Set dtprod1.Recordset = PosicionaNoRegistro(Index, dtprod1.Recordset, Form1.lojaAtual.Recordset!codigo)
     
Else
   If dtprod1.Recordset.AbsolutePosition > 0 Then
 
      Set dtprod1.Recordset = PosicionaNoRegistro(Index, dtprod1.Recordset, Form1.lojaAtual.Recordset!codigo, dtprod1.Recordset!CHAVEUNICA)
    
   End If
End If

Exit Sub
sdsjdksjk:
MsgBox Err.Description

End Sub

Private Sub cbEscolherFoto_Click()
    On Error GoTo Cancela_carga
    
    If Len(dtprod1.Recordset!foto) > 0 Then
        btLimpar_Click
    End If
    
        Dim cCaminhoAtual As String
        cCaminhoAtual = CurDir
        cdlimagem.ShowOpen
        
        ChDir cCaminhoAtual
        ChDrive cCaminhoAtual
        On Error GoTo erro_na_carga
            picimagem = LoadPicture(cdlimagem.Filename)
            
            
            
        On Error GoTo 0
        On Error GoTo 0
        Exit Sub

Cancela_carga:
    If Err.Number <> cdlCancel Then
        MsgBox Err.Description, vbExclamation
    Else
        Exit Sub
    End If

erro_na_carga:
    MsgBox Err.Description, vbExclamation
    Exit Sub
End Sub

Private Sub cbModDetBS_ST_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub cbModDetBS_ST_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cbModDetBS_ST_LostFocus()
If Not IsNumeric(cbModDetBS_ST.BoundText) Then
    cbModDetBS_ST.BoundText = "0"
End If
End Sub

Private Sub CHAVEUNICA_Change()
On Error GoTo errotetste
            If Index = 0 Then
                Dim vChaveItensGrade As Currency
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & " order by cor,tamanho"
                tabeladegrades.Refresh
               
                bCienteNomeDuplicado = False
                
                If dtprod1.Recordset.AbsolutePosition > 0 Then
                    SSTab1.Enabled = True
                    If dtprod1.Recordset!Feito = 1 Then
                       Check1.Enabled = False
                       Check2.Enabled = False
                       Check6.Enabled = False
                       'Check7.Enabled = False
                       If Check1.Value = 1 And Len(Trim(txtFields(12))) = 0 Then
                          If tabeladegrades.Recordset.RecordCount > 1 Then
                             txtFields(12).Locked = True
                             dbcombo3.Locked = True
                          Else
                             txtFields(12).Locked = False
                             dbcombo3.Locked = False
                          End If
                       Else
                          txtFields(12).Locked = True
                          dbcombo3.Locked = True
                       End If
                       If Check1.Value = 1 Then
                          If tabeladegrades.Recordset.RecordCount > 1 Then
                             Command12.Enabled = False
                          Else
                             Command12.Enabled = True
                          End If
                       Else
                          Command12.Enabled = False
                       End If
                       If Check2.Value = 0 Then
                          Command6.Enabled = False
                       Else
                          Command6.Enabled = True
                       End If
                    Else
                       Check1.Enabled = True
                       Check2.Enabled = True
                       Check6.Enabled = True
                       ' Check7.Enabled = True
                       If Check1.Value = 1 Then
                          Command12.Enabled = True
                       Else
                          Command12.Enabled = False
                       End If
                       If Check2.Value = 1 Then
                          Command6.Enabled = True
                       Else
                          Command6.Enabled = False
                       End If
                       
                    End If
                End If
                If IsNumeric(CHAVEUNICA) Then
                   UI_Grid_Fornecedor CHAVEUNICA
                Else
                   Set DataGrid2.DataSource = Nothing
                End If
                
                If dtprod1.Recordset.AbsolutePosition > 0 Then
                    If Not dtprod1.Recordset.EOF Then
                        If Len(dtprod1.Recordset!foto) = 0 Then
                            cdlimagem.Filename = ""
                            Me.picimagem.Picture = LoadPicture("")
                        End If
                    End If
                    
                    txtFields(1) = IIf(IsNull(dtprod1.Recordset.Fields("nome").Value), "", dtprod1.Recordset.Fields("nome").Value)
                    txtFields(4) = IIf(IsNull(dtprod1.Recordset.Fields("nomeimpresso").Value), "", dtprod1.Recordset.Fields("nomeimpresso").Value)
                    nomeProdutoAtual = Trim(UCase(txtFields(1)))
                    
                End If
                
                If IsNumeric(txtFields(8)) Then
                   dbcombo1.BoundText = txtFields(8)
                   UI_DataCombo_SubGrupo txtFields(8), Form1.lojaAtual.Recordset!codigo
                   If IsNumeric(txtFields(10)) Then
                      Dim nIdChaveSub As Integer
                      nIdChaveSub = ObterChaveUnicaSubgrupo(txtFields(8), txtFields(10), Form1.lojaAtual.Recordset!codigo)
                      dbcombo2.BoundText = Trim(txtFields(10)) & "|" & Trim(Str(nIdChaveSub))
                   End If
                Else
                   dbcombo1.BoundText = ""
                   dbcombo2.BoundText = ""
                End If
                If IsNumeric(txtFields(6)) Then
                    DataCombo1.BoundText = txtFields(6)
                Else
                    DataCombo1.BoundText = ""
                End If
                
                
                If IsNumeric(txtFields(13)) Then
                    dcLinha.BoundText = txtFields(13)
                Else
                    dcLinha.BoundText = ""
                End If
                
                If IsNumeric(txtFields(12)) Then
                    dbcombo3.BoundText = txtFields(12)
                Else
                    dbcombo3.BoundText = ""
                End If
                If IsNumeric(CHAVEUNICA) Then UI_Grid_Precos CHAVEUNICA
                
                
                
                
                If IsNumeric(CHAVEUNICA) Then
                   If tabeladegrades.Recordset.AbsolutePosition > 0 Then
                      AtualizarGridMovimentacao CDbl(tabeladegrades.Recordset!CHAVEUNICA), CDbl(dcFilial.BoundText)
                   Else
                      Set dbgMovimentacao.DataSource = Nothing
                   End If
                End If
                
                If tabeladegrades.Recordset.AbsolutePosition > 0 Then
                   If IsNumeric(CHAVEUNICA) Then UI_Grid_UnidadesDeVenda tabeladegrades.Recordset!CHAVEUNICA
                Else
                   UI_Grid_UnidadesDeVenda -1
                End If
                
                If dtprod1.Recordset.AbsolutePosition > 0 Then
                    Dim nRegimeTributario  As Integer
                    nRegimeTributario = IIf(IsNull(dtprod1.Recordset.Fields("regimetributario").Value), 1, dtprod1.Recordset.Fields("regimetributario").Value)
                    If Not UI_DataCombo_STTributariaFat(nRegimeTributario) Then Exit Sub
                    
                    If Not UI_GridSimilar(dtprod1.Recordset.Fields("chaveunica").Value) Then Exit Sub
                    
                Else
                    SSTab1.Enabled = False
                End If
                
                DataGrid3.Refresh
                
               If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value), _
                            False, Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value) And _
                        Check2.Value Then
                    UI_AtualizarGridDescAtacadoCor
               
                End If
                dcRegimeTributario_LostFocus
                If bJaExibiuPendencias Then
                   LimparCamposPendencias
                End If
                
                UI_AtivarAtacadoPorCor
                
                dcCbsCst_LostFocus
                'dcIbsCst_LostFocus
            
            End If
           
            
Exit Sub
errotetste:
MsgBox Err.Description
Resume Next
End Sub

Sub UI_AtualizarGridDescAtacadoCor()
On Error GoTo kjksdjkj

'If dtprod1.Recordset.AbsolutePosition > 0 Then
'Set dbgAtacadoCor.DataSource = ddaoDinnamus.Gerar_ResultSet_Editaval("select c.descricao nomecor, dac.quantidade from cadproduto_desc_atacado_cor dac , cores c where c.codigo=dac.codcor and dac.cp_chaveunica=" & dtprod1.Recordset.Fields("chaveunica").Value, adOpenStatic, adLockOptimistic)
'End If


Exit Sub
kjksdjkj:
MsgBox Err.Description
End Sub

Function UI_GridSimilar(nCP_Chaveunica As Long) As Boolean
On Error GoTo dskjskdj
Dim cSQL As String

cSQL = " SELECT   cadproduto_similar.id, cadproduto_1 .Codigo, cadproduto_1.nome " & _
"FROM         cadproduto_similar INNER JOIN  " & _
                      "cadproduto ON cadproduto_similar.cp_chaveunica_produto = cadproduto.chaveunica INNER JOIN  " & _
                      "cadproduto cadproduto_1 ON cadproduto_similar.cp_chaveunica_similar = cadproduto_1.chaveunica " & _
                    " where cadproduto.chaveunica=" & nCP_Chaveunica

Set dbgSimilar.DataSource = ddaoDinnamus.GerarResultSet(cSQL)


UI_GridSimilar = True

Exit Function
dskjskdj:
MsgBox Err.Description
End Function
Private Sub Check1_Click()
On Error GoTo kdjskdjsk
If dtprod1.Recordset.AbsolutePosition <= 0 Then Exit Sub
If Check1.Enabled = True Then
   If Check1.Value = 0 Then
      If tabeladegrades.Recordset.RecordCount > 0 Then
         If MsgBox("Você esta modificando o padrão de cadastro deste produto." & vbCrLf & vbCrLf & "Foram detectados itens na grade" & vbCrLf & vbCrLf & UCase("Você deseja realmente excluir os registro da grade?"), vbInformation + vbYesNo, "Mudança de Configuração") = vbYes Then
            ExcluirTodaGrade True
            tabeladegrades.Refresh
         Else
           Check1.Value = 1
           Exit Sub
         End If
      End If
      Command12.Enabled = False
       
      dtprod1.Recordset!CODGRADE = ""
       
      txtFields(12).Locked = True
      dbcombo3 = ""
      dbcombo3.Locked = True
      tabeladegrades.Refresh
      
   Else
      Command12.Enabled = True
      txtFields(12).Locked = False
      dbcombo3.Locked = False
   End If
End If

Exit Sub
kdjskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check1_GotFocus()
   Check1.BackColor = &HC0FFFF
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If Check1.Enabled = True Then
   If Check1.Value = 0 Then
       Command12.Enabled = False
   Else
      Command12.Enabled = True
   End If
End If
If KeyAscii = 13 Then
    Check2.SetFocus
   
End If

End Sub

Private Sub Check1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check1_LostFocus()
  Check1.BackColor = &H8000000A
End Sub

Private Sub Check2_Click()
On Error GoTo jkdjfkdj
If Check2.Enabled = True Then
   If Check2.Value = 0 Then
      If tabeladegrades.Recordset.RecordCount > 0 Then
         If MsgBox("Você esta modificando o padrão de cadastro deste produto." & vbCrLf & vbCrLf & "Foram detectados itens na grade" & vbCrLf & vbCrLf & UCase("Você deseja realmente excluir os registro da grade?"), vbInformation + vbYesNo, "Mudança de Configuração") = vbYes Then
            ExcluirTodaGrade True
            tabeladegrades.Refresh
         Else
           Check2.Value = 1
           Exit Sub
         End If
      End If
      Command6.Enabled = False
      ExcluirTodaGrade True
      tabeladegrades.Refresh

   Else
      Command6.Enabled = True
   End If
End If

Exit Sub
jkdjfkdj:
MsgBox Err.Description

End Sub

Private Sub Check2_GotFocus()
    Check2.BackColor = &HC0FFFF
End Sub

Private Sub Check2_KeyPress(KeyAscii As Integer)
If Check2.Enabled = True Then
   If Check2.Value = 0 Then
      Command6.Enabled = False
   Else
      Command6.Enabled = True
   End If
End If
If KeyAscii = 13 Then
   Check3.SetFocus
End If
End Sub

Private Sub Check2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check2_LostFocus()
  Check2.BackColor = &H8000000F
End Sub

Private Sub Check3_GotFocus()
    Check3.BackColor = &HC0FFFF
End Sub

Private Sub Check3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub Check3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Check3_LostFocus()
Check3.BackColor = &H8000000F
End Sub

Private Sub Check4_GotFocus()
 Check4.BackColor = &HC0FFFF
End Sub

Private Sub Check4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub Check4_LostFocus()
    Check4.BackColor = &H8000000F
End Sub

Private Sub Check6_GotFocus()
 Check6.BackColor = &HC0FFFF
End Sub

Private Sub Check6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If
 
End Sub

Private Sub Check6_LostFocus()
 Check6.BackColor = &H80000005
End Sub

Private Sub Check7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
       SendKeys "{TAB}"
End If
End Sub

Private Sub Check7_LostFocus()
On Error GoTo jsdsjhj

With dtprod1.Recordset
     If .AbsolutePosition > 0 Then
         If IIf(IsNull(!Feito), 0, !Feito) = 1 Then
            If Check7.Value = 1 Then
               Check1.Value = 0
               Check2.Value = 0
               Check3.Value = 0
               Check6.Value = 0
           End If
         End If
     End If
End With

Exit Sub
jsdsjhj:
MsgBox Err.Description
End Sub

Private Sub Check9_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If

End Sub

Private Sub chkAtivar_Click()
On Error GoTo skjdk

If chkAtivar.Value = 1 Then
   chkAtivar.Caption = "SIM"
Else
   chkAtivar.Caption = "NÃO"
End If

Exit Sub
skjdk:
MsgBox Err.Description
End Sub

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
 
    
Dim nCodigoProduto As Long
ddaoDinnamus.IniciarTransaction

nCodigoProduto = InserirProduto(IIf(VerificaAcesso("CadProdInat", , True) = 1, False, True))


If nCodigoProduto = 0 Then
   ddaoDinnamus.DefazerTransacao
   MsgBox "Não foi possível incluir o produto !!!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
   Exit Sub
Else
   ddaoDinnamus.GravarTransacao
End If

If chkUsarValoresPadrao.Value Then
    definir_valores_padrao_ao_produto "cadproduto", CDbl(CodUsuario), CDbl(nCodigoProduto)
    
End If

dtprod1.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
dtprod1.Refresh
 

 
dtprod1.Recordset.UpdateBatch adAffectAll
 
nCodigoChaveUnica = dtprod1.Recordset!CHAVEUNICA
dtprod1.Refresh
Check1.Enabled = True
Check2.Enabled = True

txtFields(12).Locked = False
dbcombo3.Locked = False
SSTab1.Tab = 0
txtFields(1).SetFocus
UI_Grid_EstoqueNasLojas -1
UI_Grid_EstoqueLote -1, False
UI_Grid_CodigoAdicionais -1


If chkUsarValoresPadrao.Value Then
   AtualizarUI_CadastroPadrao
End If


  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
End Sub
Private Sub AtualizarUI_CadastroPadrao()
On Error GoTo skdjskj

If IsNumeric(txtFields(10)) Then
nIdChaveUnicaSubGrupo = ObterChaveUnicaSubgrupo(txtFields(8), txtFields(10), Form1.lojaAtual.Recordset!codigo)
If nIdChaveUnicaSubGrupo > 0 Then
   dbcombo2.BoundText = Trim(txtFields(10)) & "|" & Trim(Str(nIdChaveUnicaSubGrupo))
Else
   txtFields(10) = "0"
   dbcombo2.BoundText = ""
End If
Else
   txtFields(10) = "0"
   dbcombo2.BoundText = ""

End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdAddLinha_Click()
Linhas.Show 1
End Sub

Private Sub cmdAddUnidade_Click()
On Error GoTo skjskdj
Dim cUnidade As String

cUnidade = InputBox("Digite o nome da unidade", "Inclusão de Unidade")
If Len(Trim(cUnidade)) > 0 Then
  If CadastroProdutos.ddaoDinnamus.ExecutaSQL("Insert into cadproduto_unidades(Unidade) values ('" & cUnidade & "')") Then
     MsgBox "Unidade incluida com sucesso", vbInformation
     UI_DataCombo_dcUnidades
  Else
     MsgBox "Não foi possível incluir a unidade", vbExclamation
  End If
End If



Exit Sub
skjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdBasic_Click()
frmCadastroProdutoBasico.Show 1
End Sub

Private Sub cmdClose_Click()
If MsgBox("Você deseja sair da tela de Cadastro de Produtos?", vbInformation + vbYesNo, "Automação - DinnamuS") = vbYes Then
    Unload Me
End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdConvenio_Click()
On Error GoTo skjsjd
    If dtprod1.Recordset.AbsolutePosition > 0 Then
        bIgnorarFormActive = True
        Set frmConvenios.AdoConvenio.Recordset = ddaoDinnamus.Gerar_ResultSet_Editaval("select * from Fiscal_Convenio", adOpenStatic, adLockPessimistic)
        frmConvenios.Show 1
    End If
Exit Sub
skjsjd:
MsgBox Err.Description
End Sub

Private Sub cmdDefinirCadPadrao_Click()
On Error GoTo skjskjd

If dtprod1.Recordset.AbsolutePosition > 0 Then
   If dtprod1.Recordset.Fields("feito").Value <> 1 Then
     MsgBox "Apenas produtos iniciados podem ser definidos como cadastro padrão", vbExclamation
   Else
    If definirCadastroProdutoPadrao("cadproduto", CDbl(CodUsuario), dtprod1.Recordset.Fields("chaveunica").Value) Then
       MsgBox "Cadastro padrão definido com sucesso!!!", vbInformation
    Else
       MsgBox "Não foi possível definir cadastro padrão", vbExclamation
    End If
   End If
Else
   MsgBox "Para definir um cadastro padrão é preciso primeiro selecionar um produto. " & vbCrLf & "Esse produto selecionado terá seus dados definidos como padrão para os novos cadastros. ", vbExclamation
End If



Exit Sub
skjskjd:
MsgBox Err.Description

End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
 If dtprod1.Recordset.RecordCount > 0 Then
    nCodigoAtual = dtprod1.Recordset!CHAVEUNICA
    dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigoAtual
 End If
 dtprod1.Refresh
If dtprod1.Recordset.AbsolutePosition <= 0 Then Exit Sub
With dtprod1.Recordset
       
        nRet = MsgBox("CONFIRMA A EXCLUSÃO DO PRODUTO?", vbYesNo + vbInformation, "Cadastro de produtos")
        If nRet = 6 Then
           If .RecordCount > 0 Then
               With tabeladegrades.Recordset
                    If .RecordCount > 0 Then
                        .MoveFirst
                        .Find ("jafeito='S'")
                        If Not .EOF Then
                            If Not VerificaSeProdutoPodeSerExcluido(dtprod1.Recordset!codigo, Form1.lojaAtual.Recordset!codigo) Then
                               MsgBox "Não pode apagar produto ja INICIADO", vbInformation, Me.Caption
                               Exit Sub
                            End If
                        End If
                    End If
               End With
              ExcluirProduto !codigo, Form1.lojaAtual.Recordset!codigo
              UI_Grid_EstoqueNasLojas -1
              UI_Grid_EstoqueLote -1, False
              UI_Grid_CodigoAdicionais -1
              If .RecordCount > 0 Then
                 .MoveLast
              End If
           End If
           dtprod1.Refresh
        End If
 
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
  Resume Next
End Sub
Function VerificaSeProdutoPodeSerExcluido(nCodigoProduto As Double, nLojaAtual As Integer) As Boolean

On Error GoTo dfdfdjkjk

Dim tmp_conn As New ADODB.Connection
Dim cStringSQL As String

tmp_conn.Open "FILE NAME=cnxdinnamus.cnx"

cStringSQL = " SELECT count(*) total_registros FROM   DadosMoviEstoque INNER JOIN " & _
            " ItensMovEstoque ON DadosMoviEstoque.codigo = ItensMovEstoque.codigo " & _
            " WHERE  (ItensMovEstoque.codprod IN (SELECT  chaveunica " & _
            " From ItensgradeProduto WHERE  (codigo IN (SELECT     chaveunica " & _
            " From CADPRODUTO WHERE  codigo = " & nCodigoProduto & " AND loja = " & nLojaAtual & ")))) AND (DadosMoviEstoque.feito = 'S') AND ItensMovEstoque.NOMEMOV<>'ENTRADA DO SALDO INICIAL'"


If tmp_conn.Execute(cStringSQL)!total_registros = 0 Then
   VerificaSeProdutoPodeSerExcluido = True
End If

Exit Function
dfdfdjkjk:
MsgBox Err.Description
Resume Next
End Function
Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdLote_Click()
On Error GoTo dkjskdj
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
   ConsultarLote.nIdProduto = tabeladegrades.Recordset!CHAVEUNICA
   ConsultarLote.Show 1
End If


Exit Sub
dkjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdEditarCodigo_Click()
On Error GoTo aksjaksj

If tabeladegrades.Recordset.AbsolutePosition > 0 Then

   Dim rstTmp As ADODB.Recordset
   Set rstTmp = dbgCodigoAdicionais.DataSource
   If rstTmp.AbsolutePosition > 0 Then
      Set frmIncluirCodigoLocalizacao.ddaoDinnamus = ddaoDinnamus
      frmIncluirCodigoLocalizacao.nID_CodigoBuscaExtra_form = rstTmp!id
      frmIncluirCodigoLocalizacao.cCodigoBusca_form = rstTmp!codigo
      frmIncluirCodigoLocalizacao.nID_DesricaoCodigoBuscaExtra_form = rstTmp!CodigoDescBuscaExtra
      frmIncluirCodigoLocalizacao.Show 1
      UI_Grid_CodigoAdicionais tabeladegrades.Recordset!CHAVEUNICA
      retorno = "nao"
   End If
End If

Exit Sub
aksjaksj:
MsgBox Err.Description
End Sub

Private Sub cmdEditarUnidade_Click()

If tabeladegrades.Recordset.AbsolutePosition <= 0 Then Exit Sub
Dim nid As Long
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgOpcoesVenda.DataSource
With rstTmp
      If .AbsolutePosition > 0 Then
         nid = .Fields("id").Value
      End If
End With

CadastroProdutosUnidadesVenda.CodigoProdutoUnidade = tabeladegrades.Recordset.Fields("chaveunica").Value
CadastroProdutosUnidadesVenda.CodigoProdutoUnidadeID = nid
CadastroProdutosUnidadesVenda.modoTrabalho = "Editar"
CadastroProdutosUnidadesVenda.Show 1
retorno = "nao"
End Sub

Private Sub cmdExcluirCodigoBusca_Click()
On Error GoTo skdjskjkd

If tabeladegrades.Recordset.AbsolutePosition > 0 Then
   Dim rstTmp As ADODB.Recordset
   
   Set rstTmp = dbgCodigoAdicionais.DataSource
   If rstTmp.AbsolutePosition > 0 Then
      If MsgBox("Confirma a exclusão do registro ?", vbInformation + vbYesNo) = vbYes Then
          If ExcluirCodigoBusca(rstTmp!id) Then
             UI_Grid_CodigoAdicionais tabeladegrades.Recordset!CHAVEUNICA
             MsgBox "Registro excluido com sucesso !!!", vbInformation
             
          Else
             MsgBox "Não foi possível excluir o registro", vbInformation
          End If
      End If
   End If
End If



Exit Sub
skdjskjkd:
MsgBox Err.Description
End Sub
Function ExcluirCodigoBusca(nIdItensGradeproduto_BuscaExtra As Long) As Boolean
On Error GoTo DKFJDKJ


ExcluirCodigoBusca = ddaoDinnamus.ExecutaSQL("delete from itensgradeproduto_busca_extra where id=" & nIdItensGradeproduto_BuscaExtra)


Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function

Private Sub cmdIncLote_Click()
  bIgnorarFormActive = True
frmIncluirLoteBuscaExtra.Show 1
 retorno = "nao"

If frmIncluirLoteBuscaExtra.ok Then
   
End If

End Sub

Private Sub cmdIncluirCodigo_Click()
On Error GoTo ksdjskj

If tabeladegrades.Recordset.AbsolutePosition > 0 Then
  bIgnorarFormActive = True
 retorno = "nao"
   Set frmIncluirCodigoLocalizacao.ddaoDinnamus = ddaoDinnamus
   frmIncluirCodigoLocalizacao.nID_CodigoBuscaExtra_form = 0
   frmIncluirCodigoLocalizacao.nIG_Chaveunica_form = tabeladegrades.Recordset!CHAVEUNICA
   frmIncluirCodigoLocalizacao.Show 1
   UI_Grid_CodigoAdicionais tabeladegrades.Recordset!CHAVEUNICA
  
End If


Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdIncluirOpcaoVEnda_Click()
On Error GoTo kdjsk
If tabeladegrades.Recordset.AbsolutePosition <= 0 Then Exit Sub

If Not IsNumeric(txtQt) Then
    MsgBox "Informe uma quantidade valida", vbExclamation
    Exit Sub
End If

If CInt(txtQt) <= 0 Then
    MsgBox "Informe um valor maior que 0(zero)", vbExclamation
    Exit Sub
End If

If Len(Trim(dcUnidade.BoundText)) <= 0 Then
    MsgBox "Informe uma unidade de venda", vbExclamation
    Exit Sub
End If

If MsgBox("Confirma a inclusão da opção de venda?", vbQuestion + vbYesNo) = vbYes Then
    If ddaoDinnamus.GerarResultSet("select 1 from cadproduto_UnidadesVenda where codigoproduto=" & tabeladegrades.Recordset.Fields("Chaveunica") & " and unidade=" & dcUnidade.BoundText & " and quantidade=" & txtQt).RecordCount > 0 Then
        MsgBox "A opção de venda já foi incluida anteriormente", vbExclamation
    Else
        If ddaoDinnamus.ExecutaSQL("Insert into cadproduto_UnidadesVenda(CodigoProduto,Unidade,Quantidade) values (" & tabeladegrades.Recordset!CHAVEUNICA & ",'" & dcUnidade.BoundText & "'," & txtQt & ")") Then
            MsgBox "Unidade de venda incluida com sucesso", vbInformation
            UI_Grid_UnidadesDeVenda tabeladegrades.Recordset.Fields("Chaveunica").Value
        Else
            MsgBox "Não foi possível incluir a unidade de venda", vbExclamation
        End If
    End If
End If



Exit Sub
kdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdIncluirUnidade_Click()
On Error GoTo jdskdjksj
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
CadastroProdutosUnidadesVenda.modoTrabalho = "Incluir"
CadastroProdutosUnidadesVenda.CodigoProdutoUnidade = tabeladegrades.Recordset.Fields("chaveunica").Value
CadastroProdutosUnidadesVenda.CodigoProdutoUnidadeID = 0

CadastroProdutosUnidadesVenda.Show 1
retorno = "nao"
End If
Exit Sub
jdskdjksj:
MsgBox Err.Description
End Sub

Private Sub cmdLocalizarSimilar_Click()
On Error GoTo djskdjk


If dtprod1.Recordset.AbsolutePosition > 0 Then
    Dim pProduto As New Produto
    SendKeys "{backspace}"
    Set pProduto = FuncoesExtras_LocalizarProduto(RetornaCodigoLojaMatriz, -0, ".", ddaoDinnamus)
    If dtprod1.Recordset.Fields("codigo").Value = pProduto.CP_Codigo Then
        MsgBox "O produto não pode ser similar a si mesmo", vbExclamation
    Else
        If pProduto.CP_Codigo > 0 Then
           txtCodProdutoSimilar = pProduto.CP_Codigo
           txtNomeProdutoSimilar = pProduto.CP_Nome
           
           If ddaoDinnamus.GerarResultSet("select 1 from cadproduto_similar where cp_chaveunica_produto=" & dtprod1.Recordset.Fields("chaveunica").Value & " and cp_chaveunica_similar=" & pProduto.Cp_Chaveunica).RecordCount > 0 Then
             MsgBox "O produto ja se encontra na lista de similares", vbExclamation
           Else
                If ddaoDinnamus.ExecutaSQL("insert into cadproduto_similar(id,cp_chaveunica_produto,cp_chaveunica_similar) values(" & GerarNovoCodigoTabela(ddaoDinnamus.GetObjetoConexao, "cadproduto_similar") & "," & dtprod1.Recordset.Fields("chaveunica").Value & "," & pProduto.Cp_Chaveunica & ")") Then
                    UI_GridSimilar dtprod1.Recordset.Fields("chaveunica").Value
                    MsgBox "Produto similar incluido com sucesso", vbInformation
                End If
           End If
           
        End If
    End If
End If



Exit Sub
djskdjk:
MsgBox Err.Description
End Sub

Private Sub cmdMovEstoque_Click()
On Error GoTo SKJSDJK

With tabeladegrades.Recordset

     If .AbsolutePosition > 0 Then
     
        If IIf(IsNull(tabeladegrades.Recordset.Fields("JAFEITO").Value), "N", "S") <> "S" Then
            MsgBox "O item da opção de estoque(grade), ainda nao foi inicializado. Clique em Gravar antes de executar essa operação", vbExclamation
            Exit Sub
        End If
        Dim cCor As String
        Dim cTamanho As String
        Dim nIdLinha As Long
        If Not IsNull(tabeladegrades.Recordset.Fields("Cor").Value) Then
           cCor = tabeladegrades.Recordset.Fields("Cor").Value
        End If
        
        If Not IsNull(tabeladegrades.Recordset.Fields("Tamanho").Value) Then
           cTamanho = tabeladegrades.Recordset.Fields("Tamanho").Value
        End If
        bIgnorarFormActive = True
        
        bIgnorarRecargaGridGrade = True
        
        nIdLinha = tabeladegrades.Recordset!CHAVEUNICA
        
        Set frmMovEstRapida.dDaoCnx = ddaoDinnamus
        frmMovEstRapida.nIGChaveUnicaMov = tabeladegrades.Recordset!CHAVEUNICA
        frmMovEstRapida.txtNomeProduto = txtFields(1) & vbCrLf & tabeladegrades.Recordset.Fields("Cor").Value & " " & tabeladegrades.Recordset.Fields("Tamanho").Value
        
        frmMovEstRapida.Show 1
        tabeladegrades.Refresh
        UI_Grid_EstoqueNasLojas nIdLinha
        
        With tabeladegrades.Recordset
             .Find "chaveunica=" & nIdLinha
        End With
        
        Gradedeprodutos.SetFocus
        
        
     End If
End With


Exit Sub
SKJSDJK:
MsgBox Err.Description
End Sub

Private Sub cmdRemover_Click()

End Sub

Private Sub cmdNotificacao_Click()
'Me.Hide
Me.WindowState = 1


If frmPDV_Notif.bFormActive Then
    frmPDV_Notif.WindowState = 0
    frmPDV_Notif.Show 0, Me
Else
    frmPDV_Notif.Show 0, Me
End If
End Sub

Private Sub cmdRemoverSimilar_Click()
On Error GoTo skdsjk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgSimilar.DataSource
With rstTmp
      If .AbsolutePosition > 0 Then
          If MsgBox("Confirma a exclusão do item similar ?", vbQuestion + vbYesNo) = vbYes Then
             If ddaoDinnamus.ExecutaSQL("delete from cadproduto_similar where id=" & .Fields("id").Value) Then
                UI_GridSimilar dtprod1.Recordset.Fields("chaveunica").Value
                MsgBox "Produto similar removido com sucesso", vbInformation
             End If
          End If
      End If
End With



Exit Sub
skdsjk:
MsgBox Err.Description

End Sub

Private Sub cmdRemoverUnidade_Click()
On Error GoTo adaskdjakj

If tabeladegrades.Recordset.AbsolutePosition <= 0 Then Exit Sub

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgOpcoesVenda.DataSource
With rstTmp
      If .AbsolutePosition > 0 Then
         If MsgBox("Confirma a exclusão da unidade?", vbQuestion + vbYesNo) = vbYes Then
            If ddaoDinnamus.ExecutaSQL("delete from cadproduto_UnidadesVenda where id=" & .Fields("id").Value) Then
                ddaoDinnamus.ExecutaSQL ("delete from itenstabelapreco where codigoitem =" & .Fields("id").Value)
                MsgBox "Opção de Venda excluida com sucesso", vbInformation
                UI_Grid_UnidadesDeVenda tabeladegrades.Recordset.Fields("chaveunica").Value
            Else
                MsgBox "Não possível excluir a unidade de venda"
            End If
         End If
      End If
End With


Exit Sub
adaskdjakj:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    
    Dim nCodigoProduto As Long
    Dim cStringSQL As String
    If dtprod1.Recordset.AbsolutePosition > 0 Then
       cStringSQL = dtprod1.RecordSource
       nCodigoProduto = dtprod1.Recordset!codigo
    End If
    
    With tabeladegrades.Recordset
          If .RecordCount > 0 Then
             .MoveFirst
             .Update
          End If
    End With
    
    If dtprod1.Recordset.AbsolutePosition > 0 Then
    
        If Not IsNull(dtprod1.Recordset.Fields("nome").Value) Then
            If txtFields(1) <> IIf(IsNull(dtprod1.Recordset.Fields("nome").Value), "", dtprod1.Recordset.Fields("nome").Value) Then
               Auditar "ALTERAÇÕES", "PRODUTO/NOME: COD: [" & dtprod1.Recordset.Fields("CODIGO").Value & "] - DE: [" & dtprod1.Recordset.Fields("nome").Value & "] PARA: [" & txtFields(1) & "]"
            End If
        End If
        
        If Not IsNull(dtprod1.Recordset.Fields("nomeimpresso").Value) Then
            If txtFields(4) <> IIf(IsNull(dtprod1.Recordset.Fields("nomeimpresso").Value), "", dtprod1.Recordset.Fields("nomeimpresso").Value) Then
               Auditar "ALTERAÇÕES", "PRODUTO/NOMEIMPRESSO: COD: [" & dtprod1.Recordset.Fields("CODIGO").Value & "] - DE: [" & dtprod1.Recordset.Fields("nomeimpresso").Value & "] PARA: [" & txtFields(4) & "]"
            End If
        End If
        
        
        
        dtprod1.Recordset.Fields("nome").Value = txtFields(1)
        
        dtprod1.Recordset.Fields("nomeimpresso").Value = txtFields(4)
        
        Sincronismo_AtualizarUltimaModificacao_Produto dtprod1.Recordset.Fields("chaveunica").Value, Form1.lojaAtual.Recordset!codigo, ddaoDinnamus
               
        
        If IsNull(dtprod1.Recordset!foto) Or Len(dtprod1.Recordset!foto) = 0 Then
            If Len(cdlimagem.Filename) > 0 And Me.picimagem.Picture <> 0 Then
                Call SalvaImagensGrandes(dtprod1.Recordset.Fields("Foto"), cdlimagem.Filename)
            Else
                dtprod1.Recordset!foto = ""
            End If
        End If
        With dtprod1.Recordset
              !Feito = 1
              .Update
              .MoveLast
        End With
    End If
    cdlimagem.Filename = ""
    Me.picimagem.Picture = LoadPicture("")
    
    dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE CODIGO=NULL"
    dtprod1.Refresh
     
    SSTab1.Tab = 0
    Text4.SetFocus
    If Not cStringSQL Like "*isnull(ativado,0)*" Then
       dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE CODIGO=" & nCodigoProduto & " and loja =" & Form1.lojaAtual.Recordset!codigo
    Else
       dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE isnull(ativado,0)=0 and loja =" & Form1.lojaAtual.Recordset!codigo
       
    End If
    dtprod1.Refresh
    With dtprod1.Recordset
        If .RecordCount > 0 Then
            If nCodigoProduto > 0 Then
               .MoveFirst
               .Find "codigo=" & nCodigoProduto
               If .EOF Then
                  .MoveLast
               End If
            End If
        End If
    End With
    

Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Combo1_GotFocus()

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
       
End Sub

Private Sub Combo1_KeyUp(KeyCode As Integer, Shift As Integer)

End Sub

Private Sub Combo1_LostFocus()
    Combo1.BackColor = &H80000005
End Sub

Private Sub cmdVisualizarPadrao_Click()
frmValoresPadrao.ValorPadraoNome = "cadproduto"
frmValoresPadrao.ValorPadraoUsuario = CDbl(CodUsuario)
frmValoresPadrao.Show 1
End Sub

Private Sub Command1_Click()
On Error GoTo eroror
            
    cadgrupos.Show 1
    
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command10_Click()
On Error GoTo dksjkdjs
    If IsNumeric(CHAVEUNICA) Then
      bIgnorarFormActive = True
 retorno = "nao"
        ConsultaFornece.Show 1
        UI_Grid_Fornecedor CHAVEUNICA
        DataGrid2.SetFocus
        dtprod1.Recordset.Update
        dtprod1.Recordset.MoveLast
    End If
Exit Sub
dksjkdjs:
MsgBox Err.Description
End Sub

Private Sub Command10_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command11_Click()
            fornecedores.Show 1
End Sub

Private Sub Command11_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command12_Click()
On Error GoTo eroroskdj

 
        
If Check2.Value = 1 Then
   MsgBox "O produto esta definido para trabalhar com tamanho e cor. " & vbCrLf & "Caso queira utilizar apenas o tamanho desmarque a opção Geral/Utiliza Cor ", vbInformation, Me.Caption
   Exit Sub
End If
If tabeladegrades.Recordset.RecordCount > 0 Then
   MsgBox "A grade já foi inserida no produto !!!!", vbInformation, Me.Caption
   Exit Sub
End If
If Not IsNumeric(txtFields(12)) Then
   MsgBox "Informe uma grade para realizar esta operação !!!", vbInformation, Me.Caption
   Exit Sub
End If
ddaoDinnamus.IniciarTransaction
bRetorno = ConsultaCores.IncluirItem_comCoreouTAM(CHAVEUNICA, 0, "", Form1.lojaAtual.Recordset!codigo, txtFields(12))

If bRetorno And Not ddaoDinnamus.ErrosTransacao Then
   ddaoDinnamus.GravarTransacao
   tabeladegrades.Refresh
   MsgBox "A grade foi lançada com sucesso!!!!", vbInformation, Me.Caption
Else
   ddaoDinnamus.DefazerTransacao
   MsgBox "Não foi possível incluir a grade" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
End If
       

Gradedeprodutos.SetFocus
dbgEstoqueLojas_RowColChange 0, 0

   
Exit Sub
eroroskdj:
        MsgBox Err.Description
        


End Sub

Private Sub Command12_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command13_Click()
On Error GoTo eroror
            With tabeladegrades.Recordset
                If .RecordCount > 0 Then
                   Dim bRetorno As Boolean
                   ddaoDinnamus.IniciarTransaction
                   
                   bRetorno = GerarPrecosProduto(CHAVEUNICA)
                   
                   If Not bRetorno Or ddaoDinnamus.ErrosTransacao Then
                       MsgBox "Não foi possível gerar os preços do produto !!!!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
                       ddaoDinnamus.DefazerTransacao
                   Else
                       ddaoDinnamus.GravarTransacao
                       UI_Grid_Precos CHAVEUNICA
                       UI_Grid_EstoqueNasLojas tabeladegrades.Recordset!CHAVEUNICA
                       
                   End If
                   
                 End If
            End With
Exit Sub
eroror:
MsgBox Err.Description
Resume Next
End Sub
Function GerarPrecosProduto(nIdProduto As Long) As Boolean
On Error GoTo kdjskdjsk
Dim cStringSQL As String
 
 cStringSQL = "insert into itenstabelapreco (codigoproduto,codigo,precovenda)( select ig.chaveunica , tb.chaveunica, 0 from itensgradeproduto ig " & _
            "inner join tabeladepreco tb on tb.loja=ig.loja " & _
            "where ig.codigo=" & nIdProduto & " and ig.jafeito is null )"
            
If Not ddaoDinnamus.ExecutaSQL(cStringSQL) Then Exit Function

cStringSQL = "insert into EstoqueFilial(CodigoLoja,CodigoFilial,CodigoProduto,Estoque) (" & _
                                       "select ig.loja,fl.codigofilial, ig.chaveunica, 0 from itensgradeproduto ig " & _
                                       "inner join filial fl on fl.codigoloja=ig.loja " & _
                                       "where ig.codigo=" & nIdProduto & " and ig.jafeito is null " & _
                                       " UNION " & _
                                       "SELECT L2.CODIGO,F.CODIGOFILIAL,IG.CHAVEUNICA,0 FROM LOJAS L " & _
        "INNER JOIN LOJAS L2 " & _
            "ON L.CODIGO=L2.CODIGOLOJAMATRIZ " & _
        "INNER JOIN FILIAL F " & _
            "ON F.CODIGOLOJA=L2.CODIGO " & _
        "INNER JOIN ITENSGRADEPRODUTO IG " & _
            "ON IG.LOJA=L2.CODIGOLOJAMATRIZ " & _
    "Where IG.CODIGO = " & nIdProduto & " And IG.JAFEITO Is Null) "

If Not ddaoDinnamus.ExecutaSQL(cStringSQL) Then Exit Function

cStringSQL = "update itensgradeproduto set jafeito='S' where jafeito is null and codigo=" & nIdProduto

If Not ddaoDinnamus.ExecutaSQL(cStringSQL) Then Exit Function

GerarPrecosProduto = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Private Sub Command14_Click()
On Error GoTo sdkjskd
           ResumoEstoqueFilial.txtProduto = txtFields(1)
           ResumoEstoqueFilial.nCodigoProduto = tabeladegrades.Recordset!CHAVEUNICA
           ResumoEstoqueFilial.Show 1
Exit Sub
sdkjskd:
MsgBox Err.Description

        
End Sub

Private Sub Command14_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command13_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub
Function GerarDadosEstoqueFilial(nCodigoProduto As Long, nLoja As Integer) As Boolean
On Error GoTo sdjskdj


Dim cStringSQL As String
Dim rstTmp   As New ADODB.Recordset

Set rstTmp = ddaoDinnamus.GerarResultSet("select codigofilial from filial where codigoloja=" & nLoja)


With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                  cStringSQL = "insert into EstoqueFilial(CodigoLoja,CodigoFilial,CodigoProduto,Estoque) values (" & _
                                nLoja & "," & !CodigoFilial & "," & nCodigoProduto & ",0)"
                  ddaoDinnamus.ExecutaSQL cStringSQL
                 .MoveNext
       Wend
    End If
    
End With


FechaConexaoUniversal True

Exit Function
sdjskdj:
MsgBox Err.Description
Resume Next
End Function
Private Sub Command15_Click()
On Error GoTo errere
              
Dim rstDadosForn As New ADODB.Recordset
Set rstDadosForn = DataGrid2.DataSource

If rstDadosForn.AbsolutePosition > 0 Then
   If MsgBox("Confirma a exclusão do fornecedor da ficha do produto ?", vbInformation + vbYesNo, Me.Caption) = vbNo Then Exit Sub
   nCodigoForn = rstDadosForn!CodigoForn
   If Excluir_FornecedorProduto(nCodigoForn, CHAVEUNICA) Then
      UI_Grid_Fornecedor CHAVEUNICA
   End If
End If


Exit Sub
errere:
MsgBox Err.Description
Resume Next
End Sub
Function Excluir_FornecedorProduto(nCodigoForn, nCodigoProduto As Long) As Boolean
On Error GoTo skdjskj

If ddaoDinnamus.ExecutaSQL("delete from forneceproduto where codigoforn=" & nCodigoForn & " and codigo=" & nCodigoProduto) Then
   MsgBox cMensagemProcedimentoOK, vbInformation, Me.Caption
   Excluir_FornecedorProduto = True
Else
   MsgBox "Não foi possível excluir o registro " & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Sub Command15_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command16_Click()
On Error GoTo errere
            
Exit Sub
errere:
MsgBox Err.Description
End Sub

Private Sub Command16_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command17_Click()
On Error GoTo errere
    
    Fabricantes.Show 1

Exit Sub
errere:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command18_Click()
    RelPosEst.tipo = "POSESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command2_Click()
 
            cadgrades.Show 1
End Sub

Private Sub Command3_Click()
            aliquotas.Show 1
            SSTab1.Tab = 2
            dbcombo7.SetFocus
End Sub

Private Sub Command4_Click()
            ClassificacaoFiscal.Show 1
End Sub

Private Sub Command5_Click()
            NaturezaOperacaoes.Show 1
End Sub

Private Sub Command6_Click()
         If dtprod1.Recordset.AbsolutePosition <= 0 Then
            Exit Sub
         End If
          bIgnorarFormActive = True
        ConsultaCores.Show 1
       
        retorno = "nao"
        'tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(CHAVEUNICA) & " order by cor,tamanho"
        'tabeladegrades.Refresh
         
        End Sub

Private Sub Command6_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command7_Click()
    RelPosEst.tipo = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command8_Click()
On Error GoTo errroisas
  If dtprod1.Recordset.AbsolutePosition <= 0 Then
     Exit Sub
  End If
  
With tabeladegrades.Recordset
     If .AbsolutePosition > 0 And .RecordCount > 0 Then
         If IsNull(!jafeito) Then
            If MsgBox("Confirma a Exclusão do item selecionado na GRADE ?", vbYesNo, "Cadastro de Produtos") = vbYes Then
                
               
               
               
               ddaoDinnamus.ExecutaSQL "delete from itensgradeproduto where codigo=" & dtprod1.Recordset!CHAVEUNICA & " and jafeito is null"
               
                If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value), _
                            False, Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value) And _
                            Check2.Value Then
                
                    verificarSePrecisaAjustarCorDescAtacado dtprod1.Recordset!CHAVEUNICA
                
                    UI_AtualizarGridDescAtacadoCor
                End If
                              
               tabeladegrades.Refresh
            End If
         Else
             MsgBox "Este item já está CONFIRMADO. A operação não pode ser realizada ", vbInformation, "Cancelamento de Operação"
        End If
     End If
End With
 
'gradedeprodutos.SetFocus
Exit Sub
errroisas:
MsgBox Err.Description
Resume Next
End Sub
Function verificarSePrecisaAjustarCorDescAtacado(Cp_Chaveunica As Long)
On Error GoTo kjdksdjks

Dim rstTmp As New ADODB.Recordset

Set rstTmp = ddaoDinnamus.GerarResultSet("select distinct codicorprod from itensgradeproduto where codigo=" & Cp_Chaveunica)
Dim cListaCor As String
With rstTmp
    .MoveFirst
    While Not .EOF
        
        cListaCor = cListaCor & "'" & .Fields("codicorprod").Value & "'" & IIf(.AbsolutePosition < .RecordCount, ",", "")
    
        .MoveNext
    Wend
    
    
End With
     
ddaoDinnamus.ExecutaSQL "delete from cadproduto_desc_atacado_cor where cp_chaveunica=" & Cp_Chaveunica & " and not codcor in (" & cListaCor & ")"
     
Exit Function
kjdksdjks:
MsgBox Err.Description

End Function

Private Sub Command8_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Command9_Click()
On Error GoTo errorsas
If dtprod1.Recordset.AbsolutePosition <= 0 Then
   Exit Sub
End If
Dim bPodeApagar As Boolean

With tabeladegrades.Recordset
     If .AbsolutePosition > 0 And .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If IsNull(!jafeito) Then
                     bPodeApagar = True
                     .MoveLast
                  End If
                  .MoveNext
        Wend
        If bPodeApagar Then
            If MsgBox("Confirma a Exclusão de TODOS OS ITENS DA GRADE ?", vbYesNo + vbInformation, "Cadastro de Produtos") = vbYes Then
               ExcluirTodaGrade
               
                 If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value), _
                            False, Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value) And _
                            Check2.Value Then
                
                    'verificarSePrecisaAjustarCorDescAtacado dtprod1.Recordset!CHAVEUNICA
                
                    UI_AtualizarGridDescAtacadoCor
                End If
                              
               
            End If
        Else
             MsgBox "Todos os itens da já estão CONFIRMADOS. A operação não pode ser realizada ", vbInformation, "Cancelamento de Operação"
        End If
     End If
End With
 


Exit Sub
          
errorsas:
            MsgBox Err.Description
            Resume Next
            
End Sub
Sub ExcluirTodaGrade(Optional bForcaExclusaoConfirmados As Boolean)
On Error GoTo sdkjskdjsk
tabeladegrades.Refresh
With tabeladegrades.Recordset
     
     If .AbsolutePosition + 1 > 0 And .RecordCount > 0 Then
        .MoveFirst
        
        ddaoDinnamus.ExecutaSQL "delete from itensgradeproduto where codigo=" & dtprod1.Recordset!CHAVEUNICA & IIf(Not bForcaExclusaoConfirmados, " and jafeito is null", "")
        
        tabeladegrades.Refresh
     End If
End With
Exit Sub
sdkjskdjsk:
MsgBox Err.Description
Resume Next
End Sub
 
Private Sub Command9_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo asdkaskdj

Exit Sub
asdkaskdj:
MsgBox Err.Description
Resume Next
 
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo errodtsubgrupi
    
 txtFields(6) = IIf(Not IsNumeric(DataCombo1.BoundText), 0, DataCombo1.BoundText)

 dbcombo2.BackColor = &H80000005
   Exit Sub
errodtsubgrupi:
   MsgBox Err.Description
   Resume Next
        
        
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo DKJFDKJFK
    If KeyAscii = 13 Then
        dtprod1.RecordSource = "select * from cadproduto where codigo=" & dtprod1.Recordset!codigo & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
        dtprod1.Refresh
        CHAVEUNICA_Change
    End If
Exit Sub
DKJFDKJFK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And DataGrid2.Col = 1 Then
    SendKeys "{down}" + "{left}"
End If
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & txtFields(0) & "'"
            tabeladegrades.Refresh
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo DKJFDKJFK
If KeyAscii = 13 Then
   Dim nTipoMudanca As Integer, nRet As String, nPosOriginal As Integer
   Dim cPrecoAtual As String
   Dim rstTabelaDePreco As New ADODB.Recordset
   Set rstTabelaDePreco = DataGrid3.DataSource
   cPrecoAtual = DataGrid3.Columns(4).Text
   nRet = InputBox("Informe o novo Preço", "Mundança de Preço", cPrecoAtual)
   nPosOriginal = rstTabelaDePreco.AbsolutePosition
   
   If Len(Trim(nRet)) > 0 And IsNumeric(nRet) Then
     If CCur(nRet) < 0 And Not IIf(IsNull(dtprod1.Recordset!cambio), False, dtprod1.Recordset!cambio) Then
        MsgBox "Valores negativos somente serão aceitos para PRODUTOS DO TIPO: (CÂMBIO)", vbInformation, Me.Caption
        Exit Sub
     End If
     nretMudanca = MudarPrecoProduto(CCur(nRet), rstTabelaDePreco!CHAVEUNICA, rstTabelaDePreco!CodigoTabela, IIf(ckRepetir.Value = 1, True, False), IIf(ckTabelaDependentes.Value = 1, True, False))
     
     Sincronismo_AtualizarUltimaModificacao_Produto dtprod1.Recordset.Fields("chaveunica").Value, Form1.lojaAtual.Recordset!codigo, ddaoDinnamus
     
     'If IIf(IsNull(dtprod1.Recordset.Fields("FEITO").Value), 0, dtprod1.Recordset.Fields("FEITO").Value) <> 0 Then
     
      Auditar "ALTERAÇÕES", "PRODUTO/PRECO: COD: [" & txtFields(0) & "] NOME : [" & txtFields(1) & "] CB.INT: [" & DataGrid3.Columns(2).Text & "] - TAB: [" & rstTabelaDePreco.Fields("TABELA").Value & "] - DE [" & FormatarNumeroPadraoRegional_2(CCur(cPrecoAtual)) & "] PARA [" & FormatarNumeroPadraoRegional_2(CCur(nRet)) & "]"
        
     'End If
     For i = 1 To nPosOriginal
        SendKeys "{down}"
      Next
   End If
   
End If
Exit Sub
DKJFDKJFK:
MsgBox Err.Description
Resume Next
End Sub

Function MudarPrecoProduto(nPreco As Currency, nChaveProduto As Long, nCodigoTabela As Integer, bTipoMudanca As Boolean, bTabelasDependentes As Boolean)
On Error GoTo kdjfdkjfk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
Dim lstPrecos As New ADODB.Recordset
Dim lstPrecosDependentes  As ADODB.Recordset
Dim nPrecoDependentes As Currency
Dim nNovoPreco As Currency
Dim nIdTabela As Integer
 
cnConexao.CursorLocation = adUseClient
cnConexao.Open Form1.lojaAtual.ConnectionString
cnConexao.IsolationLevel = adXactReadUncommitted
 

cnConexao.BeginTrans

If bTipoMudanca Then
   cStringSQL = "select itenstabelapreco.codigoproduto,itenstabelapreco.chaveunica,tabeladepreco.codigo codigotabela,tabeladepreco.margemdeLucro from itenstabelapreco inner join tabeladepreco on tabeladepreco.chaveunica=itenstabelapreco.codigo  WHERE CODIGOPRODUTO IN (SELECT CHAVEUNICA FROM ITENSGRADEPRODUTO WHERE CODIGO=" & CHAVEUNICA & ") AND itenstabelapreco.codigo=" & nCodigoTabela
Else
   cStringSQL = "select itenstabelapreco.codigoproduto, itenstabelapreco.chaveunica,tabeladepreco.codigo codigotabela,tabeladepreco.margemdeLucro from itenstabelapreco inner join tabeladepreco on tabeladepreco.chaveunica=itenstabelapreco.codigo  WHERE itenstabelapreco.chaveunica =" & nChaveProduto
End If

Set lstPrecos = cnConexao.Execute(cStringSQL)

With lstPrecos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              
              cnConexao.Execute "update ItensTabelaPreco set precovenda=" & Replace(CStr(nPreco), ",", ".") & " where chaveunica=" & !CHAVEUNICA
              
              
              If bTabelasDependentes Then
                 cStringSQL = "select itenstabelapreco.chaveunica ,itenstabelapreco.precovenda,tabeladepreco.margemdelucro,tabeladepreco.tabelabase from itenstabelapreco inner join tabeladepreco on itenstabelapreco.codigo=tabeladepreco.chaveunica where itenstabelapreco.codigoproduto=" & !CodigoProduto & " and tabeladepreco.tabelabase=" & !CodigoTabela
                 
                 Set lstPrecosDependentes = cnConexao.Execute(cStringSQL)
                 
                 With lstPrecosDependentes
                       If .RecordCount > 0 Then
                          .MoveFirst
                          While Not .EOF
                                    If IsNumeric(!margemdelucro) Then
                                          
                                         nPrecoDependentes = Round(nPreco * (Abs(!margemdelucro) / 100), 2)
                                         If !margemdelucro > 0 Then
                                             nNovoPreco = nPreco + nPrecoDependentes
                                         Else
                                             nNovoPreco = nPreco - nPrecoDependentes
                                         End If
                                         cnConexao.Execute "update ItensTabelaPreco set precovenda=" & Replace(CStr(Round(nNovoPreco, 2)), ",", ".") & " where chaveunica=" & !CHAVEUNICA
                                    End If
                                    .MoveNext
                          Wend
                       End If
                 End With
                 cnConexao.Execute cStringSQL
              End If
              
              
              
              
              .MoveNext
            
        Wend
     End If

End With
If cnConexao.Errors.Count = 0 Then
   cnConexao.CommitTrans
    
Else
   cnConexao.RollbackTrans
End If

cnConexao.Close
Set cnConexao = Nothing

UI_Grid_Precos CHAVEUNICA
Exit Function
kdjfdkjfk:
MsgBox Err.Description
Resume Next
End Function

Private Sub DataGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid4_Click()

End Sub

Private Sub dbcombo1_GotFocus()
 
 
 dbcombo1.BackColor = &HC0FFFF
  
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
   DBCombo1_LostFocus
End If
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo errouxaas

txtFields(8) = IIf(Not IsNumeric(dbcombo1.BoundText), 0, dbcombo1.BoundText)

dbcombo1.BackColor = &H80000005
If IsNumeric(dbcombo1.BoundText) Then
   UI_DataCombo_SubGrupo txtFields(8), Form1.lojaAtual.Recordset!codigo
Else
   Set dbcombo2.RowSource = Nothing
End If
Exit Sub
errouxaas:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo2_GotFocus()
         On Error GoTo KDJKSD
         
         If IsNumeric(txtFields(8)) Then
            Dim cIdCombo As String
            cIdCombo = dbcombo2.BoundText
            
            UI_DataCombo_SubGrupo txtFields(8), Form1.lojaAtual.Recordset!codigo
            
            If Len(Trim(cIdCombo)) > 0 Then
               dbcombo2.BoundText = cIdCombo
            End If
            
         Else
            Set dbcombo2.RowSource = Nothing
         End If
        dbcombo2.BackColor = &HC0FFFF
  

        Exit Sub
KDJKSD:
        MsgBox Err.Description
         
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub DBCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo2_LostFocus()
On Error GoTo errodtsubgrupi
    
 Dim vrDadosSubgrupo As Variant
 If Len(Trim(dbcombo2.BoundText)) > 0 Then
    vrDadosSubgrupo = Split(dbcombo2.BoundText, "|")
    txtFields(10) = IIf(Not IsNumeric(vrDadosSubgrupo(0)), 0, vrDadosSubgrupo(0))
    idsub = vrDadosSubgrupo(1)
 End If
 dbcombo2.BackColor = &H80000005
 
Exit Sub
errodtsubgrupi:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo3_GotFocus()
If Check1.Enabled = True Then
   If Check1.Value = 0 Then
      dbcombo3.Locked = True
   Else
      If tabeladegrades.Recordset.RecordCount > 1 Then
         dbcombo3.Locked = True
      Else
         dbcombo3.Locked = False
      End If
   End If
Else
    If tabeladegrades.Recordset.RecordCount > 1 Then
       dbcombo3.Locked = True
    Else
       dbcombo3.Locked = False
    End If
End If

 
dbcombo3.BackColor = &HC0FFFF
 
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
            SSTab1.Tab = 2
            SSTab4.Tab = 0
            Text3.SetFocus
            KeyAscii = 0
        End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo3_LostFocus()
On Error GoTo errossds

txtFields(12) = IIf(Not IsNumeric(dbcombo3.BoundText), 0, dbcombo3.BoundText)


dbcombo3.BackColor = &H80000005
Exit Sub
errossds:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo4_GotFocus()
DBCombo4.BackColor = &HC0FFFF
  
End Sub

Private Sub DBCombo4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub DBCombo4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo4_LostFocus()
    DBCombo4.BackColor = &H80000005
End Sub

Private Sub dbcombo5_GotFocus()
    dbcombo5.BackColor = &HC0FFFF
End Sub

Private Sub DBCombo5_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Combo1.SetFocus
            End If
End Sub

Private Sub DBCombo5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo6_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo6_LostFocus()
 
dbcombo6.BackColor = &H80000005

End Sub

Private Sub dbcombo7_GotFocus()
If Not VerificarCampoEmPendencia(dbcombo7.DataField) Then
    dbcombo7.BackColor = &HC0FFFF
End If
  
End Sub

Private Sub DBCombo7_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DBCombo4.SetFocus
            End If
            
End Sub

Private Sub DBCombo7_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBCombo7_LostFocus()
On Error GoTo erroicms
             
If IsNumeric(dbcombo7.BoundText) Then
   Text3 = dbcombo7.BoundText
Else
    MsgBox "Aliquota não localizada!!", vbInformation, Me.Caption
End If
If Not VerificarCampoEmPendencia(dbcombo7.DataField) Then
    dbcombo7.BackColor = &H80000005
End If

Exit Sub

erroicms:
    MsgBox Err.Description
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DBGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub
Sub limparValorDigitado()
  dbgAtacadoCor.Columns(1).Value = 0
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dbgAtacadoCor.DataSource
   If rstTmp.AbsolutePosition > 0 Then
      rstTmp.Fields("quantidade").Value = 0
   End If
End Sub

Private Sub dbgAtacadoCor_KeyPress(KeyAscii As Integer)
On Error GoTo skdskdj

If dbgAtacadoCor.Col = 1 And Not IsNumeric(dbgAtacadoCor.Columns(1).Value) Then

   limparValorDigitado
   
   MsgBox "Valor informado inválido", vbInformation
   Exit Sub
End If
If dbgAtacadoCor.Col = 1 And Not dbgAtacadoCor.Columns(1).Value < 0 And dbgAtacadoCor.Columns(1).Value > 99999 Then
  limparValorDigitado
   
   MsgBox "Valor informado inválido ( válido 1-99999 )", vbInformation
End If



Exit Sub
skdskdj:
MsgBox Err.Description
End Sub

Private Sub dbgCodigoAdicionais_OnAddNew()
On Error GoTo kjkdjfk


Exit Sub
kjkdjfk:
MsgBox Err.Description
End Sub

Private Sub dbgEstoqueLojas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skjskdjk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgEstoqueLojas.DataSource
If rstTmp Is Nothing Then Exit Sub
With rstTmp
     If .AbsolutePosition > 0 Then
        If txtChaveunica_GradeProduto <> "" Then
            
            UI_Grid_EstoqueFilial txtChaveunica_GradeProduto, !CODIGOLOJA
            
            
            AtualizarGridMovimentacao CDbl(txtChaveunica_GradeProduto), CDbl(dcFilial.BoundText)
            
        Else
            UI_Grid_EstoqueFilial -1, -1
        End If
     Else
        UI_Grid_EstoqueFilial -1, -1
     End If
End With



Exit Sub
skjskdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcCbsCst_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub dcCbsCst_LostFocus()
On Error GoTo kjdksjdk
 Set dcCsbClass.RowSource = Nothing
 
If dtprod1.Recordset.AbsolutePosition > 0 Then
    If IsNumeric(dcCbsCst.BoundText) Then
        CarregarDataCombo _
        dcCsbClass, _
        ddaoDinnamus.GerarResultSet("select '0' cclasstrib,'<SELECIONE>' DESCRICAO union  select cclasstrib,'[ ' + cclasstrib  +' ] ' +  descricao from cbs_ibs_cst_cclasstrib where cst='" & dcCbsCst.BoundText & "' order by cclasstrib"), _
        "descricao", _
         "cclasstrib", _
        "0", True
    End If
    
    dcCsbClass.BoundText = IIf(IsNull(dtprod1.Recordset!ibs_cbs_cclasstrib), "", dtprod1.Recordset!ibs_cbs_cclasstrib)
 
    
End If

Exit Sub
kjdksjdk:
MsgBox Err.Description
End Sub

Private Sub dcConfins_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SSTab4.Tab = 3
    dcCbsCst.SetFocus
End If
End Sub

Private Sub dcCsbClass_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        
        SSTab1.Tab = 3
        Gradedeprodutos.SetFocus
    End If
End Sub

Private Sub dcCsbClass_LostFocus()
On Error GoTo sdskjdjk
If dtprod1.Recordset.AbsolutePosition > 0 Then


    dtprod1.Recordset!ibs_cbs_cclasstrib = dcCsbClass.BoundText
    dtprod1.Recordset.UpdateBatch adAffectAll
    
End If
Exit Sub
sdskjdjk:
MsgBox Err.Description

End Sub

Private Sub dcFilial_Change()
dbgEstoqueLojas_RowColChange 0, 0
End Sub

Private Sub dcIbsClass_KeyPress(KeyAscii As Integer)

End Sub

Private Sub dcIbsClass_LostFocus()
On Error GoTo sdskjdjk
If dtprod1.Recordset.AbsolutePosition > 0 Then


    dtprod1.Recordset!ibs_cclasstrib = dcIbsClass.BoundText
    dtprod1.Recordset.UpdateBatch adAffectAll
    
End If
Exit Sub
sdskjdjk:
MsgBox Err.Description
End Sub

Private Sub dcIbsCst_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub


Private Sub dcLinha_GotFocus()
      dcLinha.BackColor = &HC0FFFF
End Sub

Private Sub dcLinha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub dcLinha_LostFocus()
On Error GoTo errodtsubgrupi
    
 txtFields(13) = IIf(Not IsNumeric(dcLinha.BoundText), 0, dcLinha.BoundText)

dcLinha.BackColor = &H80000005
   Exit Sub
errodtsubgrupi:
   MsgBox Err.Description


End Sub

Private Sub dcModalidadeCalcBC_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"

End If

End Sub

Private Sub dcModalidadeCalcBC_KeyUp(KeyCode As Integer, Shift As Integer)

    Atalhos KeyCode, Shift

End Sub

Private Sub dcOrigemMercadoria_GotFocus()
dcOrigemMercadoria.BackColor = &HC0FFFF
End Sub

Private Sub dcOrigemMercadoria_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub dcOrigemMercadoria_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub dcOrigemMercadoria_LostFocus()
    
    dcOrigemMercadoria.BackColor = &H80000005
 
End Sub

Private Sub dcPIS_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dcConfins.SetFocus
End If
End Sub

Private Sub dcRegimeTributario_Change()

If IsNumeric(dcRegimeTributario.BoundText) Then
    If dcRegimeTributario.BoundText = "1" Then
        SSTab3.TabEnabled(0) = True
        SSTab3.TabEnabled(1) = False
        SSTab3.Tab = 0
        
    Else
        SSTab3.Tab = 1
        SSTab3.TabEnabled(0) = False
        SSTab3.TabEnabled(1) = True
    End If
End If
End Sub

Private Sub dcRegimeTributario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub dcRegimeTributario_KeyUp(KeyCode As Integer, Shift As Integer)

    Atalhos KeyCode, Shift

End Sub

Private Sub dcRegimeTributario_LostFocus()
On Error GoTo skdjsk
If dtprod1.Recordset.AbsolutePosition > 0 Then
    
    Dim nCodigoRegimeTrib As Integer
    If IsNumeric(dcRegimeTributario.BoundText) Then
       nCodigoRegimeTrib = dcRegimeTributario.BoundText
    Else
        nCodigoRegimeTrib = 1
    End If
    cSituacaoFaturamento = IIf(IsNull(dtprod1.Recordset.Fields("Fiscal_STFaturamento").Value), "00", dtprod1.Recordset.Fields("Fiscal_STFaturamento").Value)
    
    UI_DataCombo_STTributariaFat nCodigoRegimeTrib
    
    dcSTFaturamento.BoundText = cSituacaoFaturamento
    
Else
    dcSTFaturamento.BoundText = ""
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dcSituacaoIPI_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcSituacaoIPI_KeyUp(KeyCode As Integer, Shift As Integer)
   Atalhos KeyCode, Shift
End Sub

Private Sub dcSTFaturamento_Change()
On Error GoTo jdkjk
   If dcRegimeTributario.BoundText <> "1" Then
    If dcSTFaturamento.BoundText = "900" Then
        SSTab3.TabEnabled(0) = True
        SSTab3.TabEnabled(1) = True
        SSTab3.Tab = 0
    Else
        SSTab3.TabEnabled(0) = False
        SSTab3.TabEnabled(1) = True
        SSTab3.Tab = 1
    End If
End If

Exit Sub
jdkjk:
MsgBox Err.Description


End Sub

Private Sub dcSTFaturamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If IsNumeric(dcSTFaturamento.BoundText) Then
       If dcRegimeTributario.BoundText = "1" Then
          SendKeys "{TAB}"
       Else
            If dcSTFaturamento.BoundText = "101" Then
                txtAliquotaSN101.SetFocus
            Else
                SSTab4.Tab = 1
                dcSituacaoIPI.SetFocus
            End If
        End If
    End If

End If
End Sub

Private Sub dcSTFaturamento_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub dcSTFaturamento_LostFocus()

If dcSTFaturamento.BoundText = "101" Then
    
End If

End Sub

Private Sub dcTabelaSubstituta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
    
End Sub

Private Sub dcTipoMovimentacao_Click(Area As Integer)
On Error GoTo dksjdksjk

If tabeladegrades.Recordset.AbsolutePosition > 0 Then
    AtualizarGridMovimentacao tabeladegrades.Recordset.Fields("chaveunica").Value, CDbl(dcFilial.BoundText)
End If



Exit Sub
dksjdksjk:
MsgBox Err.Description
End Sub

Private Sub dcUF_ST_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
 
End If
End Sub

Private Sub dcUF_ST_KeyUp(KeyCode As Integer, Shift As Integer)
 
    Atalhos KeyCode, Shift
 End Sub

Private Sub dcUnidade_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Activate()
On Error GoTo sjksdjk

nRet = VerificaAcesso(Me.Name)

If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If


If Not bIgnorarFormActive Then
          
          
          
            If ddaoDinnamus.GerarResultSet("SELECT 1 FROM TABELADEPRECO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo).RecordCount = 0 Then
               MsgBox "Loja não possui tabela de preço cadastrada, Antes de iniciar o cadastro, é necessário cria-la", vbInformation, "Cadastro de Produtos"
               Unload Me
               Exit Sub
            End If
            If ddaoDinnamus.GerarResultSet("SELECT 1 FROM FILIAL WHERE CodigoLoja=" & Form1.lojaAtual.Recordset!codigo).RecordCount = 0 Then
               MsgBox "Você precisa criar a LOCALIZAÇÃO DO ESTOQUE para iniciar o Cadastro de produtos. Cadastro Apenas em Modo de Consulta", vbInformation, "Cadastro de Produtos"
               
               Exit Sub
            End If
            tabeladegrades.RecordSource = "select * from itensgradeproduto where CODIGO=" & Val(CHAVEUNICA)
            tabeladegrades.Refresh
          
            UI_Form
                        
            If IsNumeric(CHAVEUNICA) Then UI_Grid_Precos (CHAVEUNICA)
                
            
            Text4.SelLength = Len(Text4.Text)
            Text4.SetFocus
            
            If VerificaAcesso("CadProdInat", , True) = 1 Then
                chkAtivar.Enabled = False
            End If
            
            
            Set ddaoDinnamus_cadpadrao = ddaoDinnamus
            
''            VerificarPendencias
Else
    bIgnorarFormActive = False
End If
                
Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next
End Sub
Private Function LimparCamposPendencias() As Boolean
On Error GoTo skdjskj

nbn.BackColor = ColorConstants.vbWhite
nbn.ForeColor = ColorConstants.vbBlack

Text2.BackColor = ColorConstants.vbWhite
Text2.ForeColor = ColorConstants.vbBlack

Text3.BackColor = ColorConstants.vbWhite
Text3.ForeColor = ColorConstants.vbBlack

dbcombo7.BackColor = ColorConstants.vbWhite
dbcombo7.ForeColor = ColorConstants.vbBlack

Set rstPendencias = Nothing

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Function VerificarPendencias() As Boolean
On Error GoTo skdjskj

If rstPendencias.State = 1 Then
     bJaExibiuPendencias = False
    If rstPendencias.RecordCount > 0 Then
       rstPendencias.MoveFirst
       Dim CodigoProduto As Long
       CodigoProduto = rstPendencias.Fields("codigoproduto").Value
       Nome = CodigoProduto
       nome_KeyUp 13, 0
       SSTab1.Tab = 2
       Dim PrimeiroCampo As String
       Dim nTabIndex As Integer
        
       While Not rstPendencias.EOF
            If rstPendencias.Fields("campo").Value = "codigonbn" Then
                nbn.BackColor = ColorConstants.vbRed
                nbn.ForeColor = ColorConstants.vbYellow
                If nbn.TabIndex < nTabIndex Or nTabIndex = 0 Then
                   nTabIndex = nbn.TabIndex
                End If
            ElseIf rstPendencias.Fields("campo").Value = "tributaçãoicms" Then
                Text2.BackColor = ColorConstants.vbRed
                Text2.ForeColor = ColorConstants.vbYellow
                If Text2.TabIndex < nTabIndex Or nTabIndex = 0 Then
                   nTabIndex = Text2.TabIndex
                End If
                
            ElseIf rstPendencias.Fields("campo").Value = "codaliquota" Then
                Text3.BackColor = ColorConstants.vbRed
                Text3.ForeColor = ColorConstants.vbYellow
                If Text3.TabIndex < nTabIndex Or nTabIndex = 0 Then
                   nTabIndex = Text3.TabIndex
                End If
            ElseIf rstPendencias.Fields("campo").Value = "percentualdeicms" Then
                dbcombo7.BackColor = ColorConstants.vbRed
                dbcombo7.ForeColor = ColorConstants.vbYellow
                If dbcombo7.TabIndex < nTabIndex Or nTabIndex = 0 Then
                   nTabIndex = dbcombo7.TabIndex
                End If
            End If
            rstPendencias.MoveNext
       Wend
       
       If nTabIndex = nbn.TabIndex Then
          
          nbn.SetFocus
       ElseIf nTabIndex = Text2.TabIndex Then
            Text2 = ""
            Text2.SetFocus
       ElseIf nTabIndex = Text3.TabIndex Then
            Text3.SetFocus
            Text3 = ""
       ElseIf nTabIndex = dbcombo7.TabIndex Then
               dbcombo7.SetFocus
       End If
    
    End If
End If

bJaExibiuPendencias = True

VerificarPendencias = True

Exit Function
skdjskj:
MsgBox Err.Description
'Resume Next
End Function
Private Sub Form_Load()
On Error GoTo dkjsdkjs


SSTab1.Tab = 0
ddaoDinnamus.AbrirConexaoUniversal True

Exit Sub
dkjsdkjs:
MsgBox Err.Description

End Sub

Function PosicionaNoRegistro(ByVal nTipoDePosicionamento As Integer, ByVal rstRecordset As ADODB.Recordset, ByVal nLoja As Integer, Optional ByVal nPosicaoAtual As Long) As ADODB.Recordset
On Error GoTo dkjsjdsjk
Dim cCampoIDUnico  As String
Dim vQueryBasica  As Variant
Dim cQueryBasica  As String
Dim cNomeTabela As String
vQueryBasica = Split(UCase(rstRecordset.Source), "WHERE")

If UBound(vQueryBasica) > 0 Then
    For i = 0 To rstRecordset.Fields.Count - 1
        For j = 0 To rstRecordset.Fields(i).Properties.Count - 1
            If rstRecordset.Fields(i).Properties(j).Value = True And rstRecordset.Fields(i).Properties(j).Name = "ISAUTOINCREMENT" Then
               cCampoIDUnico = rstRecordset.Fields(i).Name
               cNomeTabela = rstRecordset.Fields(i).Properties(1).Value
               Exit For
            End If
        Next
    Next
     
    If nTipoDePosicionamento = 0 Or nTipoDePosicionamento = 3 Then
        Set rstRecordset = PrimeiroOuUltimoRegistro(cNomeTabela, cCampoIDUnico, nLoja, "FILE NAME=cnxdinnamus.cnx", nTipoDePosicionamento)
    ElseIf nTipoDePosicionamento = 1 Or nTipoDePosicionamento = 2 Then
           Set rstRecordset = AnteriorOuSeguinteRegistro(cNomeTabela, cCampoIDUnico, nLoja, "FILE NAME=cnxdinnamus.cnx", nTipoDePosicionamento, nPosicaoAtual)
    End If
    Set PosicionaNoRegistro = rstRecordset
End If
Exit Function
dkjsjdsjk:
MsgBox Err.Description

End Function
Function PrimeiroOuUltimoRegistro(cNomeTabela As String, cCampoID As String, nLojaAtual As Integer, cStringConexao As String, nTipoPosicionamento As Integer) As ADODB.Recordset
On Error GoTo sdsdskj
        Dim cStringSQL As String
        cStringSQL = "select * from " & cNomeTabela & " where " & cCampoID & " IN (select " & IIf(nTipoPosicionamento = 0, "min", "max") & "(" & cCampoID & ") from " & cNomeTabela & " where loja=" & nLojaAtual & ")"
        
        Dim tmpConexao As New ADODB.Connection
        Dim tmpRecordset As New ADODB.Recordset
        tmpConexao.CursorLocation = adUseClient
         
        tmpConexao.Open cStringConexao
        
        tmpRecordset.Open cStringSQL, tmpConexao, adOpenStatic, adLockOptimistic
                  
        
        
        Set PrimeiroOuUltimoRegistro = tmpRecordset
Exit Function
sdsdskj:
MsgBox Err.Description
Resume Next
End Function

Function AnteriorOuSeguinteRegistro(cNomeTabela As String, cCampoID As String, nLojaAtual As Integer, cStringConexao As String, nTipoPosicionamento As Integer, nPosicaoAtual As Long) As ADODB.Recordset
On Error GoTo sdsdskj
        Dim cStringSQL As String
        cStringSQL = "select * from " & cNomeTabela & " where " & cCampoID & " IN (select " & IIf(nTipoPosicionamento = 1, "max", "min") & "(" & cCampoID & ") from " & cNomeTabela & " where loja=" & nLojaAtual & " and " & cCampoID & IIf(nTipoPosicionamento = 1, "<", ">") & nPosicaoAtual & " )"
        
        Dim tmpConexao As New ADODB.Connection
        Dim tmpRecordset As New ADODB.Recordset
        tmpConexao.CursorLocation = adUseClient
         
        tmpConexao.Open cStringConexao
        
        tmpRecordset.Open cStringSQL, tmpConexao, adOpenStatic, adLockOptimistic
                  
        Set AnteriorOuSeguinteRegistro = tmpRecordset
Exit Function
sdsdskj:
MsgBox Err.Description
Resume Next
End Function


Function ExecutaStringRetornaRecordset(cStringSQL As String) As ADODB.Recordset
        On Error GoTo fkdfkdj
        
        
        Dim tmpConexao As New ADODB.Connection
        Dim tmpRecordset As New ADODB.Recordset
        tmpConexao.CursorLocation = adUseClient
         
        tmpConexao.Open cStringConexao
        
        tmpRecordset.Open cStringSQL, tmpConexao, adOpenStatic, adLockOptimistic
        Set ExecutaStringRetornaRecordset = tmpRecordset
                
        
        
        Exit Function
fkdfkdj:
        MsgBox Err.Description
        Resume Next

End Function

 
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo errograde
If dtprod1.Recordset.AbsolutePosition > 0 Then
   dtprod1.Recordset.CancelUpdate
End If
ddaoDinnamus.FechaConexaoUniversal , True
End
Exit Sub
errograde:
MsgBox Err.Description
End Sub

Private Sub gradedeprodutos_GotFocus()
On Error GoTo errograde
            
    
    Dim nIGChaveUnica As Long
    
    If tabeladegrades.Recordset.AbsolutePosition > 0 Then
       nIGChaveUnica = tabeladegrades.Recordset!CHAVEUNICA
    
    End If
    If tabeladegrades.Recordset.RecordCount > 0 Then
        dtprod1.Recordset.Update
        dtprod1.Recordset.MoveLast
    End If
    
    tabeladegrades.RecordSource = "select * from itensgradeproduto where CODIGO=" & dtprod1.Recordset!CHAVEUNICA & " order by CHAVEUNICA"
    tabeladegrades.Refresh
    
    With tabeladegrades.Recordset
        If .RecordCount = 0 And Check1.Value = 0 And Check2.Value = 0 Then
         .AddNew
         !codigo = dtprod1.Recordset!CHAVEUNICA
         !loja = Form1.lojaAtual.Recordset!codigo
         .Update
         If Check1.Value = 0 And Check2.Value = 0 Then
            cCodBarraInt = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(Str(!CHAVEUNICA))
            cCodBarraInt = cCodBarraInt & Digito13(cCodBarraInt)
            !CodBarraInt = cCodBarraInt
         End If
         .Update
         tabeladegrades.Refresh
        End If
    End With
    
    If nIGChaveUnica > 0 Then
        tabeladegrades.Recordset.Find ("chaveunica=" & nIGChaveUnica)
    End If
    
    
    
Exit Sub
errograde:
MsgBox Err.Description
Resume Next
End Sub


Private Sub gradedeprodutos_HeadClick(ByVal ColIndex As Integer)
On Error GoTo DKFJDKJ
If ColIndex = 2 And tabeladegrades.Recordset.RecordCount > 0 Then
   If MsgBox("Confirma atualização do codigo de barra interno ?", vbYesNo + vbInformation) = vbYes Then
     
       Dim nResp As Integer
       Dim rstTmp As New ADODB.Recordset
       Dim cCodBarraInt As String
       
       nResp = MsgBox("Somente Produto selecionado ?", vbInformation + vbYesNo)
       
       Set rstTmp = ddaoDinnamus.GerarResultSet("select chaveunica from itensgradeproduto where jafeito='S' " & IIf(nResp = vbYes, " and chaveunica=" & tabeladegrades.Recordset!CHAVEUNICA, ""))
       With rstTmp
            If .RecordCount > 0 Then
                While Not .EOF
                          cCodBarraInt = "789" & Repli("0", 9 - Len(Trim(!CHAVEUNICA))) & Trim(Str(!CHAVEUNICA))
                          cCodBarraInt = cCodBarraInt & Digito13(cCodBarraInt)
                          ddaoDinnamus.ExecutaSQL ("update itensgradeproduto set codbarraint='" & cCodBarraInt & "' where chaveunica=" & !CHAVEUNICA)
                          .MoveNext
                Wend
                MsgBox "Atualização realizada com sucesso !!!", vbInformation
            End If
       End With
       tabeladegrades.Refresh
   End If
End If
Exit Sub
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo errorsadsad

If KeyAscii = 13 Then
   
   Sincronismo_AtualizarUltimaModificacao_Produto dtprod1.Recordset.Fields("chaveunica").Value, Form1.lojaAtual.Recordset!codigo, ddaoDinnamus
   
   If UCase(Gradedeprodutos.Columns(Gradedeprodutos.Col).DataField) = "CODBARRAFORN" And tabeladegrades.Recordset.AbsolutePosition > 0 Then
     Dim cCodbarraForn As String
       With tabeladegrades.Recordset
           .MoveNext
           .MovePrevious
       End With
      If IsNull(tabeladegrades.Recordset!codbarraforn) Then
         cCodbarraForn = ""
      Else
         cCodbarraForn = tabeladegrades.Recordset!codbarraforn
      End If
            
      If cCodbarraForn = "" Then Exit Sub
      
      If Right(cCodbarraForn, 1) <> Digito13(Left(cCodbarraForn, 12)) Then
         MsgBox "Dígito verificador incorreto !!!", vbInformation, Me.Caption
         Gradedeprodutos.Columns(Gradedeprodutos.Col).Value = ""
         Exit Sub
      Else
         If ConsultarCodbarraForn_Referencia("codbarraforn", Gradedeprodutos.Columns(Gradedeprodutos.Col).Value, tabeladegrades.Recordset!CHAVEUNICA) Then
            MsgBox "O código de barra já foi utilizado !!!!", vbInformation, Me.Caption
            tabeladegrades.Recordset!codbarraforn = ""
            Gradedeprodutos.Columns(Gradedeprodutos.Col).Value = ""
             With tabeladegrades.Recordset
                  .MoveNext
                  .MovePrevious
             End With
            Exit Sub
         End If
      End If
   ElseIf UCase(Gradedeprodutos.Columns(Gradedeprodutos.Col).DataField) = "REFERENCIA" And tabeladegrades.Recordset.AbsolutePosition > 0 Then
       With tabeladegrades.Recordset
           .MoveNext
           .MovePrevious
       End With
        Dim cReferencia As String
        cReferencia = IIf(IsNull(tabeladegrades.Recordset!Referencia), "", tabeladegrades.Recordset!Referencia)
        If cReferencia = "" Then Exit Sub
        If ConsultarCodbarraForn_Referencia("referencia", Gradedeprodutos.Columns(Gradedeprodutos.Col).Value, tabeladegrades.Recordset!CHAVEUNICA) Then
            MsgBox "A referência já foi utilizada !!!!", vbInformation, Me.Caption
            Gradedeprodutos.Columns(Gradedeprodutos.Col).Value = ""
            Exit Sub
         End If
   End If
   Gradedeprodutos.SelStart = 0
   Gradedeprodutos.SelLength = Len(Trim(Gradedeprodutos.SelText))
   SendKeys "{RIGHT}"
End If
If Gradedeprodutos.Col = 6 Then
   MsgBox "Você precisa realizar " & vbCrLf & vbCrLf & _
   "< <  UMA MOVIMENTAÇÃO DE ESTOQUE (ENTRADA) > >" & vbCrLf & vbCrLf & _
   "Para inserir o saldo inicial do produto" & vbCrLf & vbCrLf & _
   "Qualquer dúvida, entre em contato com o suporte" & vbCrLf & vbCrLf & vbCrLf & _
   "A Dinnamus Tecnologia Agradece sua compreesão", vbInformation, "Procedimento Modificado"
   Gradedeprodutos.Col = 6
   KeyAscii = 0
   SendKeys "{RIGHT}"
   Exit Sub
End If
     

 Exit Sub
 
errorsadsad:
 MsgBox Err.Description
 
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

 
Private Sub gradedeprodutos_OnAddNew()
On Error GoTo errofim
            With tabeladegrades.Recordset
                  !codigo = dtprod1.Recordset!CHAVEUNICA
                  '.Update
                  '.Requery
            End With
            Exit Sub
errofim:
            MsgBox Err.Description
End Sub



Private Sub Gradedeprodutos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
dbgEstoqueLojas_RowColChange 0, 0

End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys "{TAB}"
End If

End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
MaskEdBox1.BackColor = &H80000005
If Not IsDate(MaskEdBox1) Then
   MaskEdBox1 = Date
End If
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
              SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox2_LostFocus()
If Len(Trim(MaskEdBox2)) = 0 Then
       MaskEdBox2 = 0
    End If
End Sub

Private Sub MaskEdBox3_GotFocus()
    MaskEdBox3.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox3_LostFocus()
 
    MaskEdBox3.BackColor = &H80000005
    If Len(Trim(MaskEdBox3)) = 0 Then
       MaskEdBox3 = 0
    End If
End Sub

Private Sub MaskEdBox4_GotFocus()
    
    MaskEdBox4.BackColor = &HC0FFFF

End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               SendKeys "{TAB}"
            End If
End Sub

Private Sub MaskEdBox4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox4_LostFocus()
 
MaskEdBox4.BackColor = &H80000005
If Len(Trim(MaskEdBox4)) = 0 Then
       MaskEdBox4 = 0
End If

End Sub

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
    
End Sub

Private Sub MaskEdBox6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub MaskEdBox7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub MaskEdBox8_GotFocus()
    MaskEdBox8.BackColor = &HC0FFFF
End Sub

Private Sub MaskEdBox8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       SendKeys "{TAB}"
    End If
End Sub

Private Sub MaskEdBox8_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox8_LostFocus()
    MaskEdBox8.BackColor = &H80000005
    If Len(Trim(MaskEdBox8)) = 0 Then
       MaskEdBox8 = 0
    End If
    
End Sub

Private Sub mskAliquota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SSTab1.Tab = 2
    SSTab4.Tab = 0
    Text2.SetFocus
End If

End Sub

Private Sub nbn_GotFocus()
If Not VerificarCampoEmPendencia(nbn.DataField) Then
    nbn.BackColor = &HC0FFFF
End If
End Sub

Private Sub nbn_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub nbn_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub nbn_LostFocus()
If Not VerificarCampoEmPendencia(nbn.DataField) Then
    nbn.BackColor = &H80000005
End If
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erronome
    If KeyCode = 13 And Len(Trim(Nome)) > 0 Then
       With dtprod1.Recordset
            dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE CODIGO=" & Val(Nome) & " and loja =" & Form1.lojaAtual.Recordset!codigo
            dtprod1.Refresh
       End With
     ElseIf KeyCode = vbKeyUp Then
        SendKeys "+{TAB}"
    ElseIf KeyCode = vbKeyDown Then
        SendKeys "{TAB}"
   
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
erronome:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option1_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 0
                 .Update
            End With
End Sub

Private Sub Option1_GotFocus()
  With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 0
                 .Update
            End With
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Option2.SetFocus
            End If
End Sub

Private Sub Option1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option2_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 1
                 .Update
            End With
            
End Sub

Private Sub Option2_GotFocus()
  With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 1
                 .Update
            End With
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
           If KeyAscii = 13 Then
                Option3.SetFocus
            End If
End Sub

Private Sub Option2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub OPTION2_LostFocus()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With
End Sub

Private Sub Option3_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With

End Sub

Private Sub OPTION3_GotFocus()
  With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoicms = 2
                 .Update
            End With
End Sub

Private Sub OPTION3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option4.SetFocus
            End If
End Sub

Private Sub OPTION3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub


Private Sub Option4_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 0
                 .Update
            End With
End Sub

Private Sub OPTION4_GotFocus()
 With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 0
                 .Update
            End With
End Sub

Private Sub OPTION4_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Option5.SetFocus
            End If
End Sub

Private Sub OPTION4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option5_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 1
                 .Update
            End With
End Sub

Private Sub Option5_GotFocus()
 With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 1
                 .Update
            End With
End Sub

Private Sub OPTION5_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option7.SetFocus
            End If
End Sub

Private Sub OPTION5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option7_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 2
                 .Update
            End With
End Sub

Private Sub OPTION7_GotFocus()
 With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 2
                 .Update
            End With
End Sub

Private Sub OPTION7_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Option8.SetFocus
            End If
End Sub

Private Sub OPTION7_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option8_Click()
            With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 3
                .Update
            End With
End Sub

Private Sub OPTION8_GotFocus()
 With datPrimaryRs.Recordset
                 .Edit
                 !tributaçãoipi = 3
                 .Update
            End With
End Sub

Private Sub OPTION8_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbcombo7.SetFocus
            End If
            
End Sub

Private Sub OPTION8_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub


Private Sub nometabelapadrao_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub pipi_GotFocus()
pipi.BackColor = &HC0FFFF
End Sub

Private Sub pipi_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub pipi_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub pipi_LostFocus()
 
pipi.BackColor = &H80000005

End Sub

Private Sub retorno_GotFocus()
        Gradedeprodutos.SetFocus
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo skdjskj
    
        SSTab1.Enabled = True
        If SSTab1.Tab = 4 Then
            DataGrid3.SetFocus
        ElseIf SSTab1.Tab = 5 Then
            DataGrid2.SetFocus
        ElseIf SSTab1.Tab = 3 Then
        If dtprod1.Recordset.AbsolutePosition > 0 Then
            UI_AtivarAtacadoPorCor
            UI_AtualizarGridDescAtacadoCor
                If IsNull(dtprod1.Recordset.Fields("NOME").Value) Then
                    dtprod1.Recordset.Fields("NOME").Value = txtFields(1)
                End If
        End If
        End If
    
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub tabEstoque_Click(PreviousTab As Integer)
On Error GoTo sdkjskj
If tabEstoque.Tab = 1 Then
    If tabeladegrades.Recordset.AbsolutePosition > 0 Then
       AtualizarGridMovimentacao tabeladegrades.Recordset.Fields("chaveunica").Value, CDbl(dcFilial.BoundText)
    End If
End If
Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
        
        Atalhos KeyCode, Shift
End Sub

Private Sub Text1_LostFocus()
    Text1.BackColor = &H80000005
End Sub


Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Text10_KeyUp(KeyCode As Integer, Shift As Integer)
   
    Atalhos KeyCode, Shift
 
End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SSTab1.Tab = 3
    Gradedeprodutos.SetFocus
    Gradedeprodutos.Col = 0
End If
End Sub

Private Sub Text11_KeyUp(KeyCode As Integer, Shift As Integer)
   Atalhos KeyCode, Shift
End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Text12_KeyUp(KeyCode As Integer, Shift As Integer)
   Atalhos KeyCode, Shift
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    SSTab4.Tab = 2
    dcPIS.SetFocus
End If
End Sub

Private Sub Text13_KeyUp(KeyCode As Integer, Shift As Integer)
   Atalhos KeyCode, Shift
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Text2_GotFocus()
If Not VerificarCampoEmPendencia(Text2.DataField) Then
    Text2.BackColor = &HC0FFFF
End If
 
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
  
    Atalhos KeyCode, Shift
End Sub

Private Sub Text2_LostFocus()
If Not VerificarCampoEmPendencia(Text2.DataField) Then
 Text2.BackColor = &H80000005
End If
End Sub

Private Sub Text3_GotFocus()
 Text3.BackColor = &HC0FFFF
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Text3_LostFocus()
Text3.BackColor = &H80000005
End Sub

Private Sub Text4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext4
    If KeyCode = 13 And Len(Trim(Text4)) > 0 Then
       Dim rstTmp As New ADODB.Recordset
       Set rstTmp = ddaoDinnamus.GerarResultSet("SELECT CODIGO FROM ITENSGRADEPRODUTO WHERE CODBARRAFORN ='" & Trim(Text4) & "' and loja =" & Form1.lojaAtual.Recordset!codigo)
       With rstTmp
            If .RecordCount > 0 Then
               .MoveFirst
               nCodigo = !codigo
               dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
               dtprod1.Refresh
            Else
               MsgBox "Codigo de Barra do Fornecedor digitado não encontrado", vbInformation, "Procurar Codigo de Barra"
               Text4 = ""
            End If
       End With
    
    ElseIf KeyCode = vbKeyDown Then
        SendKeys "{TAB}"
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
errotext4:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext5
            
    If KeyCode = 13 And Len(Trim(Text5)) > 0 Then
            Dim rstTmp As New ADODB.Recordset
            Set rstTmp = ddaoDinnamus.GerarResultSet("SELECT CODIGO FROM ITENSGRADEPRODUTO WHERE CODBARRAint ='" & Trim(Text5) & "' and loja=" & Form1.lojaAtual.Recordset!codigo)
            With rstTmp
                If .RecordCount > 0 Then
                    .MoveFirst
                     nCodigo = !codigo
                     dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
                     dtprod1.Refresh
                Else
                     MsgBox "Codigo de Barra Interno digitado não encontrado", vbInformation, "Procurar Codigo de Barra"
                End If
            End With
     ElseIf KeyCode = vbKeyUp Then
        SendKeys "+{TAB}"
    ElseIf KeyCode = vbKeyDown Then
        SendKeys "{TAB}"
    
    Else
        Atalhos KeyCode, Shift
    End If
    
Exit Sub
errotext5:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text6_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext5
            
    If KeyCode = 13 And Len(Trim(Text6)) > 0 Then
            Dim rstTmp As New ADODB.Recordset
            Set rstTmp = ddaoDinnamus.GerarResultSet("SELECT CODIGO FROM ITENSGRADEPRODUTO WHERE referencia ='" & Trim(Text6) & "' and loja=" & Form1.lojaAtual.Recordset!codigo)
            With rstTmp
                If .RecordCount > 0 Then
                    .MoveFirst
                     nCodigo = !codigo
                     dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
                     dtprod1.Refresh
                Else
                     MsgBox "Referencia digitada não encontrada", vbInformation, "Procurar Referencia"
                End If
            End With
      ElseIf KeyCode = vbKeyUp Then
        SendKeys "+{TAB}"
    ElseIf KeyCode = vbKeyDown Then
        SendKeys "{TAB}"
   
    Else
        Atalhos KeyCode, Shift
    End If
            
Exit Sub
errotext5:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Text7_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext7
    
   
If KeyCode = vbKeyUp Then
    SendKeys "+{TAB}"
ElseIf KeyCode > 32 And Len(Trim(Text7)) > 0 Then
   With dtprod1.Recordset
             dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE nome like '" & Text7 & "%' and loja = " & Form1.lojaAtual.Recordset!codigo & " order by nome"
             dtprod1.Refresh
   End With
Else
    Atalhos KeyCode, Shift
End If

Exit Sub
errotext7:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text9_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errotext4
    If KeyCode = 13 And Len(Trim(Text9)) > 0 Then
       Dim rstTmp As New ADODB.Recordset
       Set rstTmp = ddaoDinnamus.GerarResultSet("SELECT IG.CODIGO FROM ITENSGRADEPRODUTO IG INNER JOIN ITENSGRADEPRODUTO_BUSCA_EXTRA IG_BE ON IG.CHAVEUNICA=IG_BE.CODIGO_GRADE  WHERE IG_BE.CODIGO='" & Trim(Text9) & "' and loja =" & Form1.lojaAtual.Recordset!codigo)
       With rstTmp
            If .RecordCount > 0 Then
               .MoveFirst
               nCodigo = !codigo
               dtprod1.RecordSource = "SELECT * FROM CADPRODUTO WHERE chaveunica=" & nCodigo
               dtprod1.Refresh
            Else
               MsgBox "Codigo Adicional digitado não encontrado", vbInformation, "Procurar Codigo Adicional"
               Text4 = ""
            End If
       End With
   ElseIf KeyCode = vbKeyUp Then
        SendKeys "+{TAB}"
    ElseIf KeyCode = vbKeyDown Then
        SendKeys "{TAB}"
   
    Else
        Atalhos KeyCode, Shift
    End If
Exit Sub
errotext4:
MsgBox Err.Description
Resume Next

End Sub



 

Private Sub Timer1_Timer()
On Error GoTo skdjsdkj
If rstPendencias.State = 1 Then
    If rstPendencias.RecordCount > 0 Then
        VerificarPendencias
        'Set rstPendencias = Nothing
        Timer1.Enabled = False
    End If
End If


Exit Sub
skdjsdkj:
MsgBox Err.Description
End Sub

Private Sub txCodBalanca_Change()
On Error GoTo Erro

    

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodBalanca_GotFocus()
pipi.BackColor = &HC0FFFF
End Sub

Private Sub txCodBalanca_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
       Gradedeprodutos.SetFocus
    Else
        If KeyAscii <> 8 And KeyAscii <> vbKeyLeft And KeyAscii <> vbKeyRight And KeyAscii <> vbKeyDelete Then
            If Not Chr(KeyAscii) Like "[0123456789]" Then
               KeyAscii = 0
            End If
        End If
           
        
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodBalanca_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txCodBalanca_LostFocus()
On Error GoTo skdjskjk
If Not IsNumeric(txCodBalanca) Then
    MsgBox "Codigo informado inválido", vbExclamation
    txCodBalanca = txtFields(0)
Else
    If Len(txCodBalanca.Text) > 6 Then
        MsgBox "O código de leitura para balanças deve ter no máximo 6 dígitos.", vbInformation, "DinnamuS - Estoque"
        txCodBalanca.SelLength = Len(txCodBalanca.Text)
        txCodBalanca.SetFocus
    Else
        Dim rstTmp As New ADODB.Recordset
        Set rstTmp = ddaoDinnamus.GerarResultSet("select * from cadproduto where  ltrim(rtrim(ref))<>'0' and ref='" & txCodBalanca & "' and chaveunica<>" & dtprod1.Recordset!CHAVEUNICA)
        If rstTmp.RecordCount > 0 Then
            MsgBox "O codigo de balanca esta sendo utilizado pelo produto " & rstTmp!codigo & " - " & rstTmp!Nome, vbInformation
            txCodBalanca = txtFields(0)
            txCodBalanca_LostFocus
        End If
    End If
End If
pipi.BackColor = &H80000005

Exit Sub
skdjskjk:
MsgBox Err.Description

End Sub

Private Sub btGeraCodBalanca_Click()
On Error GoTo Erro

    txCodBalanca.Text = ""
    If Len(txtFields(0).Text) > 0 Then
        txCodBalanca.Text = Padl(txtFields(0).Text, 6, "0")
        Gradedeprodutos.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btGeraCodBalanca_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txtAliquotaSN101_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtAliquotaSN101_LostFocus()
If Not IsNumeric(txtAliquotaSN101) Then
txtAliquotaSN101 = 0
End If

End Sub

Private Sub txtChaveunica_GradeProduto_Change()
On Error GoTo djshdjsh



If IsNumeric(txtChaveunica_GradeProduto) Then
   If tabeladegrades.Recordset.AbsolutePosition > 0 Then
      
      
      UI_Grid_EstoqueNasLojas tabeladegrades.Recordset!CHAVEUNICA
      Dim rstTmp As ADODB.Recordset
      Set rstTmp = dbgEstoqueLojas.DataSource
      With rstTmp
          If .AbsolutePosition > 0 Then
              UI_Grid_EstoqueFilial tabeladegrades.Recordset!CHAVEUNICA, !CODIGOLOJA
          Else
              UI_Grid_EstoqueFilial -1, -1
          End If
      End With
      
      Dim bControlaLote As Boolean
      bControlaLote = IIf(IsNull(dtprod1.Recordset!lote), False, dtprod1.Recordset!lote)
      UI_Grid_EstoqueLote tabeladegrades.Recordset!CHAVEUNICA, bControlaLote
      UI_Grid_CodigoAdicionais tabeladegrades.Recordset!CHAVEUNICA
   End If
End If

Exit Sub
djshdjsh:
MsgBox Err.Description
End Sub



Private Sub txtCODIF_Change(Index As Integer)

End Sub

Private Sub txtConvenio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"


End If

End Sub

Private Sub txtConvenio_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Function verificarNomeProduto(ChaveUnicaProduto As Long, Nome As String) As Boolean
On Error GoTo skdjskj


Dim rstTmp As New ADODB.Recordset


Set rstTmp = ddaoDinnamus.GerarResultSet("select codigo,nome from cadproduto where ltrim(rtrim(nome)) ='" & Nome & "' and chaveunica <>" & ChaveUnicaProduto)

If rstTmp.RecordCount > 0 Then
   bIgnorarFormActive = True
   Set frmProdutoComNomeIdenticos.rstRepetidos = rstTmp
   frmProdutoComNomeIdenticos.Show 1
   
   If Not frmProdutoComNomeIdenticos.PodeCadastrar Then
       txtFields(1) = ""
       txtFields(4) = ""
       txtFields(1).SetFocus
       
   Else
       bCienteNomeDuplicado = True
       txtFields(4).SetFocus
   End If
   Unload frmProdutoComNomeIdenticos
End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo dkdfjkfd
         
            
            
            If Index = 4 And Len(Trim(txtFields(4))) = 0 Then
                txtFields(4) = txtFields(1)
            End If
            
            txtFields(Index).BackColor = &HC0FFFF
                 
            If Index = 12 Then
                If Check1.Enabled = True Then
                    If Check1.Value = 0 Then
                       txtFields(12).Locked = True
                    Else
                       If tabeladegrades.Recordset.RecordCount > 1 Then
                          txtFields(12).Locked = True
                       Else
                          txtFields(12).Locked = False
                       End If
                    End If
                Else
                    If tabeladegrades.Recordset.RecordCount > 1 Then
                       txtFields(12).Locked = True
                    Else
                       txtFields(12).Locked = False
                    End If
                End If
            End If
            
            
            
       
            
Exit Sub
dkdfjkfd:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo erorsdsjak




If KeyAscii = 13 Then

    SendKeys "{TAB}"

End If



Exit Sub
erorsdsjak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

 
Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo kdjskdjsk

txtFields(Index).BackColor = &HFFFFFF



If Index = 1 Then
    If dtprod1.Recordset.AbsolutePosition > 0 And Len(txtFields(1)) > 0 Then
        
       
        If Trim(UCase(txtFields(1))) <> nomeProdutoAtual Then
           verificarNomeProduto dtprod1.Recordset.Fields("chaveunica").Value, txtFields(1)
           nomeProdutoAtual = txtFields(1)
           Exit Sub
        End If
        
        Exit Sub
    End If
End If

If Index = 8 Or Index = 10 Or Index = 6 Or Index = 12 Or Index = 13 Then
   If Not IsNumeric(txtFields(Index)) Then
      txtFields(Index) = "0"
      Exit Sub
   End If
End If


If Index = 3 Or Index = 5 Or Index = 7 Then
    If Len(Trim(txtFields(Index))) = 0 Then
           txtFields(Index) = 0
            
    End If
End If
If Index = 8 Then
    If IsNumeric(txtFields(8)) Then
        dbcombo1.BoundText = txtFields(8)
        If Len(Trim(dbcombo1)) = 0 Then
           txtFields(8) = ""
           MsgBox "Grupo não localizado !!!", vbInformation, Me.Caption
        End If
    Else
        dbcombo1.BoundText = ""
    End If
ElseIf Index = 12 Then
        If IsNumeric(txtFields(12)) Then
            dbcombo3.BoundText = txtFields(12)
            If Len(Trim(dbcombo3)) = 0 Then
               txtFields(12) = ""
               MsgBox "Grade não localizada !!!", vbInformation, Me.Caption
            End If
        Else
            dbcombo3.BoundText = ""
        End If
ElseIf Index = 6 Then
        If IsNumeric(txtFields(6)) Then
            DataCombo1.BoundText = txtFields(6)
            If Len(Trim(DataCombo1)) = 0 Then
               txtFields(6) = ""
               MsgBox "Fabricante não localizado !!!", vbInformation, Me.Caption
            End If
        Else
            DataCombo1.BoundText = ""
        End If
ElseIf Index = 13 Then
        If IsNumeric(txtFields(13)) Then
            dcLinha.BoundText = txtFields(13)
            If Len(Trim(dcLinha)) = 0 Then
               txtFields(13) = ""
               MsgBox "Linha não localizada !!!", vbInformation, Me.Caption
            End If
        Else
            dcLinha.BoundText = ""
        End If
        
ElseIf Index = 10 Then
       Dim nIdChaveUnicaSubGrupo As Integer
       If IsNumeric(txtFields(8)) And IsNumeric(txtFields(10)) Then
          nIdChaveUnicaSubGrupo = ObterChaveUnicaSubgrupo(txtFields(8), txtFields(10), Form1.lojaAtual.Recordset!codigo)
          If nIdChaveUnicaSubGrupo > 0 Then
             dbcombo2.BoundText = Trim(txtFields(10)) & "|" & Trim(Str(nIdChaveUnicaSubGrupo))
          Else
             MsgBox "Subgrupo não localizado !!!!", vbInformation
             txtFields(10) = "0"
             dbcombo2.BoundText = ""
          End If
       Else
             dbcombo2.BoundText = ""
       End If
       
End If


Exit Sub
kdjskdjsk:
MsgBox Err.Description
End Sub
Function UI_Form() As Boolean
On Error GoTo djskadjsk

If Not UI_DataCombo_Grupo Then Exit Function

If Not UI_DataCombo_SubGrupo(0, Form1.lojaAtual.Recordset!codigo) Then Exit Function

If Not UI_DataCombo_Fabricante(Form1.lojaAtual.Recordset!codigo) Then Exit Function

If Not UI_DataCombo_Linha(Form1.lojaAtual.Recordset!codigo) Then Exit Function
 
If Not UI_DataCombo_Grade(Form1.lojaAtual.Recordset!codigo) Then Exit Function
If Not bJaCarregouCombo Then
    If Not UI_DataCombo_dcRegimeTributario() Then Exit Function
    
    If Not UI_DataCombo_dcTabelaSubstituta() Then Exit Function
    
    If Not UI_DataCombo_dcUnidades() Then Exit Function
    
    If Not UI_DataCombo_ModalidadeDeterCalcBC() Then Exit Function
    
    If Not UI_DataCombo_STTributariaIPI() Then Exit Function
    
    
    If Not UI_DataCombo_OrigemProduto() Then Exit Function
    
    If Not UI_DataCombo_dcUF_ST() Then Exit Function
    
    If Not UI_DataCombo_cbModDetBS_ST() Then Exit Function
    
    If Not UI_DataCombo_dcPIS_COFINS_CST() Then Exit Function
  bJaCarregouCombo = True
End If
If Not iniciar_UI_dcTipoMovimentacao() Then Exit Function

If Not UI_DataCombo_dcTabelaUsamAtacado() Then Exit Function

If Not UI_DataCombo_dcCBS_IBS_CST() Then Exit Function

UI_Form = True

UI_inicializar_Dc_filial

Exit Function
djskadjsk:
MsgBox Err.Description

End Function
Function UI_AtivarAtacadoPorCor() As Boolean
  On Error GoTo sdsddsds
  If dtprod1.Recordset.AbsolutePosition > 0 Then
  
            tabEstoque.TabVisible(2) = _
                IIf(IsNull(Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value), _
                            False, Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value) And _
                Check2.Value
                            
   Else
        tabEstoque.TabVisible(2) = True
   End If
Exit Function
sdsddsds:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcUnidades() As Boolean
On Error GoTo kdjskdjsk

Set dcUnidade.RowSource = ddaoDinnamus.GerarResultSet("select * from cadproduto_unidades")
dcUnidade.ListField = "unidade"
dcUnidade.BoundColumn = "codigo"
dcUnidade.Refresh

UI_DataCombo_dcUnidades = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function


Function UI_DataCombo_dcRegimeTributario() As Boolean
    On Error GoTo kdjskdjsk
Dim nRegimetribLojas As Integer

nRegimetribLojas = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("regimetributario").Value), 0, Form1.lojaAtual.Recordset.Fields("regimetributario").Value)

CarregarDataCombo _
dcRegimeTributario, _
ddaoDinnamus.GerarResultSet("select * from NFE_PROD_RegimeTributacao where codigo=" & IIf(nRegimetribLojas = 3, "1", "2")), _
"nome", _
"codigo", _
"", False



UI_DataCombo_dcRegimeTributario = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcCBS_IBS_CST() As Boolean
On Error GoTo kdjskdjsk
Dim rstCst As New ADODB.Recordset

Set rstCst = ddaoDinnamus.GerarResultSet(" select '0' cst,'<SELECIONE>' DESCRICAO UNION select cst,'[ ' +  cst +' ] ' + descricao descricao from cbs_ibs_cst order by cst ")

CarregarDataCombo _
dcCbsCst, _
rstCst, _
"descricao", _
"cst", _
"0", True



UI_DataCombo_dcCBS_IBS_CST = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcPIS_COFINS_CST() As Boolean
On Error GoTo kdjskdjsk


CarregarDataCombo _
dcPIS, _
ddaoDinnamus.GerarResultSet(" select 0 id,'<SELECIONE>' DESCRICAO UNION select id,'[ ' + cast(id as varchar)+' ] ' + descricao descricao from NFE_PIS_CST  UNION  select 999 id,'[ 999 ] PIS SUBSTITUIÇÃO TRIBUTARIA' DESCRICAO "), _
"descricao", _
"id", _
"0", True


CarregarDataCombo _
dcConfins, _
ddaoDinnamus.GerarResultSet("select 0 id,'<SELECIONE>' DESCRICAO union  select id,'[ ' + cast(id as varchar)+' ] ' + descricao descricao from NFE_COFINS_CST  UNION  select  999 id,' [ 999 ] COFINS SUBSTITUIÇÃO TRIBUTARIA' DESCRICAO"), _
"descricao", _
"id", _
"0", True



UI_DataCombo_dcPIS_COFINS_CST = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcTabelaUsamAtacado() As Boolean
On Error GoTo kdjskdjsk

Set dcTabelaUsamPrecoAtacado.RowSource = ddaoDinnamus.GerarResultSet("SELECT 0 codigo, '<SELECIONA UMA TABELA>'  descricao UNION SELECT -1 codigo, '<TODAS AS TABELAS>'  descricao UNION select CODIGO,DESCRICAO from tabeladepreco where loja =" & Form1.lojaAtual.Recordset!codigo & " order by descricao")
dcTabelaUsamPrecoAtacado.ListField = "descricao"
dcTabelaUsamPrecoAtacado.BoundColumn = "codigo"
dcTabelaUsamPrecoAtacado.Refresh

UI_DataCombo_dcTabelaUsamAtacado = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcTabelaSubstituta() As Boolean
On Error GoTo kdjskdjsk

Set dcTabelaSubstituta.RowSource = ddaoDinnamus.GerarResultSet("SELECT 0 codigo, '<SELECIONA UMA TABELA>'  descricao UNION select CODIGO,DESCRICAO from tabeladepreco where loja =" & Form1.lojaAtual.Recordset!codigo & " order by descricao")
dcTabelaSubstituta.ListField = "descricao"
dcTabelaSubstituta.BoundColumn = "codigo"
dcTabelaSubstituta.Refresh

UI_DataCombo_dcTabelaSubstituta = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_Grupo() As Boolean
On Error GoTo kdjskdjsk

Set dbcombo1.RowSource = ddaoDinnamus.GerarResultSet("select * from grupo where loja =" & Form1.lojaAtual.Recordset!codigo & " order by descricao")
dbcombo1.ListField = "descricao"
dbcombo1.BoundColumn = "codigo"
dbcombo1.Refresh
UI_DataCombo_Grupo = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_SubGrupo(nCodigoGrupo As Integer, nLoja As Integer) As Boolean
On Error GoTo kdjskdjsk

Set dbcombo2.RowSource = ddaoDinnamus.GerarResultSet("select ltrim(rtrim(cast(sg.codigo as varchar)))+'|'+ltrim(rtrim(cast(sg.chaveunica as varchar))) codigo,sg.descricao from subgrupo sg inner join grupo g on g.chaveunica=sg.codgrupo where " & IIf(nCodigoGrupo > 0, "g.codigo=" & nCodigoGrupo & " and ", "") & " g.loja=" & nLoja & " order by sg.descricao")
'Set dbcombo2.RowSource = ddaoDinnamus.GerarResultSet("select sg.codigo,sg.descricao from subgrupo sg inner join grupo g on g.chaveunica=sg.codgrupo where " & IIf(nCodigoGrupo > 0, "g.codigo=" & nCodigoGrupo & " and ", "") & " g.loja=" & nLoja & " order by sg.descricao")

dbcombo2.ListField = "descricao"
dbcombo2.BoundColumn = "codigo"
dbcombo2.Refresh

UI_DataCombo_SubGrupo = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_DataCombo_Linha(nLoja As Integer) As Boolean
On Error GoTo kdjskdjsk

Set dcLinha.RowSource = ddaoDinnamus.GerarResultSet("select * from linha where loja=" & RetornaCodigoLojaMatriz & " ORDER BY DESCRICAO")

dcLinha.ListField = "descricao"
dcLinha.BoundColumn = "codigo"
'dcLinha.Refresh

UI_DataCombo_Linha = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function



Function UI_DataCombo_Fabricante(nLoja As Integer) As Boolean
On Error GoTo kdjskdjsk

Set DataCombo1.RowSource = ddaoDinnamus.GerarResultSet("select * from fabricante where loja=" & RetornaCodigoLojaMatriz & " ORDER BY NOME")

DataCombo1.ListField = "nome"
DataCombo1.BoundColumn = "codigo"
DataCombo1.Refresh

UI_DataCombo_Fabricante = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_DataCombo_Aliquotas() As Boolean
On Error GoTo kdjskdjsk

Set dbcombo7.RowSource = ddaoDinnamus.GerarResultSet("select * from aliquotas")

dbcombo7.ListField = "icms"
dbcombo7.BoundColumn = "codigo"
dbcombo7.Refresh

UI_DataCombo_Aliquotas = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_DataCombo_STTributariaIPI() As Boolean

On Error GoTo kdjskdjsk

Set dcSituacaoIPI.RowSource = ddaoDinnamus.GerarResultSet("select codigo,codigo + ' - ' + nome nome from NFE_PROD_SituacaoIPI")

dcSituacaoIPI.ListField = "nome"
dcSituacaoIPI.BoundColumn = "codigo"
dcSTFaturamento.Refresh

UI_DataCombo_STTributariaIPI = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function


Function UI_DataCombo_STTributariaFat(nCodigoRegimeTributario) As Boolean

On Error GoTo kdjskdjsk

Set dcSTFaturamento.RowSource = ddaoDinnamus.GerarResultSet("select codigo,codigo + ' - ' + nome nome from NFE_PROD_SituacaoTributaria where codigoregimetributario=" & nCodigoRegimeTributario)

dcSTFaturamento.ListField = "nome"
dcSTFaturamento.BoundColumn = "codigo"
dcSTFaturamento.Refresh

UI_DataCombo_STTributariaFat = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_ModalidadeDeterCalcBC() As Boolean

On Error GoTo kdjskdjsk

Set dcModalidadeCalcBC.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from NFE_ModalidadeDetermBCICMS")

dcModalidadeCalcBC.ListField = "nome"
dcModalidadeCalcBC.BoundColumn = "codigo"
dcModalidadeCalcBC.Refresh

UI_DataCombo_ModalidadeDeterCalcBC = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_DataCombo_OrigemProduto() As Boolean

On Error GoTo kdjskdjsk

Set dcOrigemMercadoria.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from NFE_Prod_OrigemProduto")

dcOrigemMercadoria.ListField = "nome"
dcOrigemMercadoria.BoundColumn = "codigo"
dcOrigemMercadoria.Refresh

UI_DataCombo_OrigemProduto = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_DataCombo_cbModDetBS_ST() As Boolean

On Error GoTo kdjskdjsk

Set cbModDetBS_ST.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from NFE_ModalidadeDetermBCICMS_ST")

cbModDetBS_ST.ListField = "nome"
cbModDetBS_ST.BoundColumn = "codigo"
cbModDetBS_ST.Refresh

UI_DataCombo_cbModDetBS_ST = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_dcUF_ST() As Boolean

On Error GoTo kdjskdjsk

Set dcUF_ST.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from cep_uf order by nome")

dcUF_ST.ListField = "nome"
dcUF_ST.BoundColumn = "codigo"
dcUF_ST.Refresh

UI_DataCombo_dcUF_ST = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function

Function UI_DataCombo_Grade(nLoja As Integer) As Boolean

On Error GoTo kdjskdjsk

Set dbcombo3.RowSource = ddaoDinnamus.GerarResultSet("select * from Grade where loja=" & Form1.lojaAtual.Recordset!codigo)

dbcombo3.ListField = "descricao"
dbcombo3.BoundColumn = "codigo"
dbcombo3.Refresh

UI_DataCombo_Grade = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function UI_Grid_Fornecedor(nIdProduto As Long) As Boolean
On Error GoTo skdjsk

Set DataGrid2.DataSource = ddaoDinnamus.GerarResultSet("select  FORNECEPRODUTO.codigo,FORNECEDORES.NOME fornecedor,FORNECEPRODUTO.PRECOCOMPRA ,FORNECEPRODUTO.codigoforn from FORNECEDORES INNER JOIN FORNECEPRODUTO ON FORNECEDORES.IDUNICO = FORNECEPRODUTO.CODIGOFORN where FORNECEPRODUTO.codigo=" & nIdProduto & " order by FORNECEPRODUTO.chaveunica")


UI_Grid_Fornecedor = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function UI_Grid_Precos(nIdProduto As Long) As Boolean
On Error GoTo skdjsk

Set DataGrid3.DataSource = ddaoDinnamus.GerarResultSet( _
"select ig.tamanho,ig.cor , ig.codbarraint ," & _
"    (select  itp.chaveunica " & _
        " from itenstabelapreco itp " & _
        "Where itp.CodigoProduto = ig.CHAVEUNICA And itp.codigo = tp.CHAVEUNICA " & _
    ") chaveunica, " & _
    "tp.chaveunica CodigoTabela,tp.descricao Tabela, " & _
    "(select  itp.precovenda " & _
        "from itenstabelapreco itp " & _
        "Where itp.CodigoProduto = ig.CHAVEUNICA And itp.codigo = tp.CHAVEUNICA " & _
    ") preco " & _
    "from itensgradeproduto ig, tabeladepreco tp " & _
    "Where ig.codigo = " & nIdProduto & _
    "order by   tp.codigo,ig.chaveunica")

UI_Grid_Precos = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function UI_Grid_UnidadesDeVenda(nIdProduto As Long) As Boolean
On Error GoTo skdjsk

Set dbgOpcoesVenda.DataSource = ddaoDinnamus.GerarResultSet("select cuv.id, cu.unidade,cuv.quantidade, cuv.codigobarra from cadproduto_UnidadesVenda cuv inner join cadproduto_unidades cu on cu.codigo=cuv.unidade  WHERE cuv.CodigoProduto=" & nIdProduto)

UI_Grid_UnidadesDeVenda = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function


Function ObterChaveUnicaSubgrupo(nCodigoGrupo As Integer, nCodigoSubGrupo As Integer, nLoja As Integer) As Long
On Error GoTo dskjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = ddaoDinnamus.GerarResultSet("select sg.chaveunica from subgrupo sg inner join grupo g on g.chaveunica=sg.codgrupo where g.codigo= " & nCodigoGrupo & " and sg.codigo=" & nCodigoSubGrupo & " and g.loja=" & nLoja)

With rstTmp
     If .RecordCount > 0 Then
        ObterChaveUnicaSubgrupo = !CHAVEUNICA
     End If
End With
Exit Function
dskjdk:
MsgBox Err.Description
End Function

Function UI_Grid_EstoqueNasLojas(nIdProduto As Long) As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = ddaoDinnamus.GerarResultSet("select l.codigo CodigoLoja, left(l.Nome,20) NomeLoja, sum(EstoqueFilial.Estoque) Estoque from EstoqueFilial " & _
                                                "inner join filial on Filial.CodigoFilial=EstoqueFilial.CodigoFilial inner join lojas l on l.codigo=filial.codigoloja " & _
                                                " where EstoqueFilial.codigoproduto =" & nIdProduto & " group  by l.codigo,l.nome")
Set dbgEstoqueLojas.DataSource = rstTmp

If rstTmp.AbsolutePosition > 0 Then
    UI_Grid_EstoqueFilial tabeladegrades.Recordset!CHAVEUNICA, rstTmp.Fields("codigoloja").Value
Else
    UI_Grid_EstoqueFilial -1, -1
End If

UI_Grid_EstoqueNasLojas = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function


Function UI_Grid_EstoqueFilial(nIdProduto As Long, nCodigoLoja As Integer) As Boolean
On Error GoTo skdjskj
Set dbgEstoqueFilial.DataSource = ddaoDinnamus.GerarResultSet("select Filial.NomeFilial,EstoqueFilial.Estoque from EstoqueFilial " & _
                                                "inner join filial on Filial.CodigoFilial=EstoqueFilial.CodigoFilial" & _
                                                " where EstoqueFilial.codigoproduto =" & nIdProduto & " and EstoqueFilial.CodigoLoja=" & nCodigoLoja)

UI_Grid_EstoqueFilial = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function UI_Grid_CodigoAdicionais(nIG_Chaveunica As Long) As Boolean
On Error GoTo skdjskjd

Set dbgCodigoAdicionais.DataSource = ddaoDinnamus.GerarResultSet("select ig_be.id,isnull(ig_bed.descricao,ig_be.nomecodigo) descricao,ig_be.Codigo,ig_be.CodigoDescBuscaExtra from itensgradeproduto_busca_extra ig_be left outer join itensgradeproduto_busca_extra_descricao ig_bed on ig_be.CodigoDescBuscaExtra=ig_bed.CodigoDescBuscaExtra where codigo_grade=" & nIG_Chaveunica)


UI_Grid_CodigoAdicionais = True

Exit Function
skdjskjd:
MsgBox Err.Description

End Function
Function UI_Grid_EstoquePorLote(nIdProduto As Long) As Boolean
On Error GoTo skdjskj
Set dbgEstoqueFilial.DataSource = ddaoDinnamus.GerarResultSet("select Filial.NomeFilial,EstoqueFilial.Estoque from EstoqueFilial " & _
                                                "inner join filial on Filial.CodigoFilial=EstoqueFilial.CodigoFilial" & _
                                                " where EstoqueFilial.codigoproduto =" & nIdProduto)

UI_Grid_EstoquePorLote = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function UI_Grid_EstoqueLote(nIdProduto As Long, bControlaLote As Boolean) As Boolean
On Error GoTo kdjskj

If bControlaLote Then
   Set dbgDetalhesLote.DataSource = ddaoDinnamus.GerarResultSet("select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
       "inner join fabricante fb on lt.Fabricante=fb.codigo " & _
       "inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIdProduto)
Else
   Set dbgDetalhesLote.DataSource = Nothing
   dbgDetalhesLote.ReBind
End If

UI_Grid_EstoqueLote = True

Exit Function
kdjskj:
MsgBox Err.Description
End Function

Function ConsultarCodbarraForn_Referencia(cCampo As String, cBusca As String, nIdProduto As Long) As Boolean
On Error GoTo sdsjhdjs

If ddaoDinnamus.GerarResultSet("select 1 from itensgradeproduto where " & cCampo & "='" & cBusca & "' and chaveunica <>" & nIdProduto).RecordCount > 0 Then
   ConsultarCodbarraForn_Referencia = True
End If

Exit Function
sdsjhdjs:
MsgBox Err.Description

End Function
Function InserirProduto(Optional bIncluirProdutoAtivado As Boolean) As Long
On Error GoTo djkdjksaajd
Dim cStringSQL As String
Dim nCodigo As Double


nCodigo = GerarNovoCodigoTabela(ddaoDinnamus.GetObjetoConexao.ConnectionString, "cadproduto", False)

'cStringSQL = "select case when max(codigo) is null then 0 else max(codigo) end Codigo from cadproduto with (updlock) where loja=" & Form1.lojaAtual.Recordset!codigo

'nCodigo = ddaoDinnamus.GerarResultSet(cStringSQL)!codigo
 
cStringSQL = "insert into cadproduto(codigo,loja,datacad,margemdelucro,minimo,maximo,bloqueado,francionado,comissaoadicional,ultimopreco,grade,feito,cor,lote,cambio,ativado,tributaçãoicms,Percentualdeicms,regimetributario,Fiscal_STFaturamento,modalidade_determina_bc,CODIGONBN,   aliquota_icms_st, perc_reducao_bc_st, uf_icms_st, modalidade_determina_bc_st,perc_margem_valor_adic_st,vBCSTRet,vICMSSTRet,preco_decimais,pis_cst,cofins_cst,origemdoproduto,desc_atacado_cor,ibs_cbs_cst,ibs_cbs_cclasstrib) values (" & _
            nCodigo & "," & Form1.lojaAtual.Recordset!codigo & ",'" & Format(Date, "mm/dd/yy") & "',0,0,0,0,0,0,0,0,0,0,0,0," & IIf(bIncluirProdutoAtivado, "1", "0") & ",'1',19,1,'00',1,'95063200', 0, 0, 0, 0,0,0,0,2,0,0,'0',0,'000','000001')"

If Not ddaoDinnamus.ExecutaSQL(cStringSQL) Then Exit Function

InserirProduto = nCodigo

Exit Function
djkdjksaajd:
MsgBox Err.Description
End Function

Public Function AcessarExternamenteDaoDinnamus() As DAO_DinnamuS.conexao
On Error GoTo jdkfjdk

If ddaoDinnamus.GetObjetoConexao.State = 0 Then
   ddaoDinnamus.AbrirConexaoUniversal True
End If

Set AcessarExternamenteDaoDinnamus = ddaoDinnamus

Exit Function
jdkfjdk:

End Function


Function ExcluirProduto(nCodigoProduto As Long, nLoja As Integer) As Boolean
On Error GoTo kdfkjdk


ExcluirProduto = ddaoDinnamus.ExecutaSQL("delete from cadproduto where codigo=" & nCodigoProduto & " and loja=" & nLoja)


Exit Function
kdfkjdk:
MsgBox Err.Description
End Function

Private Sub txtICMSSTret_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SSTab4.Tab = 1
   dcSituacaoIPI.SetFocus
End If
End Sub

Private Sub txtICMSSTret_KeyUp(KeyCode As Integer, Shift As Integer)

   Atalhos KeyCode, Shift

End Sub

Private Sub txtICMSSTret_LostFocus()
If Not IsNumeric(txtICMSSTret) Then
     txtICMSSTret = 0
End If
End Sub

Private Sub txtPercAliq_ICMS_ST_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If

End Sub

Private Sub txtPercAliq_ICMS_ST_KeyUp(KeyCode As Integer, Shift As Integer)
 
    Atalhos KeyCode, Shift
 
End Sub

Private Sub txtPercAliq_ICMS_ST_LostFocus()
If Not IsNumeric(txtPercAliq_ICMS_ST) Then
    txtPercAliq_ICMS_ST = "0"
End If
End Sub

Private Sub txtPercMargAdic_ST_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
 End If
End Sub

Private Sub txtPercMargAdic_ST_KeyUp(KeyCode As Integer, Shift As Integer)
 
    Atalhos KeyCode, Shift
 End Sub

Private Sub txtPercMargAdic_ST_LostFocus()
If Not IsNumeric(txtPercMargAdic_ST) Then
    txtPercMargAdic_ST = "0"
End If
End Sub

Private Sub txtPercRedBaseCalc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtPercRedBaseCalc_KeyUp(KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub txtPercRedBaseCalc_LostFocus()
If Not IsNumeric(txtPercRedBaseCalc) Then
  txtPercRedBaseCalc = "0"
End If
End Sub

Private Sub txtPercRedBC_ST_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
 
End If
End Sub

Private Sub txtPercRedBC_ST_KeyUp(KeyCode As Integer, Shift As Integer)
  
    Atalhos KeyCode, Shift
 End Sub

Private Sub txtPercRedBC_ST_LostFocus()
If Not IsNumeric(txtPercRedBC_ST) Then
    txtPercRedBC_ST = "0"
End If

End Sub

Private Sub txtQt_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtQtUsarTabela_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtValorBCICMSRetAnt_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtValorBCICMSRetAnt_KeyUp(KeyCode As Integer, Shift As Integer)
   Atalhos KeyCode, Shift
End Sub

Private Sub txtValorBCICMSRetAnt_LostFocus()
If Not IsNumeric(txtValorBCICMSRetAnt) Then
   txtValorBCICMSRetAnt = 0
End If
End Sub

Private Sub txtValorCred101_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SSTab4.Tab = 1
   dcSituacaoIPI.SetFocus
End If

End Sub

Private Sub txtValorCred101_LostFocus()
If Not IsNumeric(txtValorCred101) Then
txtValorCred101 = 0
End If
End Sub

Function AtualizarGridMovimentacao(nIG_Chaveunica As Long, CodigoFilial As Integer)
On Error GoTo skdjskjd

If tabEstoque.Tab = 1 Then
    Dim nCodigoMov As Integer
    nCodigoMov = dcTipoMovimentacao.BoundText
    
    Set dbgMovimentacao.DataSource = ddaoDinnamus.GerarResultSet("select dme.nomemov,dme.tipomov,dme.data,ime.quantidade from dadosmoviestoque dme inner join itensmovestoque ime on dme.codigo=ime.codigo where dme.feito='S' and ime.codprod=" & nIG_Chaveunica & IIf(nCodigoMov > 0, " and dme.codmov=" & nCodigoMov, "") & " and dme.codigofilial=" & CodigoFilial & " order by dme.data desc,ime.chaveunica desc")
Else
    Set dbgMovimentacao.DataSource = Nothing
    
End If

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Function iniciar_UI_dcTipoMovimentacao() As Boolean
On Error GoTo skdjskjd

dcTipoMovimentacao.BoundColumn = "codigo"
dcTipoMovimentacao.ListField = "descricao"

Set dcTipoMovimentacao.RowSource = ddaoDinnamus.GerarResultSet("select 0 codigo, '<< EXIBIR TUDO >>' descricao union select codigo,descricao from tipomovestoque ")

dcTipoMovimentacao.BoundText = 0

iniciar_UI_dcTipoMovimentacao = True
Exit Function
skdjskjd:
MsgBox Err.Description

End Function


Function VerificarCampoEmPendencia(nomecampo As String) As Boolean
On Error GoTo sdkjskdj

If rstPendencias.State = 1 Then
   If rstPendencias.RecordCount > 0 Then
      rstPendencias.MoveFirst
      rstPendencias.Find "campo='" & nomecampo & "'"
      VerificarCampoEmPendencia = Not rstPendencias.EOF
      Exit Function
   End If
End If

VerificarCampoEmPendencia = False

Exit Function
sdkjskdj:
MsgBox Err.Description
End Function


Function UI_inicializar_Dc_filial() As Boolean
On erroro GoTo SKDJSJK
Dim rstTmp As ADODB.Recordset

Set rstTmp = ddaoDinnamus.GerarResultSet("select * from filial order by codigofilial")

Set dcFilial.RowSource = rstTmp
dcFilial.BoundText = "codigofilial"
dcFilial.ListField = "nomefilial"

If rstTmp.RecordCount > 0 Then
    rstTmp.MoveFirst
    dcFilial.BoundText = rstTmp.Fields("codigofilial").Value
End If


UI_inicializar_Dc_filial = True


Exit Function
SKDJSJK:
MsgBox Err.Description
End Function
