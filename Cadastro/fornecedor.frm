VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form fornecedores 
   Caption         =   "Cadastro de Fornecedores"
   ClientHeight    =   6645
   ClientLeft      =   60
   ClientTop       =   930
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6645
   ScaleWidth      =   11715
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox PROCURAR 
      Height          =   285
      Left            =   3960
      TabIndex        =   1
      Top             =   2280
      Width           =   3135
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "fornecedor.frx":0000
      Height          =   2100
      Left            =   180
      TabIndex        =   0
      Top             =   15
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   3704
      _Version        =   393216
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
         DataField       =   "NOME"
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
         DataField       =   "ENDERECO"
         Caption         =   "Endereço"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3495,118
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   3435,024
         EndProperty
         BeginProperty Column03 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   600
      Left            =   210
      Top             =   2160
      Width           =   2715
      _ExtentX        =   4789
      _ExtentY        =   1058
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
      RecordSource    =   "select * from fornecedores where codigo=null"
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
   Begin VB.CommandButton Command1 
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
      Height          =   765
      Index           =   4
      Left            =   10425
      Picture         =   "fornecedor.frx":0014
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   2925
      Width           =   1260
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir -F5"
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
      Height          =   765
      Index           =   3
      Left            =   10425
      Picture         =   "fornecedor.frx":0116
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   4335
      Width           =   1260
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Gravar F3"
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
      Index           =   2
      Left            =   10440
      Picture         =   "fornecedor.frx":0218
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   1545
      Width           =   1260
   End
   Begin VB.CommandButton Command1 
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
      Height          =   765
      Index           =   1
      Left            =   10425
      Picture         =   "fornecedor.frx":031A
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   5745
      Width           =   1260
   End
   Begin VB.CommandButton Command1 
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
      Height          =   765
      Index           =   0
      Left            =   10425
      Picture         =   "fornecedor.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   120
      Width           =   1260
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3765
      Left            =   60
      TabIndex        =   27
      Top             =   2805
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   6641
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Geral"
      TabPicture(0)   =   "fornecedor.frx":085E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblLabels(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblLabels(1)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblLabels(2)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblLabels(4)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblLabels(5)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "lblLabels(6)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblLabels(7)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "lblLabels(8)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "lblLabels(9)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "lblLabels(15)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "CPF(17)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "CPF(0)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "lblLabels(10)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "lblLabels(11)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Frame1"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "txtFields(0)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "txtFields(1)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "txtFields(2)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "txtFields(3)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtFields(4)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "txtFields(5)"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtFields(6)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtFields(7)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtFields(8)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtFields(9)"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtFields(14)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Check1"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtFields(16)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtFields(15)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtFields(11)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).ControlCount=   30
      TabCaption(1)   =   "Observações"
      TabPicture(1)   =   "fornecedor.frx":087A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).Control(1)=   "Frame3"
      Tab(1).Control(2)=   "Frame2"
      Tab(1).ControlCount=   3
      Begin VB.Frame Frame4 
         Height          =   1035
         Left            =   -69795
         TabIndex        =   60
         Top             =   2505
         Width           =   4515
         Begin VB.TextBox txtFields 
            DataField       =   "homepage"
            DataSource      =   "Data1"
            Height          =   315
            Index           =   25
            Left            =   945
            TabIndex        =   25
            Top             =   540
            Width           =   3435
         End
         Begin VB.TextBox txtFields 
            DataField       =   "email"
            DataSource      =   "Data1"
            Height          =   315
            Index           =   24
            Left            =   735
            TabIndex        =   24
            Top             =   180
            Width           =   3660
         End
         Begin VB.Label lblLabels 
            Caption         =   "Home-Page"
            Height          =   255
            Index           =   12
            Left            =   75
            TabIndex        =   62
            Top             =   585
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Email"
            Height          =   255
            Index           =   3
            Left            =   90
            TabIndex        =   61
            Top             =   225
            Width           =   1815
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fantasia"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   11
         Left            =   2520
         TabIndex        =   5
         Top             =   1125
         Width           =   7365
      End
      Begin VB.Frame Frame3 
         Caption         =   "OBS"
         Height          =   1035
         Left            =   -74745
         TabIndex        =   58
         Top             =   2505
         Width           =   4920
         Begin VB.TextBox txtFields 
            DataField       =   "obs"
            DataSource      =   "Data1"
            Height          =   720
            Index           =   23
            Left            =   75
            TabIndex        =   26
            Top             =   225
            Width           =   4755
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CPF"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   15
         Left            =   5445
         TabIndex        =   16
         Top             =   3195
         Width           =   2340
      End
      Begin VB.Frame Frame2 
         Caption         =   "Contatos do Fornecedor"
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
         Left            =   -74760
         TabIndex        =   46
         Top             =   510
         Width           =   9480
         Begin VB.TextBox txtFields 
            DataField       =   "REFER1"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   17
            Left            =   195
            TabIndex        =   18
            Top             =   465
            Width           =   5745
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER1"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   18
            Left            =   5985
            TabIndex        =   19
            Top             =   480
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER2"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   19
            Left            =   210
            TabIndex        =   20
            Top             =   960
            Width           =   5775
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER2"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   20
            Left            =   6000
            TabIndex        =   21
            Top             =   960
            Width           =   3375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "REFER3"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   21
            Left            =   195
            TabIndex        =   22
            Top             =   1485
            Width           =   5760
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONER3"
            DataSource      =   "Data1"
            Height          =   285
            Index           =   22
            Left            =   5985
            TabIndex        =   23
            Top             =   1485
            Width           =   3375
         End
         Begin VB.Label lblLabels 
            Caption         =   "Nome:"
            Height          =   255
            Index           =   14
            Left            =   210
            TabIndex        =   52
            Top             =   285
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone"
            Height          =   255
            Index           =   17
            Left            =   5985
            TabIndex        =   51
            Top             =   270
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Nome:"
            Height          =   255
            Index           =   18
            Left            =   180
            TabIndex        =   50
            Top             =   765
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone:"
            Height          =   255
            Index           =   19
            Left            =   6000
            TabIndex        =   49
            Top             =   780
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Nome:"
            Height          =   255
            Index           =   20
            Left            =   210
            TabIndex        =   48
            Top             =   1260
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Fone:"
            Height          =   255
            Index           =   21
            Left            =   6000
            TabIndex        =   47
            Top             =   1245
            Width           =   1815
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "rg"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   16
         Left            =   7830
         TabIndex        =   17
         Top             =   3195
         Width           =   1950
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Bloqueio Fornecedor"
         DataField       =   "BLOQUEIO"
         DataSource      =   "Data1"
         Height          =   360
         Left            =   360
         TabIndex        =   14
         Top             =   3135
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "MOTIVO"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   14
         Left            =   2055
         TabIndex        =   15
         Top             =   3195
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "celular"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   9
         Left            =   3480
         TabIndex        =   13
         Top             =   2655
         Width           =   1575
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone2"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   8
         Left            =   1905
         TabIndex        =   12
         Top             =   2655
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "fone1"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   7
         Left            =   360
         TabIndex        =   11
         Top             =   2655
         Width           =   1545
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cep"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   6
         Left            =   6300
         TabIndex        =   10
         Top             =   2130
         Width           =   1725
      End
      Begin VB.TextBox txtFields 
         DataField       =   "uf"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   5
         Left            =   5715
         TabIndex        =   9
         Top             =   2130
         Width           =   570
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cidade"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   4
         Left            =   3780
         TabIndex        =   8
         Top             =   2130
         Width           =   1935
      End
      Begin VB.TextBox txtFields 
         DataField       =   "bairro"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   3
         Left            =   390
         TabIndex        =   7
         Top             =   2130
         Width           =   3375
      End
      Begin VB.TextBox txtFields 
         DataField       =   "endereco"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   2
         Left            =   2490
         TabIndex        =   6
         Top             =   1635
         Width           =   7380
      End
      Begin VB.TextBox txtFields 
         DataField       =   "NOME"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   1
         Left            =   3555
         TabIndex        =   4
         Top             =   615
         Width           =   6330
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CODIGO"
         DataSource      =   "Data1"
         Height          =   285
         Index           =   0
         Left            =   2505
         Locked          =   -1  'True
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
         Height          =   1425
         Left            =   375
         TabIndex        =   33
         Top             =   420
         Width           =   2055
         Begin VB.TextBox Text1 
            DataField       =   "tipo"
            DataSource      =   "data1"
            Height          =   300
            Left            =   210
            TabIndex        =   2
            Top             =   495
            Width           =   435
         End
         Begin VB.Label Label2 
            Caption         =   "&Juridica"
            Height          =   330
            Left            =   795
            TabIndex        =   55
            Top             =   840
            Width           =   1080
         End
         Begin VB.Label Label1 
            Caption         =   "&Fisica"
            Height          =   330
            Left            =   825
            TabIndex        =   54
            Top             =   390
            Width           =   1140
         End
      End
      Begin VB.Label lblLabels 
         Caption         =   "Nome de Fantasia:"
         Height          =   255
         Index           =   11
         Left            =   2505
         TabIndex        =   59
         Top             =   915
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Bairro:"
         Height          =   255
         Index           =   10
         Left            =   405
         TabIndex        =   53
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label CPF 
         Caption         =   "R.G./I.E."
         Height          =   255
         Index           =   0
         Left            =   7875
         TabIndex        =   45
         Top             =   2985
         Width           =   1170
      End
      Begin VB.Label CPF 
         Caption         =   "C.P.F./C.N.P.J."
         Height          =   255
         Index           =   17
         Left            =   5445
         TabIndex        =   44
         Top             =   2955
         Width           =   1140
      End
      Begin VB.Label lblLabels 
         Caption         =   "Motivo Bloqueio:"
         Height          =   255
         Index           =   15
         Left            =   2070
         TabIndex        =   43
         Top             =   3015
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Celular:"
         Height          =   255
         Index           =   9
         Left            =   3450
         TabIndex        =   42
         Top             =   2475
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Fone2:"
         Height          =   255
         Index           =   8
         Left            =   1935
         TabIndex        =   41
         Top             =   2460
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Fone1:"
         Height          =   255
         Index           =   7
         Left            =   405
         TabIndex        =   40
         Top             =   2445
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Cep:"
         Height          =   255
         Index           =   6
         Left            =   6285
         TabIndex        =   39
         Top             =   1905
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "UF:"
         Height          =   255
         Index           =   5
         Left            =   5715
         TabIndex        =   38
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Cidade:"
         Height          =   255
         Index           =   4
         Left            =   3765
         TabIndex        =   37
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Endereco:"
         Height          =   255
         Index           =   2
         Left            =   2490
         TabIndex        =   36
         Top             =   1440
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Nome:"
         Height          =   255
         Index           =   1
         Left            =   3570
         TabIndex        =   35
         Top             =   405
         Width           =   1815
      End
      Begin VB.Label lblLabels 
         Caption         =   "Codigo:"
         Height          =   255
         Index           =   0
         Left            =   2505
         TabIndex        =   34
         Top             =   390
         Width           =   1815
      End
   End
   Begin VB.TextBox codconsulta 
      Height          =   285
      Left            =   900
      TabIndex        =   57
      Top             =   780
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.Label Label3 
      Caption         =   "Fornecedor"
      Height          =   255
      Left            =   3000
      TabIndex        =   56
      Top             =   2280
      Width           =   975
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   7725
      Left            =   10350
      Top             =   -75
      Width           =   1740
   End
End
Attribute VB_Name = "fornecedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ddaoforn As New DAO_DinnamuS.conexao

Private Sub FRM_0002F9(KeyAscii As Integer)
         If KeyAscii = 13 Then
            SendKeys vbKeyTab
         End If
End Sub


Private Sub Check1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(14).SetFocus
            End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(12).SetFocus
            End If
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(23).SetFocus
            End If
            
End Sub

Private Sub Command1_Click(Index As Integer)
On Error GoTo EROOROR

 If Index = 0 Then
    data1.RecordSource = "select max(codigo) as expr1 from fornecedores WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
    data1.Refresh
    data1.Recordset.MoveLast
    nCodfor = IIf(IsNull(data1.Recordset!EXPR1), 0, data1.Recordset!EXPR1) + 1
    data1.RecordSource = "select * from fornecedores where codigo=null"
    data1.Refresh
    
 End If
With data1.Recordset
Select Case Index
       Case 0
           .AddNew
            !codigo = nCodfor
            !loja = Form1.lojaAtual.Recordset!codigo
            !NASC = Date
            !NASCONJUGE = Date
            .Update
            
            Text1.SetFocus
            
            
       Case 2
              
              .Update
              .MoveLast
              'Data1.Refresh
            
       Case 1
            Unload Me
       Case 4
            If Len(Trim(txtFields(0))) > 0 Then
                nRet = MsgBox("Confirma a exclusão do cadastro ?", vbYesNo, "Clientes")
                If nRet = 6 Then
                    If VerificaFornecedor(txtFields(0)) Then
                        If .AbsolutePosition > 0 Then
                             .Delete
                            .MoveNext
                        End If
                    End If
                End If
            End If
            

End Select
End With
Exit Sub
EROOROR:
MsgBox Err.Description
End Sub
Private Function VerificaFornecedor(CodigoForn As Integer) As Boolean
On Error GoTo skdjskj

If ddaoforn.GerarResultSet("select 1 from cadproduto c inner join forneceproduto fp on c.chaveunica=fp.codigo  inner join fornecedores f on fp.codigoforn=f.idunico  where f.codigo=" & CodigoForn & " and c.loja=" & Form1.lojaAtual.Recordset!codigo).RecordCount > 0 Then
   MsgBox "O produto está sendo utilizado em algum produto. Operação não autorizada", vbExclamation, "Excluir Fornecedor"
   Exit Function
End If

If ddaoforn.GerarResultSet("select 1 from dadosped where codcliente='" & CodigoForn & "' and loja=" & Form1.lojaAtual.Recordset!codigo).RecordCount > 0 Then
   MsgBox "O produto está sendo utilizado em algum nota de entrada. Operação não autorizada", vbExclamation, "Excluir Fornecedor"
   Exit Function
End If

VerificaFornecedor = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function
 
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

Private Sub CPNJ_Click(Index As Integer)

End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
            If data1.Recordset.AbsolutePosition + 1 > 0 Then
            If data1.Recordset!tipo = True Then
               Option1.Value = True
            Else
               Option2.Value = True
            End If
            End If
            
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If



            If Val(codconsulta) <> 0 Then
               data1.RecordSource = "select * from fornecedores where codigo=" & codconsulta
               data1.Refresh
            Else
               Command1(0).SetFocus
            End If
            Command1(0).SetFocus
End Sub

Private Sub MaskEdBox1_GotFocus()
             
             
            If Text1 = "F" Then
               MaskEdBox1.Mask = "999.999.999-99"
            Else
               MaskEdBox1.Mask = "99.999.999/9999-99"
            End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(16).SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()

            MaskEdBox1.Mask = ""
              cDigito = ValidaCpf(Replace(Replace(Replace(Left(Trim(MaskEdBox1), Len(MaskEdBox1) - 2), ".", ""), "/", ""), "-", ""))
                    If Len(Trim(cDigito)) = 1 Then cDigito = cDigito & "0"
                    If cDigito <> Right(Trim(MaskEdBox1), 2) Then
                       MsgBox "CPF Invalido !!!!", vbInformation
                    End If
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.Mask = "99/99/99"
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Check1.SetFocus
            End If
End Sub

Private Sub MaskEdBox2_LostFocus()
    MaskEdBox2.Mask = ""
End Sub

Private Sub Option1_Click()
           
        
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

Private Sub Form_Load()
ddaoforn.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
ddaoforn.FechaConexaoUniversal False, True
End Sub

Private Sub procurar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjdsk

If KeyCode >= 32 Then
   With data1.Recordset
        data1.RecordSource = "select * from fornecedores where nome like '" & PROCURAR & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
        data1.Refresh
        
   End With
End If



Exit Sub
skjdsk:
MsgBox Err.Description

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(1).SetFocus
End If
If KeyAscii >= 32 Then
   KeyAscii = asc(UCase(Chr(KeyAscii)))
   Exit Sub
End If
End Sub

Private Sub Text2_Change()

End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo JKDJKFDKJ

            
            If KeyAscii >= 32 Then
               KeyAscii = asc(UCase(Chr(KeyAscii)))
               Exit Sub
            End If
            If KeyAscii = 13 Then
            Select Case Index
                   Case 0, 2, 3, 4, 5, 6, 7, 8
                        txtFields(Index + 1).SetFocus
                        
                   Case 1
                        txtFields(11).SetFocus
                   Case 11
                        txtFields(2).SetFocus
                   Case 9
                        Check1.SetFocus
                   Case 12
                        MaskEdBox2.SetFocus
                   Case 14
                        txtFields(15).SetFocus
                   Case 15, 17, 18, 19, 20, 21, 22, 23, 24
                        If Index = 15 Then
                           If UCase(Trim(Text1)) = "F" Then
                              If Len(Trim(txtFields(15))) < 9 Then
                                 MsgBox "CPF inconsistente !!!!!!!", vbInformation
                              ElseIf Len(Trim(txtFields(15))) = 9 Then
                                     cDigito = ValidaCpf(txtFields(15))
                                     txtFields(15) = txtFields(15) & "-" & cDigito
                              End If
                           Else
                               If Len(Trim(txtFields(15))) = 12 Then
                                  cDigito = CalcCGC(txtFields(15) & "00")
                                  txtFields(15) = txtFields(15) & "-" & cDigito
                               ElseIf Len(Trim(txtFields(15))) < 12 Then
                                      MsgBox "CNPJ inconsistente !!!!!!!", vbInformation
                               End If
                           End If
                        End If
                        txtFields(Index + 1).SetFocus
                   Case 16
                        txtFields(17).SetFocus
                        SSTab1.Tab = 1
                   Case 25
                               
                       Command1_Click (2)
                       SSTab1.Tab = 0
                       Command1(0).SetFocus
                       
            End Select
            
            End If
         Exit Sub
         
JKDJKFDKJ:
         MsgBox Err.Description
End Sub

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
