VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form CadRotas 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Rotas de Vendas"
   ClientHeight    =   7740
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   7365
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "CadRotas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7740
   ScaleWidth      =   7365
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCidades 
      BackColor       =   &H00DDEEF2&
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   0
      Visible         =   0   'False
      Width           =   405
      Begin MSDataGridLib.DataGrid dgCidades 
         Bindings        =   "CadRotas.frx":1E5A
         CausesValidation=   0   'False
         Height          =   1800
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   6870
         _ExtentX        =   12118
         _ExtentY        =   3175
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14286847
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   17
         FormatLocked    =   -1  'True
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
         Caption         =   "CIDADES CADASTRADAS"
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
            DataField       =   "Nome_Cidade"
            Caption         =   "Nome da Cidade"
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
            DataField       =   "Estado"
            Caption         =   "Estado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   4
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   854,929
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   4454,929
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   929,764
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton btAlterarCidade 
         Caption         =   "Alterar &Cadastro"
         Height          =   270
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   2160
         Width           =   1335
      End
      Begin VB.CommandButton btFecharCidade 
         Caption         =   "Fec&har Cadastro"
         Height          =   270
         Left            =   5655
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Endereço 01"
         Height          =   1010
         Left            =   120
         TabIndex        =   48
         Top             =   5520
         Width           =   6890
         Begin VB.TextBox txContato03 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   840
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   36
            Top             =   600
            Width           =   5895
         End
         Begin VB.TextBox txEndereco03 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   300
            TabIndex        =   35
            Top             =   240
            Width           =   6615
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contatos:"
            Height          =   210
            Left            =   120
            TabIndex        =   49
            Top             =   660
            Width           =   690
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Endereço 01"
         Height          =   1010
         Left            =   120
         TabIndex        =   46
         Top             =   4440
         Width           =   6890
         Begin VB.TextBox txEndereco02 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   300
            TabIndex        =   33
            Top             =   240
            Width           =   6615
         End
         Begin VB.TextBox txContato02 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   840
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   34
            Top             =   600
            Width           =   5895
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contatos:"
            Height          =   210
            Left            =   120
            TabIndex        =   47
            Top             =   660
            Width           =   690
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Endereço 01"
         Height          =   1010
         Left            =   120
         TabIndex        =   44
         Top             =   3360
         Width           =   6890
         Begin VB.TextBox txContato01 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   840
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   32
            Top             =   600
            Width           =   5895
         End
         Begin VB.TextBox txEndereco01 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   320
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   300
            TabIndex        =   31
            Top             =   240
            Width           =   6615
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contatos:"
            Height          =   210
            Left            =   120
            TabIndex        =   45
            Top             =   660
            Width           =   690
         End
      End
      Begin VB.ComboBox cbEstado 
         Height          =   330
         ItemData        =   "CadRotas.frx":1E73
         Left            =   6000
         List            =   "CadRotas.frx":1EC8
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   2760
         Width           =   975
      End
      Begin VB.TextBox txNomeCidade 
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
         Left            =   960
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   29
         Top             =   2760
         Width           =   4935
      End
      Begin VB.TextBox txCodigoCidade 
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
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Endereços de estabelecimentos para Estadia:"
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
         Left            =   120
         TabIndex        =   42
         Top             =   3120
         Width           =   3765
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         Height          =   210
         Left            =   6000
         TabIndex        =   41
         Top             =   2520
         Width           =   495
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   210
         Left            =   960
         TabIndex        =   40
         Top             =   2520
         Width           =   450
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         Height          =   210
         Left            =   120
         TabIndex        =   39
         Top             =   2520
         Width           =   540
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         BackColor       =   &H00D1E0E2&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cadastro de Cidades para Rotas de Vendas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6495
         Left            =   30
         TabIndex        =   43
         Top             =   105
         Width           =   7080
      End
   End
   Begin VB.CommandButton btCadCidade 
      BackColor       =   &H00D9FFFF&
      Caption         =   "Cadastrar Cidade"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   4200
      Picture         =   "CadRotas.frx":1F38
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton btAlterar 
      Caption         =   "Alterar &Cadastro - F9"
      Height          =   270
      Left            =   5310
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3000
      Width           =   1935
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00D9FFFF&
      Caption         =   "&Novo - F2"
      Height          =   765
      Left            =   240
      Picture         =   "CadRotas.frx":48A2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6825
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00D9FFFF&
      Caption         =   "&Gravar - F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1560
      Picture         =   "CadRotas.frx":5461
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6840
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00D9FFFF&
      Caption         =   "&Apagar - F4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   2880
      Picture         =   "CadRotas.frx":5ED5
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6825
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00D9FFFF&
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5760
      Picture         =   "CadRotas.frx":6B4B
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6825
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadRotas.frx":774D
      CausesValidation=   0   'False
      Height          =   2880
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7125
      _ExtentX        =   12568
      _ExtentY        =   5080
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14680062
      ColumnHeaders   =   -1  'True
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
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
      Caption         =   "ROTAS DE VENDAS CADASTRADAS"
      ColumnCount     =   4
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
         DataField       =   "Nome_Rota"
         Caption         =   "Nome da Rota"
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
         DataField       =   "Comprimento"
         Caption         =   "Percurso"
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
         DataField       =   "Custo_Medio"
         Caption         =   "Custo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            Alignment       =   2
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   3720,189
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   1019,906
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc adoRotas 
      Height          =   330
      Left            =   0
      Top             =   2280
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
      RecordSource    =   "select * from TabRotas where codigo is null"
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
   Begin MSAdodcLib.Adodc adoCidades 
      Height          =   330
      Left            =   0
      Top             =   2640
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
      RecordSource    =   "select * from TabRotas_Cidades where codigo is null"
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
   Begin MSAdodcLib.Adodc adoRotCid 
      Height          =   330
      Left            =   0
      Top             =   1920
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
      RecordSource    =   $"CadRotas.frx":7764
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
      Height          =   330
      Left            =   0
      Top             =   1560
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
      RecordSource    =   $"CadRotas.frx":7912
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
   Begin VB.Frame FRArOTAS 
      BackColor       =   &H00DDEEF2&
      Height          =   3375
      Left            =   120
      TabIndex        =   8
      Top             =   3240
      Width           =   7120
      Begin VB.TextBox txCodigo 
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
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox txNome 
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
         Left            =   960
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   18
         Top             =   720
         Width           =   3735
      End
      Begin VB.TextBox txPercurso 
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
         Left            =   4800
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   17
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txDetalhes 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1960
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   300
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Top             =   1305
         Width           =   4095
      End
      Begin VB.CommandButton btAdd 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Add."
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
         Left            =   6480
         TabIndex        =   15
         Top             =   1305
         Width           =   530
      End
      Begin VB.CommandButton btDetalhes 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Detalhes"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   260
         Left            =   4290
         TabIndex        =   12
         Top             =   3000
         Width           =   1330
      End
      Begin VB.CommandButton btExcluir 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Excluir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   260
         Left            =   5625
         TabIndex        =   11
         Top             =   3000
         Width           =   1375
      End
      Begin MSDataListLib.DataList dlCidadesRotas 
         Bindings        =   "CadRotas.frx":7AC0
         Height          =   1320
         Left            =   4290
         TabIndex        =   10
         Top             =   1680
         Width           =   2725
         _ExtentX        =   4815
         _ExtentY        =   2328
         _Version        =   393216
         ListField       =   "Nome_Cidade"
      End
      Begin MSMask.MaskEdBox txCusto 
         Height          =   285
         Left            =   6000
         TabIndex        =   13
         Top             =   720
         Width           =   1010
         _ExtentX        =   1773
         _ExtentY        =   503
         _Version        =   393216
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;-R$#,##0.00"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcCidades 
         Bindings        =   "CadRotas.frx":7AD8
         Height          =   330
         Left            =   4290
         TabIndex        =   14
         Top             =   1305
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "Nome_Cidade"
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         Height          =   210
         Left            =   120
         TabIndex        =   25
         Top             =   480
         Width           =   540
      End
      Begin VB.Label lbNome 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   210
         Left            =   960
         TabIndex        =   24
         Top             =   480
         Width           =   450
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Percurso (Km)"
         Height          =   210
         Left            =   4800
         TabIndex        =   23
         Top             =   480
         Width           =   1050
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidades que Compõem a Rota"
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
         Left            =   4320
         TabIndex        =   22
         Top             =   1080
         Width           =   2490
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Custo Médio"
         Height          =   210
         Left            =   6000
         TabIndex        =   21
         Top             =   480
         Width           =   885
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Detalhes e Observações:"
         Height          =   210
         Left            =   120
         TabIndex        =   20
         Top             =   1080
         Width           =   1845
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00D1E0E2&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Detalhes do Cadastro da Rota de venda"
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
         Left            =   30
         TabIndex        =   9
         Top             =   110
         Width           =   7080
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   6
      Top             =   6720
      Width           =   7125
   End
End
Attribute VB_Name = "CadRotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private vNovoRegistro As Boolean
Private vNovoRegistroCidade As Boolean

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

    If KeyCode = vbKeyF2 Then
        cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
        cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
        If MsgBox("Você deseja sair da tela de Cadastro de Rotas ?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbYes Then
            cmdClose_Click
        End If
    ElseIf KeyCode = vbKeyF9 Then
        btAlterar_Click
    End If
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Form_Activate()
On Error GoTo asdjsakd
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    cmdAdd.SetFocus
    vNovoRegistro = False
    vNovoRegistroCidade = False
    adoRotas.RecordSource = "SELECT * FROM TabRotas WHERE Loja=" & Form1.vCodigoLoja & " ORDER BY Codigo"
    adoRotas.Refresh
    adoCidades.RecordSource = "SELECT * FROM TabRotas_Cidades WHERE Loja=" & Form1.vCodigoLoja & " ORDER BY CODIGO"
    adoCidades.Refresh
    cmdAdd.SetFocus

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
Dim cmd As New ADODB.Command
    
If fraCidades.Visible = False Then
    If txNome.Locked = True Then
        vNovoRegistro = True
        cmd.CommandText = "BEGIN TRAN " & vbCrLf & "INSERT INTO TabRotas (Loja) VALUES (" & Form1.vCodigoLoja & ") " & _
        vbCrLf & "if @@Error>0 " & vbCrLf & "BEGIN " & vbCrLf & "Rollback TRANSACTION " & vbCrLf & _
        "raiserror('Erro ao incerir o novo registro.', 16, -1) " & vbCrLf & "End " & vbCrLf & "Commit TRAN"
        cmd.ActiveConnection = adoRotas.ConnectionString
        cmd.Execute
        adoRotas.Refresh
        adoRotas.Recordset.MoveLast
        txCodigo.Text = adoRotas.Recordset!codigo
        adoRotCid.RecordSource = "SELECT TabRotCid.idunico, TabRotCid.IDRota, TabRotCid.Codigo_Rota, TabRotas.Nome_Rota, TabRotCid.IDCidade, TabRotCid.Codigo_Cidade, TabRotas_Cidades.Nome_Cidade " & _
        "FROM TabRotCid INNER JOIN TabRotas ON TabRotCid.IDRota = TabRotas.idunico INNER JOIN TabRotas_Cidades ON TabRotCid.IDCidade = TabRotas_Cidades.idunico " & _
        "WHERE TabRotCid.IDRota=" & IIf(IsNull(adoRotas.Recordset!idunico) Or Len(Trim(adoRotas.Recordset!idunico)) <= 0, "", adoRotas.Recordset!idunico)
        adoRotCid.Refresh
        DataGrid1.Enabled = False
        txNome.Locked = False
        txPercurso.Locked = False
        txDetalhes.Locked = False
        txNome.Text = ""
        txPercurso.Text = ""
        txDetalhes.Text = ""
        btAlterar.Caption = "Cancelar &Cadastro - F5"
        txNome.SetFocus
    End If
Else
    If txNomeCidade.Locked = True Then
        vNovoRegistroCidade = True
        cmd.CommandText = "BEGIN TRAN " & vbCrLf & "INSERT INTO TabRotas_Cidades (Loja) VALUES (" & Form1.vCodigoLoja & ") " & _
        vbCrLf & "if @@Error>0 " & vbCrLf & "BEGIN " & vbCrLf & "Rollback TRANSACTION " & vbCrLf & _
        "raiserror('Erro ao incerir o novo registro.', 16, -1) " & vbCrLf & "End " & vbCrLf & "Commit TRAN"
        cmd.ActiveConnection = adoRotas.ConnectionString
        cmd.Execute
        adoCidades.Refresh
        adoCidades.Recordset.MoveLast
        txCodigoCidade.Text = adoCidades.Recordset!codigo
        dgCidades.Enabled = False
        txNomeCidade.Locked = False
        cbEstado.Locked = False
        txEndereco01.Locked = False
        txContato01.Locked = False
        txEndereco02.Locked = False
        txContato02.Locked = False
        txEndereco03.Locked = False
        txContato03.Locked = False
        txNomeCidade.Text = ""
        txEndereco01.Text = ""
        txContato01.Text = ""
        txEndereco02.Text = ""
        txContato02.Text = ""
        txEndereco03.Text = ""
        txContato03.Text = ""
        txNomeCidade.SetFocus
    End If
End If
Exit Sub
AddErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
If Left(Err.Description, 4) = "Erro" Then
    adoRotas.Refresh
End If
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    If fraCidades.Visible = False Then
        If Len(Trim(txNome.Text)) <= 0 Then
            MsgBox "O Campo NOME não pode estar em branco.", vbInformation, "Automação DinnamuS"
            txNome.SetFocus
        ElseIf Len(Trim(txPercurso.Text)) <= 0 Then
            MsgBox "O Campo PERCURSO não pode estar em branco.", vbInformation, "Automação DinnamuS"
            txSimbolo.SetFocus
        ElseIf Len(Trim(txCusto.Text)) <= 0 Then
            MsgBox "O Campo CUSTO MÉDIO não pode estar em branco.", vbInformation, "Automação DinnamuS"
            cbDestino.SetFocus
        End If
        
        With adoRotas.Recordset
            If .AbsolutePosition > 0 Then
                !Nome_Rota = Trim(txNome.Text)
                !descricao = Trim(txDetalhes.Text)
                !Comprimento = Trim(txPercurso.Text)
                !Custo_Medio = Trim(txCusto.Text)
                .Update
            End If
            adoRotas.Refresh
        End With
        vNovoRegistro = False
        DataGrid1.Enabled = True
        txNome.Locked = True
        txPercurso.Locked = True
        txDetalhes.Locked = True
        btAlterar.Caption = "Alterar &Cadastro - F5"
        adoRotas.Recordset.MoveLast
        DataGrid1.SetFocus
    Else
        If Len(Trim(txNomeCidade.Text)) <= 0 Then
            MsgBox "O Campo NOME não pode estar em branco.", vbInformation, "Automação DinnamuS"
            txNomeCidade.SetFocus
        ElseIf Len(Trim(cbEstado.Text)) <= 0 Then
            MsgBox "O Campo ESTADO não pode estar em branco.", vbInformation, "Automação DinnamuS"
            cbEstado.SetFocus
        End If
        With adoCidades.Recordset
            If .AbsolutePosition > 0 Then
                !Nome_Cidade = Trim(txNomeCidade.Text)
                !estado = Trim(cbEstado.Text)
                !Estadia_01 = Trim(txEndereco01.Text)
                !Contato_01 = Trim(txContato01.Text)
                !Estadia_02 = Trim(txEndereco02.Text)
                !Contato_02 = Trim(txContato02.Text)
                !Estadia_03 = Trim(txEndereco03.Text)
                !Contato_03 = Trim(txContato03.Text)
                .Update
            End If
            adoCidades.Refresh
            dcCidades.Refresh
        End With
        vNovoRegistroCidade = False
        btFecharCidade_Click
    End If

Exit Sub
UpdateErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
If Left(Err.Description, 4) = "Erro" Then
    adoRotas.Refresh
End If
Resume Next
End Sub

Private Sub btAlterar_Click()
On Error GoTo asdjsakd
    
    With adoRotas.Recordset
        If .AbsolutePosition > 0 Then
            If btAlterar.Caption = "Alterar &Cadastro - F5" Then
                DataGrid1.Enabled = False
                txNome.Locked = False
                txPercurso.Locked = False
                txDetalhes.Locked = False
                txNome.SetFocus
            ElseIf btAlterar.Caption = "Cancelar &Cadastro - F5" Then
                DataGrid1.Enabled = True
                txNome.Locked = True
                txPercurso.Locked = True
                txDetalhes.Locked = True
                btAlterar.Caption = "Alterar &Cadastro - F5"
                DataGrid1.SetFocus
            End If
        End If
    End With

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
    
    With adoUnidade.Recordset
        If .AbsolutePosition > 0 Then
            If !criacao <> "S" Or IsNull(!criacao) Then
                .Delete
                .MoveFirst
                DataGrid1.SetFocus
            End If
        End If
    End With

Exit Sub
DeleteErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
If Left(Err.Description, 1) = "1" Then
    adoUnidade.Refresh
    DataGrid1.SetFocus
    Exit Sub
End If
Resume Next
End Sub

Private Sub cmdClose_Click()
On Error GoTo dkjsdk
    
    If fraCidades.Visible = True Then
        btFecharCidade_Click
    End If
    
    If vNovoRegistro = True Then
        If MsgBox("Foi iniciado o cadastro de uma nova rota. Você deseja CANCELAR o cadastro ?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbYes Then
            If adoRotas.Recordset.AbsolutePosition > 0 Then
                adoRotas.Recordset.Delete
                adoRotas.Refresh
            End If
        End If
    End If
    
    Unload Me
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btAdd_Click()
On Error GoTo AddErr
    
    If txNome.Locked = False Then
        adoCidades.Recordset.AbsolutePosition = dcCidades.SelectedItem
        adoConsulta.RecordSource = "SELECT * FROM TabRotCid WHERE IDRota =" & adoRotas.Recordset!idunico & " AND IDCidade=" & adoCidades.Recordset!idunico
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount <= 0 Then
            adoConsulta.Recordset.AddNew
            adoConsulta.Recordset!IDRota = adoRotas.Recordset!idunico
            adoConsulta.Recordset!Codigo_Rota = adoRotas.Recordset!codigo
            adoConsulta.Recordset!IDCidade = adoCidades.Recordset!idunico
            adoConsulta.Recordset!Codigo_Cidade = adoCidades.Recordset!codigo
            adoConsulta.Recordset.Update
            adoRotCid.Refresh
            dlCidadesRotas.Refresh
            dcCidades.SetFocus
        Else
            MsgBox "A cidade ecolhida já daz parte desta rota.", vbInformation, "Automação DinnamuS"
            dcCidades.SetFocus
        End If
    End If

Exit Sub
AddErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btExcluir_Click()
On Error GoTo AddErr
    
    If txNome.Locked = False Then
        adoRotCid.Recordset.AbsolutePosition = dlCidadesRotas.SelectedItem
        adoConsulta.RecordSource = "SELECT * FROM TabRotCid WHERE idunico=" & adoRotCid.Recordset!idunico
        adoConsulta.Recordset.Delete
        adoRotCid.Refresh
        dlCidadesRotas.Refresh
    End If

Exit Sub
AddErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btCadCidade_Click()
On Error GoTo DeleteErr
    
    fraCidades.Top = 0
    fraCidades.Height = 6615
    fraCidades.Width = 7120
    fraCidades.Left = 120
    fraCidades.Visible = True
    adoCidades.Refresh
    btCadCidade.Enabled = False
    dgCidades.SetFocus

Exit Sub
DeleteErr:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btAlterarCidade_Click()
On Error GoTo asdjsakd
    
    If dgCidades.Enabled = True Then
        dgCidades.Enabled = False
        txNomeCidade.Locked = False
        cbEstado.Locked = False
        txEndereco01.Locked = False
        txContato01.Locked = False
        txEndereco02.Locked = False
        txContato02.Locked = False
        txEndereco03.Locked = False
        txContato03.Locked = False
        txNomeCidade.SetFocus
    End If

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btFecharCidade_Click()
On Error GoTo asdjsakd

        If vNovoRegistroCidade = True Then
            If MsgBox("Foi iniciado o cadastro de uma nova cidade. Você deseja CANCELAR o cadastro ?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbYes Then
                If adoCidades.Recordset.AbsolutePosition > 0 Then
                    adoCidades.Recordset.Delete
                    adoCidades.Refresh
                    dcCidades.Refresh
                End If
            End If
            vNovoRegistroCidade = False
        End If
        fraCidades.Visible = False
        fraCidades.Top = 0
        fraCidades.Height = 6615
        fraCidades.Width = 0
        dgCidades.Enabled = True
        txNomeCidade.Locked = True
        cbEstado.Locked = True
        txEndereco01.Locked = True
        txContato01.Locked = True
        txEndereco02.Locked = True
        txContato02.Locked = True
        txEndereco03.Locked = True
        txContato03.Locked = True
        adoCidades.Refresh
        btCadCidade.Enabled = True
        If txNome.Locked = False Then
            dcCidades.SetFocus
        Else
            DataGrid1.SetFocus
        End If

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btDetalhes_Click()
On Error GoTo asdjsakd
If fraCidades.Visible = False Then

    With adoCidades.Recordset
        If IsNull(dlCidadesRotas.SelectedItem) = False Then
            .AbsolutePosition = dlCidadesRotas.SelectedItem
            If .AbsolutePosition > 0 Then
                btCadCidade_Click
                txCodigoCidade.Text = IIf(IsNull(!codigo) Or Len(Trim(!codigo)) <= 0, "", !codigo)
                txNomeCidade.Text = IIf(IsNull(!Nome_Cidade) Or Len(Trim(!Nome_Cidade)) <= 0, "", !Nome_Cidade)
                cbEstado.Text = IIf(IsNull(!estado) Or Len(Trim(!estado)) <= 0, "", !estado)
                txEndereco01.Text = IIf(IsNull(!Estadia_01) Or Len(Trim(!Estadia_01)) <= 0, "", !Estadia_01)
                txContato01.Text = IIf(IsNull(!Contato_01) Or Len(Trim(!Contato_01)) <= 0, "", !Contato_01)
                txEndereco02.Text = IIf(IsNull(!Estadia_02) Or Len(Trim(!Estadia_02)) <= 0, "", !Estadia_02)
                txContato02.Text = IIf(IsNull(!Contato_02) Or Len(Trim(!Contato_02)) <= 0, "", !Contato_02)
                txEndereco03.Text = IIf(IsNull(!Estadia_03) Or Len(Trim(!Estadia_03)) <= 0, "", !Estadia_03)
                txContato03.Text = IIf(IsNull(!Contato_03) Or Len(Trim(!Contato_03)) <= 0, "", !Contato_03)
                btFecharCidade.SetFocus
            End If
        End If
    End With

End If
Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkjsdk
    
    With adoRotas.Recordset
        If .AbsolutePosition > 0 Then
            txCodigo = IIf(IsNull(!codigo) Or Len(Trim(!codigo)) <= 0, "", !codigo)
            txNome = IIf(IsNull(!Nome_Rota) Or Len(Trim(!Nome_Rota)) <= 0, "", !Nome_Rota)
            txPercurso = IIf(IsNull(!Comprimento) Or Len(Trim(!Comprimento)) <= 0, "", !Comprimento)
            txCusto = IIf(IsNull(!Custo_Medio) Or Len(Trim(!Custo_Medio)) <= 0, "", !Custo_Medio)
            txDetalhes = IIf(IsNull(!descricao) Or Len(Trim(!descricao)) <= 0, "", !descricao)
            adoRotCid.RecordSource = "SELECT TabRotCid.idunico, TabRotCid.IDRota, TabRotCid.Codigo_Rota, TabRotas.Nome_Rota, TabRotCid.IDCidade, TabRotCid.Codigo_Cidade, TabRotas_Cidades.Nome_Cidade " & _
            "FROM TabRotCid INNER JOIN TabRotas ON TabRotCid.IDRota = TabRotas.idunico INNER JOIN TabRotas_Cidades ON TabRotCid.IDCidade = TabRotas_Cidades.idunico " & _
            "WHERE TabRotCid.IDRota=" & IIf(IsNull(!idunico) Or Len(Trim(!idunico)) <= 0, "", !idunico)
            adoRotCid.Refresh
        End If
    End With

Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dgCidades_Click()
On Error GoTo dkjsdk
    
    With adoCidades.Recordset
        If .AbsolutePosition > 0 Then
            txCodigoCidade.Text = IIf(IsNull(!codigo) Or Len(Trim(!codigo)) <= 0, "", !codigo)
            txNomeCidade.Text = IIf(IsNull(!Nome_Cidade) Or Len(Trim(!Nome_Cidade)) <= 0, "", !Nome_Cidade)
            cbEstado.Text = IIf(IsNull(!estado) Or Len(Trim(!estado)) <= 0, "", !estado)
            txEndereco01.Text = IIf(IsNull(!Estadia_01) Or Len(Trim(!Estadia_01)) <= 0, "", !Estadia_01)
            txContato01.Text = IIf(IsNull(!Contato_01) Or Len(Trim(!Contato_01)) <= 0, "", !Contato_01)
            txEndereco02.Text = IIf(IsNull(!Estadia_02) Or Len(Trim(!Estadia_02)) <= 0, "", !Estadia_02)
            txContato02.Text = IIf(IsNull(!Contato_02) Or Len(Trim(!Contato_02)) <= 0, "", !Contato_02)
            txEndereco03.Text = IIf(IsNull(!Estadia_03) Or Len(Trim(!Estadia_03)) <= 0, "", !Estadia_03)
            txContato03.Text = IIf(IsNull(!Contato_03) Or Len(Trim(!Contato_03)) <= 0, "", !Contato_03)
        End If
    End With

Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BloqueiaCampos(Parametro As Boolean)
On Error GoTo dkjsdk

    txCodigo.Enabled = Parametro
    txNome.Enabled = Parametro
    txSimbolo.Enabled = Parametro
    cbDestino.Enabled = Parametro
    PROCURAR.Enabled = Parametro
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txDetalhes_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        dcCidades.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNome_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        txPercurso.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txNome_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txSimbolo_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        cbDestino.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbDestino_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        cmdUpdate.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub txSimbolo_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cbDestino_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub btAlterar_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txCusto_KeyUp(KeyCode As Integer, Shift As Integer)
    
    Atalhos KeyCode, Shift

End Sub

Private Sub txDetalhes_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub dcCidades_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub dlCidadesRotas_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txNomeCidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cbEstado.SetFocus
    End If
End Sub

Private Sub txNomeCidade_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub


Private Sub txPercurso_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        txCusto.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txPercurso_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub btCadCidade_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub btAdd_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txCusto_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk
    
    If txNome.Locked = True Then
        KeyAscii = 0
        Exit Sub
    End If

    If KeyAscii = 13 Then
        txDetalhes.SetFocus
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcCidades_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdk

    If KeyAscii = 13 Then
        btAdd_Click
    End If
    
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbEstado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txEndereco01.SetFocus
    End If
End Sub

Private Sub cbEstado_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txCodigoCidade_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txEndereco01_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txContato01.SetFocus
    End If
End Sub

Private Sub txEndereco01_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txEndereco02_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txContato02.SetFocus
    End If
End Sub

Private Sub txEndereco02_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txEndereco03_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txContato03.SetFocus
    End If
End Sub

Private Sub txEndereco03_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txContato01_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txEndereco02.SetFocus
    End If
End Sub

Private Sub txContato01_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txContato02_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txEndereco03.SetFocus
    End If
End Sub

Private Sub txContato02_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub txContato03_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdUpdate.SetFocus
    End If
End Sub

Private Sub txContato03_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub dgCidades_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

