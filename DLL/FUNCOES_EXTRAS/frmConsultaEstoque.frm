VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form frmConsultaEstoque 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Produtos em Estoque"
   ClientHeight    =   8760
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11970
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8760
   ScaleWidth      =   11970
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Imagem/Foto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2385
      Left            =   9240
      TabIndex        =   9
      Top             =   1560
      Width           =   2640
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   360
         Left            =   975
         Top             =   210
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Connect         =   ""
         OLEDBString     =   ""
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
      Begin VB.Image imgProduto 
         DataField       =   "FOTO"
         DataSource      =   "Adodc1"
         Height          =   2145
         Left            =   105
         Stretch         =   -1  'True
         Top             =   165
         Width           =   2400
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Detalhamento do Item"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2385
      Left            =   75
      TabIndex        =   6
      Top             =   1560
      Width           =   9150
      Begin MSDataGridLib.DataGrid dbgDetalhamentoITem 
         Bindings        =   "frmConsultaEstoque.frx":0000
         Height          =   2070
         Left            =   75
         TabIndex        =   3
         Top             =   180
         Width           =   8940
         _ExtentX        =   15769
         _ExtentY        =   3651
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   12648447
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   18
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
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "Codigo"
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
         BeginProperty Column02 
            DataField       =   "DescPermitido"
            Caption         =   "%Desc.Item"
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
            DataField       =   "unidade"
            Caption         =   "U.V."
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
            DataField       =   "Localizacao"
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
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   4
            BeginProperty Column00 
               ColumnWidth     =   705,26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4919,811
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1019,906
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   494,929
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1154,835
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Localizar 
      Caption         =   "Localizar "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   11790
      Begin VB.TextBox txtAplicacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   8445
         TabIndex        =   2
         Top             =   345
         Width           =   3285
      End
      Begin VB.Frame Frame6 
         Caption         =   "Opções da Busca"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   8445
         TabIndex        =   10
         Top             =   660
         Width           =   3300
         Begin VB.CheckBox chkBuscaAuto 
            Caption         =   "Busca Auto"
            Height          =   225
            Left            =   2070
            TabIndex        =   29
            Top             =   225
            Value           =   1  'Checked
            Visible         =   0   'False
            Width           =   1170
         End
         Begin VB.CheckBox chReservaItem 
            Caption         =   "Exibir &Reserva(s) "
            Height          =   225
            Left            =   1290
            TabIndex        =   13
            Top             =   525
            Value           =   1  'Checked
            Width           =   1515
         End
         Begin VB.CheckBox chkSemEstoque 
            Caption         =   "Exibir itens em &Estoque "
            Height          =   360
            Left            =   60
            TabIndex        =   12
            Top             =   180
            Width           =   1995
         End
         Begin VB.CheckBox ckExibirFoto 
            Caption         =   "Exibir &Foto"
            Height          =   225
            Left            =   60
            TabIndex        =   11
            Top             =   525
            Width           =   1170
         End
      End
      Begin VB.TextBox txtLocalizar 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   60
         TabIndex        =   1
         Top             =   195
         Width           =   8355
      End
      Begin VB.Label Label3 
         Caption         =   "Aplicação"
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
         Left            =   8430
         TabIndex        =   20
         Top             =   135
         Width           =   1620
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   165
         Picture         =   "frmConsultaEstoque.frx":0015
         Top             =   855
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label lblMensagem 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   525
         Left            =   735
         TabIndex        =   15
         Top             =   855
         Width           =   7620
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Height          =   630
         Left            =   45
         TabIndex        =   16
         Top             =   825
         Width           =   8355
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Produto Disponível nas Opções [F6 - REQUISICAO]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4770
      Left            =   90
      TabIndex        =   7
      Top             =   3945
      Width           =   11790
      Begin TabDlg.SSTab SSTab1 
         Height          =   2460
         Left            =   75
         TabIndex        =   21
         Top             =   2205
         Width           =   7545
         _ExtentX        =   13309
         _ExtentY        =   4339
         _Version        =   393216
         Tabs            =   5
         Tab             =   3
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "Reserva"
         TabPicture(0)   =   "frmConsultaEstoque.frx":0457
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "frmReserva"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Lote"
         TabPicture(1)   =   "frmConsultaEstoque.frx":0473
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "dbgLotes"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Similar"
         TabPicture(2)   =   "frmConsultaEstoque.frx":048F
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "dbgSimilar"
         Tab(2).Control(1)=   "cmdLocalzarSimilar"
         Tab(2).ControlCount=   2
         TabCaption(3)   =   "Aplicação"
         TabPicture(3)   =   "frmConsultaEstoque.frx":04AB
         Tab(3).ControlEnabled=   -1  'True
         Tab(3).Control(0)=   "txtAplicacaoProduto"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Cod.Adicionais"
         TabPicture(4)   =   "frmConsultaEstoque.frx":04C7
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "dbgCodigoAdicionais"
         Tab(4).ControlCount=   1
         Begin VB.TextBox txtAplicacaoProduto 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1875
            Left            =   105
            Locked          =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   27
            Top             =   375
            Width           =   7305
         End
         Begin VB.CommandButton cmdLocalzarSimilar 
            Caption         =   "Localiza &Similar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Left            =   -74925
            TabIndex        =   26
            Top             =   1965
            Width           =   1500
         End
         Begin MSDataGridLib.DataGrid dbgSimilar 
            Height          =   1485
            Left            =   -74895
            TabIndex        =   25
            Top             =   450
            Width           =   7320
            _ExtentX        =   12912
            _ExtentY        =   2619
            _Version        =   393216
            BackColor       =   12648447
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
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   5040
               EndProperty
            EndProperty
         End
         Begin VB.Frame frmReserva 
            Caption         =   "Reserva(s) do Item"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1875
            Left            =   -74910
            TabIndex        =   22
            Top             =   420
            Width           =   7380
            Begin MSDataGridLib.DataGrid dbgReservasItem 
               Bindings        =   "frmConsultaEstoque.frx":04E3
               Height          =   1455
               Left            =   105
               TabIndex        =   23
               Top             =   240
               Width           =   7140
               _ExtentX        =   12594
               _ExtentY        =   2566
               _Version        =   393216
               AllowUpdate     =   0   'False
               Appearance      =   0
               BackColor       =   12648447
               ForeColor       =   0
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
               ColumnCount     =   4
               BeginProperty Column00 
                  DataField       =   "Codigo"
                  Caption         =   "Cotação"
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
                  DataField       =   "Data"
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
               BeginProperty Column02 
                  DataField       =   "nome"
                  Caption         =   "Vendedor"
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
                  DataField       =   "Quantidade"
                  Caption         =   "Quant. Reservada"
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
                     DividerStyle    =   1
                     ColumnAllowSizing=   -1  'True
                     ColumnWidth     =   929,764
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   1140,095
                  EndProperty
                  BeginProperty Column02 
                     DividerStyle    =   1
                     ColumnAllowSizing=   -1  'True
                     ColumnWidth     =   3165,166
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   1470,047
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgLotes 
            Bindings        =   "frmConsultaEstoque.frx":0500
            Height          =   1800
            Left            =   -74940
            TabIndex        =   24
            Top             =   510
            Width           =   7380
            _ExtentX        =   13018
            _ExtentY        =   3175
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            BackColor       =   12648447
            ForeColor       =   0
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
            ColumnCount     =   4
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
            BeginProperty Column02 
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
            BeginProperty Column03 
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
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column01 
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1934,929
               EndProperty
               BeginProperty Column02 
                  DividerStyle    =   1
                  ColumnWidth     =   1604,976
               EndProperty
               BeginProperty Column03 
                  DividerStyle    =   1
                  ColumnWidth     =   1335,118
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCodigoAdicionais 
            Height          =   1815
            Left            =   -74925
            TabIndex        =   28
            Top             =   435
            Width           =   7320
            _ExtentX        =   12912
            _ExtentY        =   3201
            _Version        =   393216
            BackColor       =   12648447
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
               DataField       =   "descricao"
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
            BeginProperty Column01 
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   3495,118
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   3119,811
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Distribuição do Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4455
         Left            =   7770
         TabIndex        =   8
         Top             =   135
         Width           =   3900
         Begin VB.Frame Frame5 
            Caption         =   "Situação do Estoque"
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
            Left            =   105
            TabIndex        =   18
            Top             =   3570
            Width           =   3585
            Begin VB.Label lblMsgEstoque 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   13.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   420
               Left            =   120
               TabIndex        =   19
               Top             =   240
               Width           =   3345
            End
         End
         Begin MSDataGridLib.DataGrid dbgDistibuicaoEstoque 
            Bindings        =   "frmConsultaEstoque.frx":051D
            Height          =   3300
            Left            =   105
            TabIndex        =   5
            Top             =   240
            Width           =   3570
            _ExtentX        =   6297
            _ExtentY        =   5821
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            BackColor       =   12648447
            ForeColor       =   0
            HeadLines       =   1
            RowHeight       =   18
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
               Size            =   9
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
            SplitCount      =   1
            BeginProperty Split0 
               MarqueeStyle    =   3
               BeginProperty Column00 
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  DividerStyle    =   1
                  ColumnAllowSizing=   -1  'True
                  ColumnWidth     =   1049,953
               EndProperty
            EndProperty
         End
      End
      Begin MSDataGridLib.DataGrid DbgOpcoesItem 
         Bindings        =   "frmConsultaEstoque.frx":053A
         Height          =   1575
         Left            =   45
         TabIndex        =   4
         Top             =   225
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   2778
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   12648447
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   18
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
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   9
         BeginProperty Column00 
            DataField       =   "codicorprod"
            Caption         =   "Cod.Cor"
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
            DataField       =   "Tamanho"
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
            DataField       =   "Estoque"
            Caption         =   " Estoque"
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
            DataField       =   "Referencia"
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
         BeginProperty Column05 
            DataField       =   "Venda"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00  "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "estoque"
            Caption         =   "Estoque"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00  "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "Reserva"
            Caption         =   "Reserva"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "disponivel"
            Caption         =   "Disponível"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "###0.00 "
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
               ColumnWidth     =   884,976
            EndProperty
            BeginProperty Column01 
               DividerStyle    =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1920,189
            EndProperty
            BeginProperty Column02 
               DividerStyle    =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnWidth     =   734,74
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1620,284
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               DividerStyle    =   1
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               DividerStyle    =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column07 
               Alignment       =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   14,74
            EndProperty
            BeginProperty Column08 
               Alignment       =   1
               Object.Visible         =   0   'False
               ColumnWidth     =   30,047
            EndProperty
         EndProperty
      End
      Begin VB.Label lblMsgItensSelecionados 
         Caption         =   "[  F5 - Listar itens selecionados ]"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   4080
         TabIndex        =   17
         Top             =   1830
         Width           =   3525
      End
      Begin VB.Label Label1 
         Caption         =   "[ Duplo-clique exibe Info. sobre desconto do item.]"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   14
         Top             =   1830
         Width           =   3975
      End
   End
End
Attribute VB_Name = "frmConsultaEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Reqqt As String
Public ReqOBS As String
Public bCapturarQuantidade As Boolean
Public bManterFormVisivel As Boolean
Public pProduto As New Produto
Public bPermitirVendaSemEstoque As Boolean
Public cTextoBusca As String
Public rgProduto As ADODB.Record
Public nTabelaDePreco_FormOwner As Integer
Public nLojas As Integer
Public nCodigoFilial As Integer
'Dados da loja
Private nArredondamentoDesc As Integer
Private nHoraEmReserva As Integer
Private bIgnorarFormActive As Boolean


Private Sub chkSemEstoque_Click()
 
On Error GoTo KFJDKJ

Dim rstTmp As ADODB.Recordset
Set rstTmp = dbgDetalhamentoITem.DataSource
If Not rstTmp Is Nothing Then
    If rstTmp.RecordCount > 0 Then
       Dim nCodigoProduto As Double
       nCodigoProduto = rstTmp!Codigo
       txtLocalizar_KeyPress 0
       Set rstTmp = dbgDetalhamentoITem.DataSource
       If Not rstTmp Is Nothing Then
         rstTmp.MoveFirst
         rstTmp.Find ("codigo=" & nCodigoProduto)
       End If
       Set dbgDetalhamentoITem.DataSource = rstTmp
    End If
End If
    
Exit Sub
KFJDKJ:
MsgBox Err.Description, , "chkSemEstoque_Click"

End Sub

Private Sub chReservaItem_Click()
On Error GoTo skdjskj
Dim nIDChaveUnica As Double
Dim rstTmp As ADODB.Recordset

Set rstTmp = DbgOpcoesItem.DataSource
If rstTmp.RecordCount > 0 Then
   nIDChaveUnica = rstTmp!CHAVEUNICA
   dbgDetalhamentoITem_RowColChange 0, 0
   Set rstTmp = DbgOpcoesItem.DataSource
   With rstTmp
        .MoveFirst
        .Find ("chaveunica=" & nIDChaveUnica)
   End With
   Set DbgOpcoesItem.DataSource = rstTmp
End If

Exit Sub
skdjskj:
MsgBox Err.Description, , "chReservaItem_Click"
End Sub

Private Sub ckExibirFoto_Click()
    
  AtualizarERePosicionaCursor
    
End Sub
Sub AtualizarERePosicionaCursor()
  Dim rstTmp As ADODB.Recordset
    Dim nCodigo As Double
    Set rstTmp = dbgDetalhamentoITem.DataSource
    If rstTmp Is Nothing Then
       Exit Sub
    End If
    With rstTmp
        If .AbsolutePosition > 0 Then
            nCodigo = !Codigo
            .MoveFirst
            .Find "codigo=" & nCodigo
            Set dbgDetalhamentoITem.DataSource = rstTmp
         End If
    End With
End Sub

Private Sub cmdLocalzarSimilar_Click()
On Error GoTo sdkjskj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgSimilar.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        LocalizarItemProduto .Fields("codigo").Value
        dbgDetalhamentoITem.SetFocus
     End If
End With

Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub dbgDetalhamentoITem_GotFocus()
dbgDetalhamentoITem_RowColChange 0, 0
 
End Sub

Private Sub dbgDetalhamentoITem_KeyPress(KeyAscii As Integer)
 localizarProduto KeyAscii
End Sub

Private Sub dbgDetalhamentoITem_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyBack Then
   txtLocalizar.SetFocus
   SendKeys "{backspace}"
ElseIf KeyCode = vbKeyF5 Or KeyCode = vbKeyF6 Then
        txtLocalizar_KeyUp KeyCode, Shift
End If
End Sub

Private Sub dbgDetalhamentoITem_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskjk
Dim rstTMPFoto As ADODB.Recordset
Dim rstTmp As ADODB.Recordset
dbgDetalhamentoITem.Refresh
Set rstTmp = dbgDetalhamentoITem.DataSource



If Not rstTmp Is Nothing Then
    With rstTmp
        If .RecordCount > 0 And .AbsolutePosition > 0 Then
            
           Set DbgOpcoesItem.DataSource = PreencheGridOpcoes(!CHAVEUNICA, nLojas, nTabelaDePreco_FormOwner, IIf(chkSemEstoque.Value = 0, True, False), IIf(chReservaItem.Value = 1, True, False), , , nCodigoFilial)
           
           If ckExibirFoto.Value = 1 Then
              Set rstTMPFoto = PreencheImagemProduto(!Codigo, nLojas)
              If LenB(rstTMPFoto!FOTO) > 0 Then
                 Set Adodc1.Recordset = rstTMPFoto
              Else
                 Set imgProduto.Picture = LoadPicture("")
              End If
           Else
                 Set imgProduto.Picture = LoadPicture("")
           End If
           
           If IIf(IsNull(.Fields("finalidade").Value), "", .Fields("finalidade").Value) <> "" Then
              txtAplicacaoProduto = IIf(IsNull(.Fields("finalidade").Value), "", .Fields("finalidade").Value)
           Else
              txtAplicacaoProduto = ""
           End If
           
           If Not UI_GridSimilares(.Fields("chaveunica").Value) Then
               MsgBox "Não foi possível carregar a lista de similaridades", vbExclamation
           End If
           
           DbgOpcoesItem_RowColChange 0, 0
        Else
            Set dbgLotes.DataSource = Nothing
        End If
    End With
End If

Exit Sub
skdjskjk:
MsgBox Err.Description, , "Rowcolchabge"
 
End Sub

Private Sub dbgDistibuicaoEstoque_KeyPress(KeyAscii As Integer)
txtLocalizar_KeyPress KeyAscii
End Sub

Private Sub dbgLotes_KeyPress(KeyAscii As Integer)
txtLocalizar_KeyPress KeyAscii
End Sub

Private Sub DbgOpcoesItem_DblClick()
On Error GoTo ljlkdlk
If DbgOpcoesItem.Col >= 0 Then
Dim rstTmp As ADODB.Recordset
Set rstTmp = dbgDetalhamentoITem.DataSource
If rstTmp.AbsolutePosition <= 0 Then Exit Sub

If DbgOpcoesItem.Columns(DbgOpcoesItem.Col).DataField = "Venda" Then
   If IsNumeric(rstTmp!descpermitido) Then
      Dim nPerc As Currency
      Dim nValorFinal As Currency
      Dim nValorBruto As Currency
      Dim nValorDesc  As Currency
      Dim cMSG As String
      
      nValorBruto = DbgOpcoesItem.Columns(DbgOpcoesItem.Col).Value
      nPerc = dbgDetalhamentoITem.Columns(2).Value
      nValorDesc = Round(nValorBruto * (nPerc / 100), 2)
      
      If nArredondamentoDesc > 0 Then
         nValorFinal = nValorBruto - nValorDesc
      Else
         nValorFinal = Int(nValorBruto - nValorDesc)
      End If
      cMSG = "Valor do Desconto.: " & Format(nValorDesc, "R$ ###,##0.00") & vbCrLf & _
             "Valor Final.......: " & Format(nValorFinal, "R$ ###,##0.00")
             
      MsgBox cMSG, vbInformation, "Informação sobre o Produto " & dbgDetalhamentoITem.Columns(1).Value
      
   End If
End If
End If

Exit Sub
ljlkdlk:
MsgBox Err.Description, , "dbclick"

End Sub

Private Sub DbgOpcoesItem_KeyPress(KeyAscii As Integer)
On Error GoTo akjdks
If KeyAscii = 13 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = DbgOpcoesItem.DataSource
    If Not rstTmp Is Nothing Then
        If SelecionaProduto(dbgDetalhamentoITem.DataSource, DbgOpcoesItem.DataSource, dbgLotes.DataSource, dbgDistibuicaoEstoque.DataSource, bPermitirVendaSemEstoque, 0, bManterFormVisivel, bCapturarQuantidade, frmConsultaEstoque.Top + 1000, frmConsultaEstoque.Left + 1000, nCodigoFilial) Then
           If Not bManterFormVisivel Then Unload Me
        End If
    End If
Else
    txtLocalizar_KeyPress KeyAscii
End If
Exit Sub
akjdks:
MsgBox Err.Description

End Sub

Private Sub DbgOpcoesItem_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF5 Or KeyCode = vbKeyF6 Then
        txtLocalizar_KeyUp KeyCode, Shift
End If
End Sub

Private Sub DbgOpcoesItem_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)

'MsgBox Y & " " & X
'DbgOpcoesItem

End Sub

Private Sub DbgOpcoesItem_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskjk
Dim rstDetalhamentoItem As ADODB.Recordset
Dim rstTmp As ADODB.Recordset

Set rstTmp = DbgOpcoesItem.DataSource
Set rstDetalhamentoItem = dbgDetalhamentoITem.DataSource
If rstTmp Is Nothing Then Exit Sub
With rstTmp
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
       Set dbgDistibuicaoEstoque.DataSource = Preenche_dbgDistibuicaoEstoque(!CHAVEUNICA, nLojas)
       If chReservaItem.Value = 1 Then
           Set dbgReservasItem.DataSource = PreencheGridReserva(!CHAVEUNICA)
       Else
           Set dbgReservasItem.DataSource = Nothing
           dbgReservasItem.Refresh
       End If
       If IIf(IsNull(rstDetalhamentoItem!LOTE), False, rstDetalhamentoItem!LOTE) Then
           Set dbgLotes.DataSource = PreencheGridLote(!CHAVEUNICA)
       Else
           Set dbgLotes.DataSource = Nothing
           dbgLotes.Refresh
       End If
       
       UI_CodigoLocalizacao !CHAVEUNICA
       
       
       If Not dbgDistibuicaoEstoque.DataSource Is Nothing Then
             Dim rstTmpDadosProduto As New ADODB.Recordset
             Set rstTmpDadosProduto = dbgDetalhamentoITem.DataSource
             
             Dim rstEstoqueFilial As New ADODB.Recordset
             Set rstEstoqueFilial = dbgDistibuicaoEstoque.DataSource
             If rstEstoqueFilial.AbsolutePosition > 0 Then
                Dim nEstoqueAtual As Currency
                Dim nEstoqueMinimo As Currency
                Dim nEstoqueIdeal As Currency
                Dim nEstoqueMaximo As Currency
                
                nEstoqueAtual = rstEstoqueFilial.Fields("Estoque").Value
                
                nEstoqueMinimo = rstTmpDadosProduto.Fields("MINIMO").Value
                nEstoqueIdeal = rstTmpDadosProduto.Fields("IDEAL").Value
                nEstoqueMaximo = rstTmpDadosProduto.Fields("MAXIMO").Value
                
                
                If nEstoqueAtual <= nEstoqueMinimo And nEstoqueMinimo > 0 Then
                   lblMsgEstoque = "MINIMO"
                   lblMsgEstoque.BackColor = &HFF&
                ElseIf nEstoqueAtual >= nEstoqueMaximo And nEstoqueMaximo > 0 Then
                    lblMsgEstoque = "MAXIMO"
                       lblMsgEstoque.BackColor = &HFF0000
                ElseIf nEstoqueAtual = nEstoqueIdeal And nEstoqueIdeal > 0 Then
                      lblMsgEstoque = "IDEAL"
                      lblMsgEstoque.BackColor = &HC000&
                ElseIf nEstoqueAtual > nEstoqueMinimo And nEstoqueAtual < nEstoqueMaximo And nEstoqueAtual <> nEstoqueIdeal Then
                       lblMsgEstoque = "PROX.IDEAL"
                      lblMsgEstoque.BackColor = &HC000&
                Else
                    lblMsgEstoque = ""
                    lblMsgEstoque.BackColor = &H8000000F
                End If
             End If
        End If


       
       
       
    Else
       Set dbgDistibuicaoEstoque.DataSource = Nothing
       Set dbgReservasItem.DataSource = Nothing
       Set dbgLotes.DataSource = Nothing
    End If
End With

Exit Sub
skdjskjk:
MsgBox Err.Description, , "DbgOpcoesItem_RowColChange"
'Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj
 If bIgnorarFormActive Then Exit Sub

bIgnorarFormActive = True

If Len(Trim(cTextoBusca)) > 0 Then
    Dim rstTmp As ADODB.Recordset
    Set rstTmp = dbgDetalhamentoITem.DataSource
    If rstTmp Is Nothing Then Exit Sub
    If rstTmp.RecordCount > 0 Then
       dbgDetalhamentoITem.SetFocus
    End If
    If Not bManterFormVisivel Then
        lblMsgItensSelecionados.Visible = False
    End If

End If
        
Exit Sub
skdjskj:
MsgBox Err.Description, , "Form_Activate"
End Sub

Private Sub Form_Load()
On Error GoTo kasdjkk

        bIgnorarFormActive = False

        'Inicializa as variaveis para teste
'        nTabelaDePreco_FormOwner = 2
        
        set_DadosLojas nLojas
        
        'If nHoraEmReserva > 0 Then
           AtivaDesativaReserva True
           chReservaItem.Value = 1
        'Else
          'AtivaDesativaReserva False
          'chReservaItem.Value = 0
        'End If
        If Len(Trim(cTextoBusca)) > 0 Then
            If Not cTextoBusca Like String(Len(Trim(cTextoBusca)), "#") Then
                txtLocalizar = cTextoBusca
                If Len(Trim(cTextoBusca)) > 0 Then
                   SendKeys "{END}"
                   txtLocalizar_KeyPress (0)
                End If
            Else
                Set dbgDetalhamentoITem.DataSource = LocalizarItem(cTextoBusca, nLojas, True, nCodigoFilial)
            End If
            dbgDetalhamentoITem_RowColChange 0, 0
            DbgOpcoesItem_RowColChange 0, 0
        End If
        
        
Exit Sub
kasdjkk:
MsgBox Err.Description, , "FormLoad"
        
End Sub
Sub set_DadosLojas(nLoja As Integer)
On Error GoTo sdjksjk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("select isnull(HorasEmReserva,0) HorasEmReserva,isnull(Arredondamento_desc,0) Arredondamento_desc from lojas where codigo=" & nLoja)

With rstTmp
     If .RecordCount > 0 Then
        nArredondamentoDesc = !Arredondamento_desc
        nHoraEmReserva = !HorasEmReserva
     End If
End With

Exit Sub
sdjksjk:
MsgBox Err.Description
End Sub
Sub AtivaDesativaReserva(bSituacao As Boolean)
    chReservaItem.Enabled = bSituacao
    dbgReservasItem.Enabled = bSituacao
    frmReserva.Enabled = bSituacao
End Sub
Sub CarregarFoto(fldFoto As ADODB.Field)
On Error GoTo jahdjdj

Set imgProduto.Picture = fldFoto



Exit Sub
jahdjdj:
MsgBox Err.Description
End Sub


Sub LimparDatagrids()
On Error GoTo skjdskjdk

    Set dbgDetalhamentoITem.DataSource = Nothing
    dbgDetalhamentoITem.Refresh
    
    Set DbgOpcoesItem.DataSource = Nothing
    DbgOpcoesItem.Refresh
    
    Set dbgDistibuicaoEstoque.DataSource = Nothing
    dbgDistibuicaoEstoque.Refresh
    
    Set dbgReservasItem.DataSource = Nothing
    dbgReservasItem.Refresh
    
    Set dbgLotes.DataSource = Nothing
    dbgLotes.Refresh
    
Exit Sub
skjdskjdk:
MsgBox Err.Description, "LimparDatagrids"
'Resume Next
End Sub

Private Sub txtAplicacao_KeyPress(KeyAscii As Integer)
On Error GoTo kjdkfjdk
MensagemAoUsuario ("")
If KeyAscii = 27 Then
   Set pProdutoSelecionado = New Produto
   Unload Me
ElseIf KeyAscii = 13 Then
       If SelecionaProduto(dbgDetalhamentoITem.DataSource, DbgOpcoesItem.DataSource, dbgLotes.DataSource, dbgDistibuicaoEstoque.DataSource, bPermitirVendaSemEstoque, 0, bManterFormVisivel, bCapturarQuantidade, frmConsultaEstoque.Top + 1000, frmConsultaEstoque.Left + 1000, nCodigoFilial) Then
          If Not bManterFormVisivel Then Unload Me
       Else
          MensagemAoUsuario cMensagem
       End If
Else
    Dim cAplicacao As String
    
    cAplicacao = txtAplicacao & Chr(KeyAscii)
    
    If Len(Trim(cAplicacao)) > 0 Then
        If UCase(Chr(KeyAscii)) Like "[A-Z]" Or UCase(Chr(KeyAscii)) Like "[0-9]" Or Chr(KeyAscii) = "%" Or KeyAscii = 0 Then
            Dim rstTmp As ADODB.Recordset
            Dim cTextoBusca As String
            cTextoBusca = txtLocalizar
            If Len(cTextoBusca) > 0 Then
                Set rstTmp = LocalizarItem(cTextoBusca, nLojas, IIf(chkSemEstoque.Value = 0, True, False), nCodigoFilial, cAplicacao)
                With rstTmp
                    If .RecordCount > 0 Then
                       Set dbgDetalhamentoITem.DataSource = rstTmp
                    Else
                        LimparDatagrids
                        MensagemAoUsuario "Não foi possível localizar o produto solicitado"
                    End If
                End With
            End If
        End If
    End If
End If
Exit Sub
kjdkfjdk:
MsgBox Err.Description, , "txtAplicacao_KeyPress"
End Sub

Private Sub txtAplicacao_KeyUp(KeyCode As Integer, Shift As Integer)
txtLocalizar_KeyUp KeyCode, Shift
End Sub

Function LocalizarItemProduto(cTextoBusca As String) As Boolean
On Error GoTo kjdkfjdk

Dim rstTmp As ADODB.Recordset
Set rstTmp = LocalizarItem(cTextoBusca, nLojas, IIf(chkSemEstoque.Value = 0, True, False), nCodigoFilial)
With rstTmp
    If .RecordCount > 0 Then
       Set dbgDetalhamentoITem.DataSource = rstTmp
    Else
        LimparDatagrids
        MensagemAoUsuario "Não foi possível localizar o produto solicitado"
    End If
End With

LocalizarItemProduto = True

Exit Function
kjdkfjdk:
MsgBox Err.Description, , "LocalizarItemProduto"


End Function

Private Sub localizarProduto(KeyAscii As Integer)
On Error GoTo sakdjkasj
Dim cTextoLocalizar As String

If UCase(Chr(KeyAscii)) Like "[A-Z]" Or UCase(Chr(KeyAscii)) Like "[0-9]" Or Chr(KeyAscii) = "%" Or KeyAscii = 0 Then
    Dim rstTmp As ADODB.Recordset
    Dim cTextoBusca As String
    If txtLocalizar.SelLength > 0 Then
        txtLocalizar = Chr(KeyAscii)
    Else
        txtLocalizar = txtLocalizar & Chr(KeyAscii)
    End If
    
    Dim textoAvalizar As String
    textoAvalizar = txtLocalizar
    Dim qtPercento As Integer
    qtPercento = contarCaracteres(textoAvalizar, "%")
    
    If Trim(textoAvalizar) Like "*%*" And Len(Trim(textoAvalizar)) - qtPercento < 2 Then
        MsgBox "Por uma questão de desempenho a busca usando o %(percentual) " & _
        vbCrLf & "somente será realizada com a digitação de pelo menos 2 caracteres da" & _
        vbCrLf & "informação que se deseja localizar. Obrigado pela compreensão", vbInformation, "Critério de busca não permitido"
        LimparDatagrids
        Exit Sub
    End If
    
    txtLocalizar.SelStart = Len(txtLocalizar)
    cTextoBusca = txtLocalizar
    KeyAscii = 0
    If Len(cTextoBusca) > 0 Then
        Dim nCodigoSequenciaProduto As String
        
        
        nCodigoSequenciaProduto = LocalizarProdutoPadrao(cTextoBusca, nLojas, nTabelaDePreco_FormOwner)
                        
        cTextoLocalizar = nCodigoSequenciaProduto
        
        If Len(Trim(cTextoLocalizar)) = 0 Then
           cTextoLocalizar = cTextoBusca
        End If
        
        If cTextoLocalizar Like "*[0-9]*,*[0-9]*" And bBuscaInicial Then
            txtLocalizar = ""
            bBuscaInicial = False
        End If
        
        If Len(Trim(cTextoLocalizar)) > 0 Then
            If IsNumeric(cTextoLocalizar) And Len(Trim(nCodigoSequenciaProduto)) = 0 Then
               LimparDatagrids
               MensagemAoUsuario "Não foi possível localizar o produto solicitado"
               Exit Sub
            End If
        End If
        
        Set rstTmp = LocalizarItem(cTextoLocalizar, nLojas, IIf(chkSemEstoque.Value = 0, True, False), nCodigoFilial)
        
        With rstTmp
            If .RecordCount > 0 Then
               Set dbgDetalhamentoITem.DataSource = rstTmp
               dbgDetalhamentoITem_RowColChange 0, 0
            Else
                LimparDatagrids
                MensagemAoUsuario "Não foi possível localizar o produto solicitado"
            End If
        End With
    End If
Else
    If KeyAscii = 27 Then
       Set pProdutoSelecionado = New Produto
       Unload Me
    ElseIf KeyAscii = 13 Then
           If SelecionaProduto(dbgDetalhamentoITem.DataSource, DbgOpcoesItem.DataSource, dbgLotes.DataSource, dbgDistibuicaoEstoque.DataSource, bPermitirVendaSemEstoque, 0, bManterFormVisivel, bCapturarQuantidade, frmConsultaEstoque.Top + 1000, frmConsultaEstoque.Left + 1000, nCodigoFilial) Then
              If Not bManterFormVisivel Then Unload Me
           Else
              MensagemAoUsuario cMensagem
           End If
    End If
End If



Exit Sub
sakdjkasj:
MsgBox Err.Description, , "localizarProduto"
End Sub
Private Sub txtLocalizar_KeyPress(KeyAscii As Integer)
On Error GoTo kjdkfjdk

MensagemAoUsuario ("")



'If chkBuscaAuto.Value <> 1 And KeyAscii <> 0 Then
   If KeyAscii = 13 Then
      localizarProduto 0
   ElseIf KeyAscii = 27 Then
        localizarProduto 27
   Else
      LimparDatagrids
   End If
   Exit Sub
'End If

'localizarProduto KeyAscii

Exit Sub
kjdkfjdk:
MsgBox Err.Description, , "txtLocalizar_KeyPress"

End Sub

Private Sub txtLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Then
    dbgDetalhamentoITem.SetFocus
ElseIf KeyCode = vbKeyF5 Then
       If bManterFormVisivel Then
          Set frmProdutosSelecionados.clProdutosSelecionados = clProdutosSelecionadosConsulta
          frmProdutosSelecionados.Show 1
       End If
ElseIf KeyCode = vbKeyF6 Then
    RequisitarMerc
End If

End Sub

Function RequisitarMerc() As Boolean
On Error GoTo kjdkfjdk

    Dim rstTmp As New ADODB.Recordset
    Dim rstTmpOpcoes As New ADODB.Recordset

    Set rstTmpOpcoes = DbgOpcoesItem.DataSource
    Set rstTmp = dbgDetalhamentoITem.DataSource

    Reqqt = ""
    ReqOBS = ""
    frmRequisicao.Show 1
   
    
    If Len(Reqqt) > 0 Then
       
       Dim bProdBloqVendaNegativa As Boolean
       Dim rstDetalhamentoItem As New ADODB.Recordset
       
        
       bProdBloqVendaNegativa = IIf(IsNull(rstTmp.Fields("bloquearnegativo").Value), False, rstTmp.Fields("bloquearnegativo").Value)
         
       nQtEstoqueAtualFilial = EstoqueDaFilial(rstTmpOpcoes!CHAVEUNICA, nCodigoFilial)
     
       If Not bPermitirVendaSemEstoque Or bProdBloqVendaNegativa Then
          If nQt > nQtEstoqueAtualFilial Or nQtEstoqueAtualFilial <= 0 Then   'rstOpcoes!disponivel Then  'Or IIf(IsNull(rstOpcoes!disponivel), 0, rstOpcoes!disponivel) = 0 Then
             MsgBox "ESTOQUE INSUFICIENTE PARA A SOLICITACAO ", vbInformation
             Exit Function
          End If
       End If
          
        If rstTmp.AbsolutePosition > 0 Then
           RequisitarMerc = dDaoDinnamus.ExecutaSQL("insert into RequisicaoMercadoria(DataHoraReq,CodUsuario,CodVendedor,CodProd,QUANTIDADE,obs) values (getdate()," & nUsuarioAtual & "," & nVendedorAtual & "," & rstTmpOpcoes.Fields("chaveunica").Value & "," & Reqqt & ",'" & ReqOBS & "')")
           If RequisitarMerc Then
              MsgBox "Requisição feita com sucesso", vbInformation
           End If
        End If
  
    End If
 

Exit Function
kjdkfjdk:
MsgBox Err.Description, , "RequisicaoMerc"
End Function
Sub MensagemAoUsuario(cMSG)
If Len(Trim(cMSG)) > 0 Then
  lblMensagem = "MSG: " & cMSG
  Image1.Visible = True
Else
    lblMensagem = ""
    Image1.Visible = False
End If
End Sub


Function IniciarFlexGrid(rstObj As ADODB.Recordset) As Boolean
On Error GoTo fkdjfkdj
Dim vrDadosCampos As Variant
Dim vrDados As Variant
Dim cNomeColuna As String
'",,,494.9292,"
vrDados = Array("codigo;Codigo;705", "nome;Nome;5400", "DescPermitido;%Desc.Item;1019", "unidade;UN;494", "Localizacao;Localizacao;615")
 'dbgDetalhesItem2.Cols = UBound(vrDados) + 2
 'dbgDetalhesItem2.ColWidth(0) = 500
 'dbgDetalhesItem2.TextMatrix(0, 0) = "No"
 Set dbgDetalhesItem2.DataSource = rstObj
 For i = 0 To rstObj.Fields.Count
      dbgDetalhesItem2.ColWidth(i) = 0
      'dbgDetalhesItem2.ColIsVisible(i) = True
 Next
 
For j = 1 To rstObj.Fields.Count
     For i = 0 To UBound(vrDados)
         vrDadosCampos = Split(vrDados(i), ";")
         cNomeColuna = Trim(dbgDetalhesItem2.ColHeaderCaption(0, j))
         If Len(cNomeColuna) > 0 Then
             If UCase(cNomeColuna) = UCase(vrDadosCampos(0)) Then
                dbgDetalhesItem2.ColAlignment(j) = vbLeftJustify
                dbgDetalhesItem2.ColWidth(j) = vrDadosCampos(2)
             End If
         End If
     Next
Next
dbgDetalhesItem2.Refresh
 
 
IniciarFlexGrid = True
Exit Function
fkdjfkdj:
MsgBox Err.Description, , "IniciarFlexGrid"

Resume Next
End Function

Function UI_CodigoLocalizacao(nIG_Chaveunica As Double) As Boolean
On Error GoTo dskjskdj
Dim cSQL As String

cSQL = "select ig_be.id,isnull(ig_bed.descricao,ig_be.nomecodigo) descricao,ig_be.Codigo,ig_be.CodigoDescBuscaExtra from itensgradeproduto_busca_extra ig_be left outer join itensgradeproduto_busca_extra_descricao ig_bed on ig_be.CodigoDescBuscaExtra=ig_bed.CodigoDescBuscaExtra where codigo_grade=" & nIG_Chaveunica

Set dbgCodigoAdicionais.DataSource = dDaoDinnamus.GerarResultSet(cSQL)

UI_CodigoLocalizacao = True

Exit Function
dskjskdj:
MsgBox Err.Description, , "UI_CodigoLocalizacao"
End Function


Function UI_GridSimilares(nCP_Chaveunica As Double) As Boolean
On Error GoTo dskjskdj
Dim cSQL As String

cSQL = " SELECT   cadproduto_similar.id, cadproduto_1 .Codigo, cadproduto_1.nome " & _
"FROM         cadproduto_similar INNER JOIN  " & _
                      "cadproduto ON cadproduto_similar.cp_chaveunica_produto = cadproduto.chaveunica INNER JOIN  " & _
                      "cadproduto cadproduto_1 ON cadproduto_similar.cp_chaveunica_similar = cadproduto_1.chaveunica " & _
                    " where cadproduto.chaveunica=" & nCP_Chaveunica

Set dbgSimilar.DataSource = dDaoDinnamus.GerarResultSet(cSQL)


UI_GridSimilares = True

Exit Function
dskjskdj:
MsgBox Err.Description, , "UI_GridSimilares"
End Function
