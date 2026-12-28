VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmNotaFiscal 
   Caption         =   "Nota Fiscal"
   ClientHeight    =   8715
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   9840
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8715
   ScaleWidth      =   9840
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   7200
      Left            =   60
      TabIndex        =   6
      Top             =   1500
      Width           =   9720
      _ExtentX        =   17145
      _ExtentY        =   12700
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      Enabled         =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "frmNotaFiscal.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "dtcli1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      Begin VB.Frame Frame3 
         Caption         =   "Dados da Nota - Local Entrega"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1755
         Left            =   105
         TabIndex        =   20
         Top             =   180
         Width           =   9495
         Begin VB.TextBox Text5 
            Appearance      =   0  'Flat
            DataField       =   "Nota_CEP"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   2610
            TabIndex        =   30
            Top             =   1215
            Width           =   1335
         End
         Begin VB.TextBox Text4 
            Appearance      =   0  'Flat
            DataField       =   "Nota_UF"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   2025
            TabIndex        =   29
            Top             =   1215
            Width           =   570
         End
         Begin VB.TextBox Text3 
            Appearance      =   0  'Flat
            DataField       =   "Nota_Cidade"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   120
            TabIndex        =   28
            Top             =   1215
            Width           =   1890
         End
         Begin VB.TextBox Text2 
            Appearance      =   0  'Flat
            DataField       =   "Nota_bairro"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   7380
            TabIndex        =   27
            Top             =   615
            Width           =   2040
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            DataField       =   "Nota_Endereco"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   3435
            TabIndex        =   26
            Top             =   615
            Width           =   3915
         End
         Begin VB.TextBox txtNomeEntrega 
            Appearance      =   0  'Flat
            DataField       =   "Nota_Nome"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   135
            TabIndex        =   25
            Top             =   615
            Width           =   3255
         End
         Begin VB.CommandButton cmdRecarregar 
            Caption         =   "&Recarregar Dados Cliente"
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
            Left            =   6810
            TabIndex        =   24
            Top             =   180
            Width           =   2610
         End
         Begin VB.TextBox txtClienteCNPJ 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "cpf"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   5790
            TabIndex        =   23
            Top             =   1215
            Width           =   1875
         End
         Begin VB.TextBox txtClienteIE 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "rg"
            DataSource      =   "dtcli1"
            Height          =   285
            Left            =   7725
            TabIndex        =   22
            Top             =   1230
            Width           =   1680
         End
         Begin VB.TextBox txtClienteFone 
            Appearance      =   0  'Flat
            DataField       =   "fone1"
            DataSource      =   "dtcli1"
            Height          =   300
            Left            =   3960
            Locked          =   -1  'True
            TabIndex        =   21
            Top             =   1230
            Width           =   1785
         End
         Begin MSAdodcLib.Adodc adoDadosNota 
            Height          =   345
            Left            =   7110
            Top             =   180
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "adoDadosNota"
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
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cep:"
            Height          =   195
            Index           =   11
            Left            =   2625
            TabIndex        =   39
            Top             =   990
            Width           =   330
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "UF:"
            Height          =   195
            Index           =   10
            Left            =   2055
            TabIndex        =   38
            Top             =   1005
            Width           =   255
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cidade:"
            Height          =   195
            Index           =   9
            Left            =   135
            TabIndex        =   37
            Top             =   1005
            Width           =   540
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Bairro:"
            Height          =   195
            Index           =   8
            Left            =   7380
            TabIndex        =   36
            Top             =   390
            Width           =   450
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Endereco:"
            Height          =   195
            Index           =   7
            Left            =   3435
            TabIndex        =   35
            Top             =   405
            Width           =   735
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Nome:"
            Height          =   195
            Index           =   0
            Left            =   150
            TabIndex        =   34
            Top             =   375
            Width           =   465
         End
         Begin VB.Label CPF 
            AutoSize        =   -1  'True
            Caption         =   "R.G./Insc. Estadual"
            Height          =   195
            Index           =   0
            Left            =   7740
            TabIndex        =   33
            Top             =   1020
            Width           =   1410
         End
         Begin VB.Label CPF 
            Caption         =   "C.P.F./C.N.P.J."
            Height          =   180
            Index           =   17
            Left            =   5820
            TabIndex        =   32
            Top             =   990
            Width           =   2295
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Fone:"
            Height          =   195
            Index           =   12
            Left            =   3975
            TabIndex        =   31
            Top             =   990
            Width           =   405
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Itens da Nota"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5055
         Left            =   105
         TabIndex        =   7
         Top             =   2010
         Width           =   9525
         Begin Crystal.CrystalReport crNotaFiscal 
            Left            =   7035
            Top             =   4365
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            ReportFileName  =   "NotaFiscal1a.rpt"
            WindowControlBox=   -1  'True
            WindowMaxButton =   -1  'True
            WindowMinButton =   -1  'True
            PrintFileLinesPerPage=   60
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin VB.CommandButton cmdLimpar 
            Caption         =   "&Limpar"
            Height          =   495
            Left            =   7635
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   4335
            Width           =   1710
         End
         Begin VB.CommandButton cmdImprimirNota 
            Caption         =   "&Imprimir Nota"
            Height          =   495
            Left            =   7620
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   3705
            Width           =   1710
         End
         Begin VB.TextBox Text16 
            DataField       =   "nota_dadosadicionais"
            DataSource      =   "adoDadosNota"
            Height          =   1200
            Left            =   105
            MultiLine       =   -1  'True
            TabIndex        =   50
            Top             =   3720
            Width           =   7470
         End
         Begin VB.Frame Frame6 
            Caption         =   "Cálculo do Imposto"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1725
            Left            =   105
            TabIndex        =   8
            Top             =   1740
            Width           =   9375
            Begin VB.TextBox txtDescontoNota 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "Desconto"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   6210
               Locked          =   -1  'True
               TabIndex        =   66
               Top             =   1245
               Width           =   1260
            End
            Begin VB.TextBox txtValorNota 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "ValorTotalNotaFiscal"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   7485
               Locked          =   -1  'True
               TabIndex        =   44
               Top             =   1245
               Width           =   1635
            End
            Begin VB.TextBox txtValorIPI 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "ValorIPI"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   5055
               Locked          =   -1  'True
               TabIndex        =   43
               Top             =   1245
               Width           =   1140
            End
            Begin VB.TextBox txtValorOutras 
               Appearance      =   0  'Flat
               DataField       =   "OutrasDesp"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   3420
               TabIndex        =   42
               Top             =   1245
               Width           =   1635
            End
            Begin VB.TextBox txtValorSeguro 
               Appearance      =   0  'Flat
               DataField       =   "Seguro"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   1770
               TabIndex        =   41
               Top             =   1245
               Width           =   1635
            End
            Begin VB.TextBox txtValorFrete 
               Appearance      =   0  'Flat
               DataField       =   "Frete"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   120
               TabIndex        =   40
               Top             =   1245
               Width           =   1635
            End
            Begin VB.TextBox txtValorTotalProdutos 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "TotalProdutos"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   7485
               Locked          =   -1  'True
               TabIndex        =   13
               Top             =   570
               Width           =   1635
            End
            Begin VB.TextBox Text9 
               Appearance      =   0  'Flat
               DataField       =   "ValorIcmsSubst"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   5643
               TabIndex        =   12
               Top             =   570
               Width           =   1635
            End
            Begin VB.TextBox Text8 
               Appearance      =   0  'Flat
               DataField       =   "BaseCalcValorIcmsSubst"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   3802
               TabIndex        =   11
               Top             =   570
               Width           =   1635
            End
            Begin VB.TextBox txtValorIcms 
               Appearance      =   0  'Flat
               DataField       =   "ValorIcms"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   1961
               TabIndex        =   10
               Top             =   570
               Width           =   1635
            End
            Begin VB.TextBox txtValorBaseCalc 
               Appearance      =   0  'Flat
               DataField       =   "BaseCalcValorIcms"
               DataSource      =   "adoDadosNota"
               Height          =   315
               Left            =   120
               TabIndex        =   9
               Top             =   570
               Width           =   1635
            End
            Begin VB.Label Label18 
               Caption         =   "Valor Desc."
               Height          =   255
               Left            =   6210
               TabIndex        =   67
               Top             =   990
               Width           =   1665
            End
            Begin VB.Label Label11 
               Caption         =   "Valor Total Nota"
               Height          =   255
               Left            =   7515
               TabIndex        =   49
               Top             =   975
               Width           =   1785
            End
            Begin VB.Label Label10 
               Caption         =   "Valor IPI"
               Height          =   255
               Left            =   5055
               TabIndex        =   48
               Top             =   990
               Width           =   1665
            End
            Begin VB.Label Label9 
               Caption         =   "Outras Desp. Acess."
               Height          =   255
               Left            =   3375
               TabIndex        =   47
               Top             =   990
               Width           =   1665
            End
            Begin VB.Label Label8 
               Caption         =   "Valor do Seguro"
               Height          =   255
               Left            =   1785
               TabIndex        =   46
               Top             =   1005
               Width           =   1665
            End
            Begin VB.Label Label7 
               Caption         =   "Valor Frete"
               Height          =   255
               Left            =   150
               TabIndex        =   45
               Top             =   1005
               Width           =   1665
            End
            Begin VB.Label Label6 
               Caption         =   "Valor Total dos Produtos"
               Height          =   255
               Left            =   7515
               TabIndex        =   18
               Top             =   300
               Width           =   1785
            End
            Begin VB.Label Label5 
               Caption         =   "Valor ICMS Subst"
               Height          =   255
               Left            =   5640
               TabIndex        =   17
               Top             =   315
               Width           =   1665
            End
            Begin VB.Label Label4 
               Caption         =   "Base Calc. ICMS Subst"
               Height          =   255
               Left            =   3750
               TabIndex        =   16
               Top             =   315
               Width           =   1665
            End
            Begin VB.Label Label3 
               Caption         =   "Valor do ICMS"
               Height          =   255
               Left            =   1980
               TabIndex        =   15
               Top             =   330
               Width           =   1665
            End
            Begin VB.Label Label2 
               Caption         =   "Base Cálculo do ICMS"
               Height          =   255
               Left            =   150
               TabIndex        =   14
               Top             =   330
               Width           =   1665
            End
         End
         Begin MSDataGridLib.DataGrid dbgItensNota 
            Height          =   1425
            Left            =   105
            TabIndex        =   19
            Top             =   270
            Width           =   9330
            _ExtentX        =   16457
            _ExtentY        =   2514
            _Version        =   393216
            AllowUpdate     =   0   'False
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
            ColumnCount     =   9
            BeginProperty Column00 
               DataField       =   "Descricao"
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
            BeginProperty Column02 
               DataField       =   "preco"
               Caption         =   "Preço"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "##,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column03 
               DataField       =   "total"
               Caption         =   "SubTotal"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "##,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "SituacaoTributariaDesc"
               Caption         =   "ST"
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
               DataField       =   "icms"
               Caption         =   "% Icms"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column06 
               DataField       =   "ValorIcms"
               Caption         =   "$ Icms"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "##,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column07 
               DataField       =   "PercIPI"
               Caption         =   "% IPI"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column08 
               DataField       =   "ValorIPI"
               Caption         =   "$ IPI"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "##,##0.00 "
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
                  ColumnWidth     =   2880
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   524,976
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   840,189
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   854,929
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   494,929
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   615,118
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  ColumnWidth     =   900,284
               EndProperty
               BeginProperty Column07 
                  Alignment       =   1
                  ColumnWidth     =   645,165
               EndProperty
               BeginProperty Column08 
                  Alignment       =   1
                  ColumnWidth     =   929,764
               EndProperty
            EndProperty
         End
         Begin VB.Label Label12 
            Caption         =   "Dados Adicionais Nota"
            Height          =   255
            Left            =   105
            TabIndex        =   51
            Top             =   3480
            Width           =   1665
         End
      End
      Begin MSAdodcLib.Adodc dtcli1 
         Height          =   465
         Left            =   495
         Top             =   4230
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   820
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
   End
   Begin VB.Frame Frame1 
      Caption         =   "Pesquisar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1515
      Left            =   75
      TabIndex        =   4
      Top             =   -15
      Width           =   9690
      Begin VB.TextBox txtLocalizarNota 
         Height          =   300
         Left            =   6465
         TabIndex        =   68
         Top             =   210
         Width           =   1155
      End
      Begin VB.CommandButton cmdProcurarNota 
         Caption         =   "&Procurar Nota"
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
         Left            =   7635
         TabIndex        =   70
         Top             =   195
         Width           =   1470
      End
      Begin VB.OptionButton opFaturamento 
         Caption         =   "Faturamento"
         Height          =   285
         Left            =   1485
         TabIndex        =   1
         Top             =   255
         Width           =   1260
      End
      Begin VB.OptionButton OpNota 
         Caption         =   "Nota"
         Height          =   285
         Left            =   735
         TabIndex        =   0
         Top             =   255
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Frame frmDadosData 
         Enabled         =   0   'False
         Height          =   900
         Left            =   105
         TabIndex        =   54
         Top             =   555
         Width           =   9495
         Begin MSDataListLib.DataCombo dcCFOP 
            DataField       =   "Nota_CFOP"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   1125
            TabIndex        =   64
            Top             =   150
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            BoundColumn     =   "Codigo"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox mskDataEntrega 
            DataField       =   "nota_dataentrega"
            DataSource      =   "adoDadosNota"
            Height          =   285
            Left            =   6810
            TabIndex        =   63
            Top             =   510
            Width           =   2190
            _ExtentX        =   3863
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yy hh:mm"
            PromptChar      =   "_"
         End
         Begin VB.TextBox Text10 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Data"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   1125
            Locked          =   -1  'True
            TabIndex        =   58
            Top             =   480
            Width           =   1290
         End
         Begin VB.TextBox Text17 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Nota_DataEmissao"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   4470
            Locked          =   -1  'True
            TabIndex        =   57
            Top             =   495
            Width           =   1275
         End
         Begin VB.TextBox txtNumeroNota 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Nota_Numero"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   6825
            Locked          =   -1  'True
            TabIndex        =   56
            Top             =   135
            Width           =   2175
         End
         Begin VB.TextBox Text19 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Hora"
            DataSource      =   "adoDadosNota"
            Height          =   315
            Left            =   2460
            Locked          =   -1  'True
            TabIndex        =   55
            Top             =   480
            Width           =   870
         End
         Begin VB.Label Label17 
            Caption         =   "CFOP"
            Height          =   255
            Left            =   135
            TabIndex        =   65
            Top             =   195
            Width           =   1305
         End
         Begin VB.Label Label13 
            Caption         =   "Data/Compra"
            Height          =   255
            Left            =   120
            TabIndex        =   62
            Top             =   540
            Width           =   1305
         End
         Begin VB.Label Label14 
            Caption         =   "Data/Entrega"
            Height          =   255
            Left            =   5775
            TabIndex        =   61
            Top             =   540
            Width           =   1305
         End
         Begin VB.Label Label15 
            Caption         =   "Data/Emissão"
            Height          =   255
            Left            =   3420
            TabIndex        =   60
            Top             =   540
            Width           =   1305
         End
         Begin VB.Label Label16 
            Caption         =   "Número_Nota"
            Height          =   255
            Left            =   5775
            TabIndex        =   59
            Top             =   195
            Width           =   1305
         End
      End
      Begin VB.CommandButton cmdLocalizarNota 
         Caption         =   "&Procurar"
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
         Left            =   3945
         TabIndex        =   3
         Top             =   210
         Width           =   1035
      End
      Begin VB.TextBox txtCodigoNota 
         Height          =   300
         Left            =   2775
         TabIndex        =   2
         Top             =   225
         Width           =   1155
      End
      Begin VB.Label Label19 
         Caption         =   "Nota Fiscal"
         Height          =   255
         Left            =   5580
         TabIndex        =   69
         Top             =   255
         Width           =   1515
      End
      Begin VB.Label Label1 
         Caption         =   "Código"
         Height          =   240
         Left            =   150
         TabIndex        =   5
         Top             =   285
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmNotaFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private adoLocalEntrega As New ADODB.Recordset

Private Sub cmdGravarDadosEntrega_Click()
On Error GoTo skdjsk


With adoDadosNota.Recordset
      If .AbsolutePosition > 0 Then
         .Update
         .MoveLast
         MsgBox "Dados de Entrega Alterados com sucesso!", vbInformation
      End If
End With


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdImprimirNota_Click()
On Error GoTo kjdaskdjk

If Not adoDadosNota.Recordset Is Nothing Then
    If adoDadosNota.Recordset.AbsolutePosition > 0 Then
        If MsgBox("Deseja imprimir a nota fiscal?", vbInformation + vbYesNo) = vbYes Then
            Dim cNumeroNota As String
                   
            cNumeroNota = InputBox("Digite o Numero da Nota do Formulário", "Impressão Nota Fiscal", txtNumeroNota)
            If Len(Trim(cNumeroNota)) = 0 Then Exit Sub
            Dim rstTmp As New ADODB.Recordset
            Set rstTmp = PesquisarNota(cNumeroNota, txtCodigoNota)
            If rstTmp.RecordCount > 0 Then
                MsgBox "A nota já esta vinculada a venda " & rstTmp.Fields("Codigo").Value, vbExclamation
                Exit Sub
            End If
            
            With adoDadosNota.Recordset
                
                 !Nota_Numero = cNumeroNota
                 !nota_dataemissao = date & " " & Time
                 .Update
                 .MoveLast
            End With
            adoDadosNota.Refresh
            If OpNota.Value Then
               crNotaFiscal.ReportFileName = "NotaFiscal1a.rpt"
            Else
               crNotaFiscal.ReportFileName = "NotaFiscal1aFaturada.rpt"
            End If
            
            
            LogarRelatorio crNotaFiscal
            crNotaFiscal.ParameterFields(0) = "CodigoNota;" & txtCodigoNota & ";True"
            crNotaFiscal.Action = 1
            
        End If
    End If
End If

Exit Sub
kjdaskdjk:
MsgBox Err.Description

End Sub

Private Sub cmdLimpar_Click()
On Error GoTo kfjdkfjk

LimparNota
txtClienteFone = ""
txtClienteCNPJ = ""
txtClienteIE = ""
txtValorNota = ""
txtValorTotalProdutos = ""
frmDadosData.Enabled = False
SSTab1.Enabled = False
txtCodigoNota = ""
txtCodigoNota.SetFocus

Exit Sub
kfjdkfjk:
MsgBox Err.Description
End Sub

Private Sub cmdLocalizarNota_Click()
On Error GoTo kfjdkfjdk

If IsNumeric(txtCodigoNota) Then
    If CarregarDados(txtCodigoNota, False, opFaturamento.Value) Then
       SSTab1.Enabled = True
       frmDadosData.Enabled = True
    End If
Else
    MsgBox "Informe o número da nota fiscal", vbInformation
End If

Exit Sub
kfjdkfjdk:
MsgBox Err.Description
End Sub
Function RetornaTipoCFOP(nCodigoOp As String) As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dcCFOP.RowSource
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "Codigo='" & nCodigoOp & "'"
        If Not .EOF Then
           RetornaTipoCFOP = IIf(IsNull(.Fields("isentoicms").Value), False, .Fields("isentoicms").Value)
        End If
     End If
End With

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub cmdProcurarNota_Click()
On Error GoTo skdjskjk

If Len(Trim(txtLocalizarNota)) > 0 Then
   
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = PesquisarNota(txtLocalizarNota)
    With rstTmp
         If .RecordCount > 0 Then
            If .Fields("recebido").Value = "F" Then
               opFaturamento.Value = True
            Else
               OpNota.Value = True
            End If
            txtCodigoNota = .Fields("Codigo").Value
            cmdLocalizarNota_Click
         Else
            MsgBox "Nota fiscal não localizada", vbExclamation
            LimparNota
         End If
    End With
   
End If


Exit Sub
skdjskjk:
MsgBox Err.Description

End Sub
Function PesquisarNota(cNumeroNota As String, Optional nCodigoVenda As Double) As ADODB.Recordset
On Error GoTo skdjskjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoDinnamusGeral.GerarResultSet("select codigo,recebido from dadosorc where (recebido ='S' or recebido='F') and  nota_numero='" & cNumeroNota & "'" & IIf(nCodigoVenda > 0, " and codigo<>" & nCodigoVenda, ""))

Set PesquisarNota = rstTmp

Exit Function
skdjskjk:
MsgBox Err.Description
End Function
Private Sub cmdRecarregar_Click()
On Error GoTo skdjskj
If Not adoDadosNota.Recordset Is Nothing Then
If adoDadosNota.Recordset.AbsolutePosition > 0 Then
    If MsgBox("Confirma utilização dos dados do Cliente para o Endereço de Entrega ?", vbQuestion + vbYesNo) = vbYes Then
        If Not CarregarDados(txtCodigoNota, True) Then
            MsgBox "Não foi possível carregar os dados da nota", vbInformation
        End If
    End If
End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()

End Sub



Private Sub dcCFOP_LostFocus()
On Error GoTo skdjskj


If Len(Trim(dcCFOP.BoundText)) > 0 Then

   With adoDadosNota.Recordset
        .Update
        .MoveLast
   End With
   
   cmdLocalizarNota_Click
   
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdjsk

If Not InicializarUI() Then
    MsgBox "Não possível iniciar a UI", vbInformation
    Unload Me
End If

If Len(Trim(txtCodigoNota)) > 0 Then
   opFaturamento.Value = True
   cmdLocalizarNota_Click
End If


Exit Sub
sdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo skdjskj
 
 Set dDaoDinnamusGeral = New DAO_DinnamuS.conexao
 
 dDaoDinnamusGeral.AbrirConexaoUniversal True
 


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Function CarregarDados(nCodigoNota As Double, bRecarregar As Boolean, Optional bNotaFaturada As Boolean) As Boolean
On Error GoTo skdjskj
Dim bCFOPIsentoIcms As Boolean
Set adoDadosNota.Recordset = CarregarDadosNota(nCodigoNota, bNotaFaturada)

If adoDadosNota.Recordset.RecordCount > 0 Then
   
   Set dtcli1.Recordset = dDaoDinnamusGeral.GerarResultSet("select * from clientes where codigo=" & adoDadosNota.Recordset!CodCliente & " AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")")
   If dtcli1.Recordset.RecordCount = 0 Then
      MsgBox "Não foi informado o cliente da  Nota " & nCodigoNota & ". Informação obrigatorio para emissão da Nota Fiscal", vbInformation
      LimparNota
      Exit Function
   End If
   If IsNull(adoDadosNota.Recordset!Nota_Nome) Or bRecarregar Then
        With adoDadosNota.Recordset
             !Nota_Nome = IIf(IsNull(dtcli1.Recordset!nome), "", dtcli1.Recordset!nome)
             !Nota_Endereco = IIf(IsNull(dtcli1.Recordset!Endereco), "", dtcli1.Recordset!Endereco)
             !Nota_Bairro = IIf(IsNull(dtcli1.Recordset!Bairro), "", dtcli1.Recordset!Bairro)
             !Nota_Cidade = IIf(IsNull(dtcli1.Recordset!Cidade), "", dtcli1.Recordset!Cidade)
             !Nota_UF = IIf(IsNull(dtcli1.Recordset!UF), "", dtcli1.Recordset!UF)
             !Nota_CEP = IIf(IsNull(dtcli1.Recordset!CEP), "", dtcli1.Recordset!CEP)
        End With
        adoDadosNota.Recordset.Update
        adoDadosNota.Recordset.MoveLast
   End If
   If IsNull(adoDadosNota.Recordset!Nota_CFOP) Then
       bCFOPIsentoIcms = False
   Else
       bCFOPIsentoIcms = RetornaTipoCFOP(adoDadosNota.Recordset!Nota_CFOP)
   End If
   
   If Not CalcularICmsNotaFiscal1a(nCodigoNota, bNotaFaturada, bCFOPIsentoIcms) Then
      MsgBox "Não foi possível realizar os calculos da Nota Fiscal", vbInformation
      Exit Function
   End If
   
   Set dbgItensNota.DataSource = CarregarDadosItensNota(nCodigoNota, , bNotaFaturada)
   
Else

    LimparNota
    
    MsgBox "Nota não encontrada !!", vbInformation
    Exit Function
    'CarregarDadosItensNota 0
    
End If

CarregarDados = True

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next

End Function
Function CarregarDadosNota(nCodigoNota As Double, Optional bNotaFaturada As Boolean) As ADODB.Recordset
On Error GoTo skdjskj

Set CarregarDadosNota = dDaoDinnamusGeral.Gerar_ResultSet_Editaval("select * from dadosorc where isnull(faturada,0)<>1 and recebido='" & IIf(bNotaFaturada, "F", "S") & "' and codigo=" & nCodigoNota, adOpenStatic, adLockOptimistic)

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function CarregarDadosItensNota(nCodigoNota As Double, Optional bEditavel As Boolean, Optional bNotaFaturada As Boolean) As ADODB.Recordset
On Error GoTo skdjskj
If Not bNotaFaturada Then
    If bEditavel Then
        Set CarregarDadosItensNota = dDaoDinnamusGeral.Gerar_ResultSet_Editaval("select * from itensorc where codigo=" & nCodigoNota, adOpenStatic, adLockOptimistic)
    Else
        Set CarregarDadosItensNota = dDaoDinnamusGeral.GerarResultSet("select * from itensorc where codigo=" & nCodigoNota)
    End If
Else
    If bEditavel Then
        Set CarregarDadosItensNota = dDaoDinnamusGeral.Gerar_ResultSet_Editaval("select * from itensorc where codigo in (select codigo from dadosorc where  codigodocfaturado = " & nCodigoNota & ") order by codigo,idunico", adOpenStatic, adLockOptimistic)
    Else
        Set CarregarDadosItensNota = dDaoDinnamusGeral.GerarResultSet("select * from itensorc where codigo in (select codigo from dadosorc where  codigodocfaturado = " & nCodigoNota & ") order by codigo,idunico")
    End If
End If
Exit Function
skdjskj:
MsgBox Err.Description
End Function


Private Sub txtFields_Change(Index As Integer)

End Sub
Sub LimparNota()
On Error GoTo asdaskjk


Set adoDadosNota.Recordset = CarregarDadosNota(0)
Set dbgItensNota.DataSource = CarregarDadosItensNota(0)

Exit Sub
asdaskjk:
MsgBox Err.Description
End Sub

    
Function InicializarUI() As Boolean
On Error GoTo sdkjskj

If Not InicializarUI_DCCFOP() Then Exit Function

InicializarUI = True

Exit Function
sdkjskj:
MsgBox Err.Description

End Function


Function InicializarUI_DCCFOP() As Boolean
On Error GoTo sdkjskj

Set dcCFOP.RowSource = dDaoDinnamusGeral.GerarResultSet("Select codigo,'[ ' + codigo + ' ] ' + descricao descricao, isentoicms from fiscal_cfop")
dcCFOP.ListField = "Descricao"
dcCFOP.BoundColumn = "Codigo"


InicializarUI_DCCFOP = True
Exit Function
sdkjskj:
MsgBox Err.Description

End Function


Private Sub mskDataEntrega_GotFocus()
mskDataEntrega.Mask = "99/99/99 99:99"
End Sub

Function CalcularICmsNotaFiscal1a(nCodigoNota As Double, bNotaFaturada As Boolean, bCFOPIsentoIcms As Boolean) As Boolean
On Error GoTo kfjdkfjd

Dim nValorBaseCalcICms As Currency
Dim nValorTotalICMS As Currency
Dim nValorTotalProdutos As Currency
Dim nValorTotalIPI As Currency
Dim nValorIPIProduto As Currency

Dim rstItens As New ADODB.Recordset
Dim nSituacaoTribICMS As Integer
Dim nSituacaoTribIPI As Integer

Set rstItens = CarregarDadosItensNota(nCodigoNota, True, bNotaFaturada)

With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        Dim clValores As New Collection
        While Not .EOF
                   nSituacaoTribICMS = SituacaoTributaria(!codprod)
                   
                   !SituacaoTributariaDesc = nSituacaoTribICMS
                   
                   
                   If IIf(IsNull(!ICMS), 0, !ICMS) = 0 Then
                      !ICMS = RetornaPercIcmsProduto(!codprod)
                   End If
                   
                   Set clValores = CalcularValorIcms(!Total, IIf(IsNull(!ICMS), 0, !ICMS), nSituacaoTribICMS, !codprod)
                   
                   If Not bCFOPIsentoIcms Then
                        nValorBaseCalcICms = nValorBaseCalcICms + clValores("BaseCalc")
                        
                        !ValorIcms = clValores("Icms")
                        
                      
                        nValorTotalICMS = nValorTotalICMS + clValores("Icms")
                   Else
                        !ValorIcms = 0
                        !ICMS = 0
                   End If
                   
                   nValorTotalProdutos = nValorTotalProdutos + !Total
                   
                   If IIf(Not IsNull(!PercIPI), !PercIPI, 0) > 0 Then
                      nValorIPIProduto = !Total * (IIf(IsNull(!PercIPI), 0, !PercIPI) / 100)
                      !ValorIPI = nValorTotalProdutos
                      nValorTotalIPI = nValorTotalIPI + nValorTotalProdutos
                   End If
                   
                   .Update
                  .MoveNext
        Wend
     End If
End With



txtValorBaseCalc = nValorBaseCalcICms

txtValorIcms = nValorTotalICMS

txtValorTotalProdutos = nValorTotalProdutos

txtValorIPI = nValorTotalIPI

CalcularValorTotalNota

CalcularICmsNotaFiscal1a = True

Exit Function
kfjdkfjd:
MsgBox Err.Description
End Function

Function SituacaoTributaria(nIG_ChaveUnica As Double) As Integer
On Error GoTo kfjdkfjd

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoDinnamusGeral.GerarResultSet("select isnull(cp.Fiscal_STFaturamento,0) Fiscal_STFaturamento from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.chaveunica=" & nIG_ChaveUnica)
With rstTmp
     If .AbsolutePosition > 0 Then
        SituacaoTributaria = !Fiscal_STFaturamento
     End If
End With


Exit Function
kfjdkfjd:
MsgBox Err.Description
End Function
Function PercReducaoBaseCalc(nIG_ChaveUnica As Double) As Integer
On Error GoTo kfjdkfjd

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoDinnamusGeral.GerarResultSet("select isnull(cp.Fiscal_ReducaoBaseCalcICMS,0) Fiscal_ReducaoBaseCalcICMS from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.chaveunica=" & nIG_ChaveUnica)
With rstTmp
     If .AbsolutePosition > 0 Then
        PercReducaoBaseCalc = !Fiscal_ReducaoBaseCalcICMS
     End If
End With


Exit Function
kfjdkfjd:
MsgBox Err.Description
End Function
Function RetornaPercIcmsProduto(nIGChaveUnica As Double) As Currency
On Error GoTo skdjskj
Dim nPercICms As Currency

nPercICms = dDaoDinnamusGeral.GerarResultSet("select top 1 isnull(cp.percentualdeicms,0) percentualdeicms from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.chaveunica=" & nIGChaveUnica).Fields("percentualdeicms").Value

RetornaPercIcmsProduto = nPercICms
Exit Function
skdjskj:
MsgBox Err.Description

End Function
 
Function CalcularValorIcms(nValorProduto As Currency, nPercICM As Currency, nSituacao As Integer, nIG_ChaveUnica As Double) As Collection
On Error GoTo skdjskj

Dim clValores As New Collection
Dim nValorBaseCalc As Currency

Dim nValorIcms As Currency


If nSituacao = 0 Then
   nValorIcms = Round2(nValorProduto * (nPercICM) / 100, 2)
   nValorBaseCalc = nValorProduto
ElseIf nSituacao = 20 Then  'reducao de base de calculo
       nValorBaseCalc = nValorProduto - (nValorProduto * (PercReducaoBaseCalc(nIG_ChaveUnica) / 100))
       nValorIcms = Round2(nValorBaseCalc * (nPercICM) / 100, 2)
End If

clValores.Add nValorIcms, "Icms"
clValores.Add nValorBaseCalc, "BaseCalc"

Set CalcularValorIcms = clValores

Exit Function
skdjskj:
MsgBox Err.Description
nValorIcms = -1
End Function

Function CalcularValorTotalNota() As Boolean
On Error GoTo skdjskj


txtValorNota = CCur(IIf(txtValorTotalProdutos = "", 0, txtValorTotalProdutos)) + _
                CCur(IIf(txtValorFrete = "", 0, txtValorFrete)) + _
                CCur(IIf(txtValorSeguro = "", 0, txtValorSeguro)) + _
                CCur(IIf(txtValorOutras = "", 0, txtValorOutras)) + _
                CCur(IIf(txtValorIPI = "", 0, txtValorIPI)) - _
                CCur(IIf(txtDescontoNota = "", 0, txtDescontoNota))


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub txtCodigoFaturamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtCodigoFaturamento_LostFocus()
If IsNumeric(txtCodigoFaturamento) Then
   txtCodigoNota = ""
End If
End Sub

Private Sub opFaturamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub OpNota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Text6_Change()

End Sub

Private Sub txtCodigoNota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub txtLocalizarNota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtValorFrete_LostFocus()
CalcularValorTotalNota
End Sub

Private Sub txtValorOutras_LostFocus()
CalcularValorTotalNota
End Sub

Private Sub txtValorSeguro_LostFocus()
CalcularValorTotalNota
End Sub
