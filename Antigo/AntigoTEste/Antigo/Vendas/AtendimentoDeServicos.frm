VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form AtendimentoServicos 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Ordem de Serviço"
   ClientHeight    =   9075
   ClientLeft      =   0
   ClientTop       =   15
   ClientWidth     =   12060
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   12060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command61 
      BackColor       =   &H0000FFFF&
      Caption         =   "Cai&xa"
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
      Left            =   5505
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   116
      Top             =   8535
      Width           =   1270
   End
   Begin VB.CommandButton cmdConsultaOS 
      Caption         =   "Consultar O.S."
      Height          =   1080
      Left            =   6060
      TabIndex        =   112
      Top             =   1380
      Width           =   2235
   End
   Begin VB.Frame FUN 
      BackColor       =   &H00C0C0C0&
      Height          =   1065
      Left            =   6075
      TabIndex        =   109
      Top             =   285
      Width           =   5625
      Begin VB.Label txtStatus 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   870
         TabIndex        =   113
         Top             =   600
         Width           =   4485
      End
      Begin VB.Shape shpStatus 
         BackColor       =   &H00FF0000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         Height          =   450
         Left            =   135
         Shape           =   3  'Circle
         Top             =   540
         Width           =   570
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "SITUAÇÃO DA O.S."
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
         Height          =   285
         Left            =   -45
         TabIndex        =   110
         Top             =   135
         Width           =   5625
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "AtendimentoDeServicos.frx":0000
      Height          =   4035
      Left            =   405
      TabIndex        =   22
      Top             =   2310
      Visible         =   0   'False
      Width           =   5550
      _ExtentX        =   9790
      _ExtentY        =   7117
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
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
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "Listagem de Clientes"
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
            ColumnWidth     =   4860,284
         EndProperty
      EndProperty
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3780
      Left            =   345
      TabIndex        =   62
      Top             =   2520
      Width           =   11340
      _ExtentX        =   20003
      _ExtentY        =   6668
      _Version        =   393216
      Style           =   1
      Tabs            =   6
      Tab             =   5
      TabsPerRow      =   6
      TabHeight       =   520
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "( &2 ) Objeto da O.S."
      TabPicture(0)   =   "AtendimentoDeServicos.frx":0014
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame4"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "( &3 ) Serviços"
      TabPicture(1)   =   "AtendimentoDeServicos.frx":0030
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame5"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "( &4 ) Produtos"
      TabPicture(2)   =   "AtendimentoDeServicos.frx":004C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame6"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "( &5 ) Forma de Pagamento"
      TabPicture(3)   =   "AtendimentoDeServicos.frx":0068
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "FramaFormasDePagamentos"
      Tab(3).Control(1)=   "Frame7"
      Tab(3).Control(2)=   "vlinformado"
      Tab(3).Control(3)=   "vlAreceber"
      Tab(3).Control(4)=   "vlPendente"
      Tab(3).Control(5)=   "Label26"
      Tab(3).Control(6)=   "Label10"
      Tab(3).Control(7)=   "Label9"
      Tab(3).ControlCount=   8
      TabCaption(4)   =   "( &6 ) Previsão de Entrega"
      TabPicture(4)   =   "AtendimentoDeServicos.frx":0084
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Label8"
      Tab(4).Control(1)=   "Frame3"
      Tab(4).Control(2)=   "obs"
      Tab(4).ControlCount=   3
      TabCaption(5)   =   "( &7 ) Fechamento"
      TabPicture(5)   =   "AtendimentoDeServicos.frx":00A0
      Tab(5).ControlEnabled=   -1  'True
      Tab(5).Control(0)=   "Frame2"
      Tab(5).Control(0).Enabled=   0   'False
      Tab(5).ControlCount=   1
      Begin RichTextLib.RichTextBox obs 
         DataField       =   "obs"
         DataSource      =   "datPrimaryRs"
         Height          =   2775
         Left            =   -71520
         TabIndex        =   102
         Top             =   750
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   4895
         _Version        =   393217
         Enabled         =   -1  'True
         TextRTF         =   $"AtendimentoDeServicos.frx":00BC
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0C0C0&
         Height          =   2025
         Left            =   3000
         TabIndex        =   88
         Top             =   930
         Width           =   5820
         Begin VB.CommandButton Command11 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&Encerrar OS"
            Height          =   320
            Left            =   4230
            Style           =   1  'Graphical
            TabIndex        =   90
            Top             =   525
            Width           =   1455
         End
         Begin VB.CommandButton Command12 
            BackColor       =   &H00E0E0E0&
            Caption         =   "En&tregar"
            Height          =   310
            Left            =   4230
            Style           =   1  'Graphical
            TabIndex        =   89
            Top             =   1110
            Width           =   1455
         End
         Begin MSComCtl2.DTPicker dataConclusao 
            DataField       =   "conclusao"
            DataSource      =   "datPrimaryRs"
            Height          =   300
            Left            =   2685
            TabIndex        =   117
            Top             =   510
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   529
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            Format          =   63897601
            CurrentDate     =   36892
         End
         Begin MSComCtl2.DTPicker DataEntrega 
            DataField       =   "retirada"
            DataSource      =   "datPrimaryRs"
            Height          =   300
            Left            =   2685
            TabIndex        =   118
            Top             =   1110
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   529
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            Format          =   63897601
            CurrentDate     =   36892
         End
         Begin MSMask.MaskEdBox HoraEntregaOS 
            DataField       =   "horaretirada"
            DataSource      =   "datPrimaryrs"
            Height          =   330
            Left            =   2685
            TabIndex        =   122
            Top             =   1500
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   "hh:mm"
            PromptChar      =   "_"
         End
         Begin VB.Label Label29 
            BackStyle       =   0  'Transparent
            Caption         =   "Hora da Entrega"
            Height          =   270
            Left            =   90
            TabIndex        =   121
            Top             =   1545
            Width           =   2490
         End
         Begin VB.Label Label28 
            BackStyle       =   0  'Transparent
            Caption         =   "Data da Entrega"
            Height          =   270
            Left            =   105
            TabIndex        =   120
            Top             =   1140
            Width           =   2490
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Data da Conclusão"
            Height          =   270
            Left            =   120
            TabIndex        =   119
            Top             =   570
            Width           =   2520
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "( 7 ) - FECHAMENTO DA O.S."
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
            Height          =   315
            Left            =   -45
            TabIndex        =   91
            Top             =   0
            Width           =   5865
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0C0C0&
         Height          =   1575
         Left            =   -74730
         TabIndex        =   84
         Top             =   1110
         Width           =   3030
         Begin MSComCtl2.DTPicker dtPrevisao 
            DataField       =   "previsaoentrega"
            DataSource      =   "datPrimaryRs"
            Height          =   300
            Left            =   195
            TabIndex        =   101
            Top             =   825
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   63897601
            CurrentDate     =   38708
         End
         Begin MSMask.MaskEdBox HoraEntrega 
            DataField       =   "horaprevista"
            DataSource      =   "datPrimaryrs"
            Height          =   330
            Left            =   1740
            TabIndex        =   11
            Top             =   810
            Width           =   1170
            _ExtentX        =   2064
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "hh:mm"
            PromptChar      =   "_"
         End
         Begin VB.Label Label13 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "( 6 ) - PREVISÃO DE ENTREGA"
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
            Height          =   315
            Left            =   -60
            TabIndex        =   87
            Top             =   15
            Width           =   3060
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data "
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   8
            Left            =   210
            TabIndex        =   86
            Top             =   555
            Width           =   570
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Hora"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   10
            Left            =   1740
            TabIndex        =   85
            Top             =   555
            Width           =   525
         End
      End
      Begin VB.Frame FramaFormasDePagamentos 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   2475
         Left            =   -68310
         TabIndex        =   81
         Top             =   450
         Visible         =   0   'False
         Width           =   3735
         Begin VB.TextBox codpg 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   270
            Left            =   2925
            TabIndex        =   82
            Top             =   420
            Width           =   675
         End
         Begin MSDataGridLib.DataGrid grdDataGrid 
            Bindings        =   "AtendimentoDeServicos.frx":0140
            Height          =   1965
            Left            =   105
            TabIndex        =   10
            Top             =   405
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   3466
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   -2147483624
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Caption         =   "            "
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
               DataField       =   "Descricao"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   480,189
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2160
               EndProperty
            EndProperty
         End
         Begin VB.Label Label21 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            Caption         =   " Formas de Pagamento"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   105
            TabIndex        =   83
            Top             =   105
            Width           =   3525
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00000000&
         Height          =   2430
         Left            =   -73920
         TabIndex        =   73
         Top             =   465
         Width           =   9330
         Begin VB.CommandButton Command8 
            Caption         =   "<F7>- Lista formas de Pgto "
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
            Left            =   30
            TabIndex        =   76
            Top             =   2070
            Width           =   2580
         End
         Begin VB.CommandButton Command2 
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
            Left            =   2610
            Picture         =   "AtendimentoDeServicos.frx":0155
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   2085
            Width           =   345
         End
         Begin VB.CommandButton Command5 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8865
            Picture         =   "AtendimentoDeServicos.frx":0257
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   2040
            Visible         =   0   'False
            Width           =   360
         End
         Begin MSDataGridLib.DataGrid dbgrid2 
            Bindings        =   "AtendimentoDeServicos.frx":0359
            Height          =   1485
            Left            =   6015
            TabIndex        =   77
            Top             =   540
            Width           =   3195
            _ExtentX        =   5636
            _ExtentY        =   2619
            _Version        =   393216
            BackColor       =   -2147483624
            HeadLines       =   1
            RowHeight       =   17
            FormatLocked    =   -1  'True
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "parcela"
               Caption         =   "Parcela"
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
               DataField       =   "valor"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#,##0.00"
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
                  ColumnWidth     =   434,835
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1140,095
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1019,906
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgrid3 
            Bindings        =   "AtendimentoDeServicos.frx":036D
            Height          =   1530
            Left            =   30
            TabIndex        =   9
            Top             =   510
            Width           =   5985
            _ExtentX        =   10557
            _ExtentY        =   2699
            _Version        =   393216
            AllowUpdate     =   -1  'True
            BackColor       =   -2147483624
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
               DataField       =   "codforma"
               Caption         =   "Cod"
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
               DataField       =   "grupoforma"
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
               DataField       =   "dias"
               Caption         =   "(+) Dias"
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
               Caption         =   "Valor"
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
            BeginProperty Column04 
               DataField       =   "situacao"
               Caption         =   "Situação"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  Locked          =   -1  'True
                  ColumnWidth     =   434,835
               EndProperty
               BeginProperty Column01 
                  Locked          =   -1  'True
                  ColumnWidth     =   1995,024
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   675,213
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   824,882
               EndProperty
               BeginProperty Column04 
                  Locked          =   -1  'True
                  ColumnWidth     =   1500,095
               EndProperty
            EndProperty
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "Formas de Pagamentos"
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
            Height          =   270
            Left            =   15
            TabIndex        =   80
            Top             =   285
            Width           =   6000
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "Descrição das Parcelas"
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
            Height          =   270
            Left            =   6015
            TabIndex        =   79
            Top             =   285
            Width           =   3195
         End
         Begin VB.Label Label20 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "( 5 ) RECEBIMENTO - < F7 >"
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
            Height          =   315
            Left            =   -15
            TabIndex        =   78
            Top             =   15
            Width           =   9345
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00000000&
         Height          =   3150
         Left            =   -74820
         TabIndex        =   68
         Top             =   450
         Width           =   11010
         Begin VB.CommandButton Command16 
            Caption         =   "&+"
            Height          =   300
            Left            =   2340
            TabIndex        =   127
            Top             =   15
            Width           =   420
         End
         Begin VB.CommandButton Command14 
            Caption         =   "Utilizar Resp. em todos os Produtos"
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
            Left            =   5910
            TabIndex        =   126
            Top             =   2070
            Width           =   2655
         End
         Begin VB.CommandButton Command13 
            Caption         =   "Concluir os Produtos"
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
            Left            =   5910
            TabIndex        =   125
            Top             =   1695
            Width           =   2655
         End
         Begin VB.CommandButton cmdApagarRespProduto 
            Caption         =   "Apaga Resp."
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
            Left            =   5910
            TabIndex        =   107
            Top             =   2715
            Width           =   2655
         End
         Begin VB.CommandButton Command3 
            Caption         =   "Apaga &Produto"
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
            Left            =   9570
            TabIndex        =   69
            Top             =   1395
            Width           =   1380
         End
         Begin MSDataGridLib.DataGrid dbgrid1 
            Bindings        =   "AtendimentoDeServicos.frx":0381
            Height          =   1080
            Left            =   45
            TabIndex        =   8
            Top             =   300
            Width           =   10920
            _ExtentX        =   19262
            _ExtentY        =   1905
            _Version        =   393216
            AllowUpdate     =   -1  'True
            BackColor       =   -2147483624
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
            ColumnCount     =   7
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
               DataField       =   "quantidade"
               Caption         =   "Qt"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#0.00  "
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
                  Format          =   "##,##0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column03 
               DataField       =   "DESCP"
               Caption         =   "(%) Desc"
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
            BeginProperty Column04 
               DataField       =   "DESCV"
               Caption         =   "($) Desc"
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
            BeginProperty Column06 
               DataField       =   "situacao"
               Caption         =   "Situação"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   "#0.00  "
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
                  ColumnWidth     =   3885,166
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnWidth     =   705,26
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   750,047
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   929,764
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   975,118
               EndProperty
               BeginProperty Column05 
                  Locked          =   -1  'True
                  ColumnWidth     =   1049,953
               EndProperty
               BeginProperty Column06 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   2025,071
               EndProperty
            EndProperty
         End
         Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
            Bindings        =   "AtendimentoDeServicos.frx":0395
            Height          =   315
            Left            =   600
            TabIndex        =   70
            Top             =   15
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "Descricao"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin TrueOleDBGrid80.TDBDropDown TDBDropDown2 
            Bindings        =   "AtendimentoDeServicos.frx":03B1
            Height          =   1260
            Left            =   5640
            TabIndex        =   104
            Top             =   1575
            Width           =   4875
            _ExtentX        =   8599
            _ExtentY        =   2223
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Código"
            Columns(0).DataField=   "codigo"
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Responsáveis"
            Columns(1).DataField=   "nome"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).AllowRowSizing=   0   'False
            Splits(0).RecordSelectors=   0   'False
            Splits(0).RecordSelectorWidth=   688
            Splits(0)._SavedRecordSelectors=   0   'False
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1667"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(1).Width=5503"
            Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=5424"
            Splits(0)._ColumnProps(9)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
            Splits.Count    =   1
            AllowRowSizing  =   0   'False
            Appearance      =   2
            BorderStyle     =   1
            ColumnHeaders   =   -1  'True
            DataMode        =   0
            DefColWidth     =   0
            Enabled         =   -1  'True
            HeadLines       =   1
            RowDividerStyle =   2
            LayoutName      =   ""
            LayoutFileName  =   ""
            LayoutURL       =   ""
            EmptyRows       =   0   'False
            ListField       =   ""
            DataField       =   ""
            IntegralHeight  =   0   'False
            FetchRowStyle   =   0   'False
            AlternatingRowStyle=   0   'False
            DataMember      =   ""
            ColumnFooters   =   0   'False
            FootLines       =   1
            DeadAreaBackColor=   14215660
            ValueTranslate  =   0   'False
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=-1,.fontsize=975,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&HC0FFFF&,.bold=0,.fontsize=825"
            _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bgcolor=&H0&,.fgcolor=&H0&,.bold=0"
            _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(37)  =   ":id=28,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(38)  =   ":id=28,.fontname=MS Sans Serif"
            _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.bold=0,.fontsize=825"
            _StyleDefs(40)  =   ":id=25,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(41)  =   ":id=25,.fontname=MS Sans Serif"
            _StyleDefs(42)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(44)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
            _StyleDefs(45)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(46)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(47)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
            _StyleDefs(48)  =   "Named:id=33:Normal"
            _StyleDefs(49)  =   ":id=33,.parent=0"
            _StyleDefs(50)  =   "Named:id=34:Heading"
            _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(52)  =   ":id=34,.wraptext=-1"
            _StyleDefs(53)  =   "Named:id=35:Footing"
            _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(55)  =   "Named:id=36:Selected"
            _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=37:Caption"
            _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(59)  =   "Named:id=38:HighlightRow"
            _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(61)  =   "Named:id=39:EvenRow"
            _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(63)  =   "Named:id=40:OddRow"
            _StyleDefs(64)  =   ":id=40,.parent=33"
            _StyleDefs(65)  =   "Named:id=41:RecordSelector"
            _StyleDefs(66)  =   ":id=41,.parent=34"
            _StyleDefs(67)  =   "Named:id=42:FilterBar"
            _StyleDefs(68)  =   ":id=42,.parent=33"
         End
         Begin TrueOleDBGrid80.TDBGrid TDBGrid2 
            Bindings        =   "AtendimentoDeServicos.frx":03CC
            Height          =   1455
            Left            =   15
            TabIndex        =   105
            Top             =   1635
            Width           =   5790
            _ExtentX        =   10213
            _ExtentY        =   2566
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Nome"
            Columns(0).DataField=   "nome"
            Columns(0).DropDown=   "TDBDropDown1"
            Columns(0).DropDown.vt=   8
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   1
            Columns(1)._MaxComboItems=   5
            Columns(1).ValueItems(0)._DefaultItem=   0
            Columns(1).ValueItems(0).Value=   "Concluido"
            Columns(1).ValueItems(0).Value.vt=   8
            Columns(1).ValueItems(0).DisplayValue=   "Concluido"
            Columns(1).ValueItems(0).DisplayValue.vt=   8
            Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(1).ValueItems(1)._DefaultItem=   0
            Columns(1).ValueItems(1).Value=   "Pendente"
            Columns(1).ValueItems(1).Value.vt=   8
            Columns(1).ValueItems(1).DisplayValue=   "Pendente"
            Columns(1).ValueItems(1).DisplayValue.vt=   8
            Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(1).ValueItems.Count=   2
            Columns(1).Caption=   "Situação"
            Columns(1).DataField=   "situacao"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   688
            Splits(0)._SavedRecordSelectors=   0   'False
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=4366"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4286"
            Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(5)=   "Column(1).Width=4419"
            Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=4339"
            Splits(0)._ColumnProps(8)=   "Column(1).Button=1"
            Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=9.75,Charset=0,Weight=700,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=9.75,Charset=0,Weight=700,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowDelete     =   -1  'True
            AllowAddNew     =   -1  'True
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   14215660
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            DirectionAfterEnter=   1
            MaxRows         =   250000
            ViewColumnCaptionWidth=   0
            ViewColumnWidth =   0
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=-1,.fontsize=975,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
            _StyleDefs(44)  =   "Named:id=33:Normal"
            _StyleDefs(45)  =   ":id=33,.parent=0"
            _StyleDefs(46)  =   "Named:id=34:Heading"
            _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(48)  =   ":id=34,.wraptext=-1"
            _StyleDefs(49)  =   "Named:id=35:Footing"
            _StyleDefs(50)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(51)  =   "Named:id=36:Selected"
            _StyleDefs(52)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(53)  =   "Named:id=37:Caption"
            _StyleDefs(54)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(55)  =   "Named:id=38:HighlightRow"
            _StyleDefs(56)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=39:EvenRow"
            _StyleDefs(58)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(59)  =   "Named:id=40:OddRow"
            _StyleDefs(60)  =   ":id=40,.parent=33"
            _StyleDefs(61)  =   "Named:id=41:RecordSelector"
            _StyleDefs(62)  =   ":id=41,.parent=34"
            _StyleDefs(63)  =   "Named:id=42:FilterBar"
            _StyleDefs(64)  =   ":id=42,.parent=33"
         End
         Begin VB.Label Label24 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "RESPONSAVEL(EIS)"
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
            Height          =   240
            Left            =   15
            TabIndex        =   106
            Top             =   1425
            Width           =   5760
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "Preço"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   60
            TabIndex        =   72
            Top             =   45
            Width           =   510
         End
         Begin VB.Label Label19 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "          ( 4 ) PRODUTOS ACRESCENTADOS NA O.S."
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
            Height          =   300
            Left            =   0
            TabIndex        =   71
            Top             =   15
            Width           =   10995
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00000000&
         Height          =   3210
         Left            =   -74880
         TabIndex        =   65
         Top             =   405
         Width           =   10980
         Begin VB.CommandButton Command7 
            Caption         =   "Concluir os Serviços"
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
            Left            =   5940
            TabIndex        =   124
            Top             =   1665
            Width           =   2655
         End
         Begin VB.CommandButton Command6 
            Caption         =   "Utilizar Resp. em todos os Serviços"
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
            Left            =   5955
            TabIndex        =   123
            Top             =   2025
            Width           =   2655
         End
         Begin VB.CommandButton cmdApagarRespServ 
            Caption         =   "Apaga Resp"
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
            Left            =   5955
            TabIndex        =   108
            Top             =   2820
            Width           =   2655
         End
         Begin VB.CommandButton Command4 
            Caption         =   "Apaga &Serviço"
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
            Left            =   9255
            TabIndex        =   98
            Top             =   1380
            Width           =   1635
         End
         Begin MSDataGridLib.DataGrid DataGrid3 
            Bindings        =   "AtendimentoDeServicos.frx":03F4
            Height          =   1065
            Left            =   45
            TabIndex        =   7
            Top             =   300
            Width           =   10845
            _ExtentX        =   19129
            _ExtentY        =   1879
            _Version        =   393216
            AllowUpdate     =   -1  'True
            BackColor       =   -2147483624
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
            ColumnCount     =   6
            BeginProperty Column00 
               DataField       =   "nomeitem"
               Caption         =   "Serviço"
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
               DataField       =   "qt"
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
               Caption         =   "Preco Unit."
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
            BeginProperty Column03 
               DataField       =   "descp"
               Caption         =   "%Desc"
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
               DataField       =   "descv"
               Caption         =   "$ Desc"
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
                  ColumnWidth     =   4724,788
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   659,906
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1170,142
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1230,236
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   1110,047
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   1289,764
               EndProperty
            EndProperty
         End
         Begin TrueOleDBGrid80.TDBDropDown TDBDropDown1 
            Bindings        =   "AtendimentoDeServicos.frx":0411
            Height          =   1260
            Left            =   5835
            TabIndex        =   99
            Top             =   1860
            Width           =   4875
            _ExtentX        =   8599
            _ExtentY        =   2223
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Código"
            Columns(0).DataField=   "codigo"
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Responsáveis"
            Columns(1).DataField=   "nome"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).AllowRowSizing=   0   'False
            Splits(0).RecordSelectors=   0   'False
            Splits(0).RecordSelectorWidth=   688
            Splits(0)._SavedRecordSelectors=   0   'False
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1667"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(1).Width=5503"
            Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=5424"
            Splits(0)._ColumnProps(9)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
            Splits.Count    =   1
            AllowRowSizing  =   0   'False
            Appearance      =   2
            BorderStyle     =   1
            ColumnHeaders   =   -1  'True
            DataMode        =   0
            DefColWidth     =   0
            Enabled         =   -1  'True
            HeadLines       =   1
            RowDividerStyle =   2
            LayoutName      =   ""
            LayoutFileName  =   ""
            LayoutURL       =   ""
            EmptyRows       =   0   'False
            ListField       =   ""
            DataField       =   ""
            IntegralHeight  =   0   'False
            FetchRowStyle   =   0   'False
            AlternatingRowStyle=   0   'False
            DataMember      =   ""
            ColumnFooters   =   0   'False
            FootLines       =   1
            DeadAreaBackColor=   14215660
            ValueTranslate  =   0   'False
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=-1,.fontsize=975,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&HC0FFFF&,.bold=0,.fontsize=825"
            _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bgcolor=&H0&,.fgcolor=&H0&,.bold=0"
            _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(37)  =   ":id=28,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(38)  =   ":id=28,.fontname=MS Sans Serif"
            _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.bold=0,.fontsize=825"
            _StyleDefs(40)  =   ":id=25,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(41)  =   ":id=25,.fontname=MS Sans Serif"
            _StyleDefs(42)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(44)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
            _StyleDefs(45)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(46)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(47)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
            _StyleDefs(48)  =   "Named:id=33:Normal"
            _StyleDefs(49)  =   ":id=33,.parent=0"
            _StyleDefs(50)  =   "Named:id=34:Heading"
            _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(52)  =   ":id=34,.wraptext=-1"
            _StyleDefs(53)  =   "Named:id=35:Footing"
            _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(55)  =   "Named:id=36:Selected"
            _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=37:Caption"
            _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(59)  =   "Named:id=38:HighlightRow"
            _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(61)  =   "Named:id=39:EvenRow"
            _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(63)  =   "Named:id=40:OddRow"
            _StyleDefs(64)  =   ":id=40,.parent=33"
            _StyleDefs(65)  =   "Named:id=41:RecordSelector"
            _StyleDefs(66)  =   ":id=41,.parent=34"
            _StyleDefs(67)  =   "Named:id=42:FilterBar"
            _StyleDefs(68)  =   ":id=42,.parent=33"
         End
         Begin TrueOleDBGrid80.TDBGrid TDBGrid1 
            Bindings        =   "AtendimentoDeServicos.frx":042C
            Height          =   1545
            Left            =   30
            TabIndex        =   100
            Top             =   1620
            Width           =   5790
            _ExtentX        =   10213
            _ExtentY        =   2725
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Nome"
            Columns(0).DataField=   "nome"
            Columns(0).DropDown=   "TDBDropDown1"
            Columns(0).DropDown.vt=   8
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   1
            Columns(1)._MaxComboItems=   5
            Columns(1).ValueItems(0)._DefaultItem=   0
            Columns(1).ValueItems(0).Value=   "Concluido"
            Columns(1).ValueItems(0).Value.vt=   8
            Columns(1).ValueItems(0).DisplayValue=   "Concluido"
            Columns(1).ValueItems(0).DisplayValue.vt=   8
            Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(1).ValueItems(1)._DefaultItem=   0
            Columns(1).ValueItems(1).Value=   "Pendente"
            Columns(1).ValueItems(1).Value.vt=   8
            Columns(1).ValueItems(1).DisplayValue=   "Pendente"
            Columns(1).ValueItems(1).DisplayValue.vt=   8
            Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(1).ValueItems.Count=   2
            Columns(1).Caption=   "Situação"
            Columns(1).DataField=   "situacao"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   688
            Splits(0)._SavedRecordSelectors=   0   'False
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=4366"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4286"
            Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(5)=   "Column(1).Width=4419"
            Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=4339"
            Splits(0)._ColumnProps(8)=   "Column(1).Button=1"
            Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=9.75,Charset=0,Weight=700,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=9.75,Charset=0,Weight=700,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowDelete     =   -1  'True
            AllowAddNew     =   -1  'True
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   14215660
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            DirectionAfterEnter=   1
            MaxRows         =   250000
            ViewColumnCaptionWidth=   0
            ViewColumnWidth =   0
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=-1,.fontsize=975,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
            _StyleDefs(44)  =   "Named:id=33:Normal"
            _StyleDefs(45)  =   ":id=33,.parent=0"
            _StyleDefs(46)  =   "Named:id=34:Heading"
            _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(48)  =   ":id=34,.wraptext=-1"
            _StyleDefs(49)  =   "Named:id=35:Footing"
            _StyleDefs(50)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(51)  =   "Named:id=36:Selected"
            _StyleDefs(52)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(53)  =   "Named:id=37:Caption"
            _StyleDefs(54)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(55)  =   "Named:id=38:HighlightRow"
            _StyleDefs(56)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=39:EvenRow"
            _StyleDefs(58)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(59)  =   "Named:id=40:OddRow"
            _StyleDefs(60)  =   ":id=40,.parent=33"
            _StyleDefs(61)  =   "Named:id=41:RecordSelector"
            _StyleDefs(62)  =   ":id=41,.parent=34"
            _StyleDefs(63)  =   "Named:id=42:FilterBar"
            _StyleDefs(64)  =   ":id=42,.parent=33"
         End
         Begin VB.Label Label23 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "RESPONSAVEL(EIS)"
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
            Height          =   240
            Left            =   45
            TabIndex        =   67
            Top             =   1380
            Width           =   5760
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "( 3 ) SERVIÇOS REALIZADOS NA O.S."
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
            Height          =   315
            Left            =   15
            TabIndex        =   66
            Top             =   15
            Width           =   10875
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00000000&
         Height          =   2760
         Left            =   -74865
         TabIndex        =   63
         Top             =   735
         Width           =   11055
         Begin VB.CommandButton Command10 
            Caption         =   "Apagar &Objeto"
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
            Left            =   8865
            TabIndex        =   97
            Top             =   2295
            Width           =   2115
         End
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "AtendimentoDeServicos.frx":0448
            Height          =   2010
            Left            =   60
            TabIndex        =   6
            Top             =   285
            Width           =   10920
            _ExtentX        =   19262
            _ExtentY        =   3545
            _Version        =   393216
            AllowUpdate     =   -1  'True
            BackColor       =   -2147483624
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            AllowAddNew     =   -1  'True
            AllowDelete     =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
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
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "nomeitem"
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
               DataField       =   "qt"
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
               DataField       =   "entregue"
               Caption         =   "Situação"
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
                  ColumnWidth     =   6689,764
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1604,976
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1890,142
               EndProperty
            EndProperty
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "ITENS DA ORDEM DE SERVIÇO"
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
            Height          =   240
            Left            =   0
            TabIndex        =   64
            Top             =   15
            Width           =   11010
         End
      End
      Begin MSMask.MaskEdBox vlinformado 
         Height          =   465
         Left            =   -73920
         TabIndex        =   93
         Top             =   3165
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   820
         _Version        =   393216
         BackColor       =   16744576
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox vlAreceber 
         Height          =   465
         Left            =   -69750
         TabIndex        =   94
         Top             =   3165
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   820
         _Version        =   393216
         BackColor       =   255
         ForeColor       =   65535
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox vlPendente 
         Height          =   465
         Left            =   -71835
         TabIndex        =   114
         Top             =   3150
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   820
         _Version        =   393216
         BackColor       =   12648447
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Valor Pendente"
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
         Height          =   240
         Left            =   -71820
         TabIndex        =   115
         Top             =   2895
         Width           =   2040
      End
      Begin VB.Label Label8 
         BackColor       =   &H00000000&
         Caption         =   "Observaçoes"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   -71505
         TabIndex        =   103
         Top             =   510
         Width           =   7290
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Saldo A Receber"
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
         Height          =   240
         Left            =   -69750
         TabIndex        =   96
         Top             =   2895
         Width           =   2040
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Valor Pago"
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
         Height          =   240
         Left            =   -73920
         TabIndex        =   95
         Top             =   2910
         Width           =   2070
      End
   End
   Begin VB.Frame Frame8 
      BackColor       =   &H00C0C0C0&
      Height          =   2205
      Left            =   6675
      TabIndex        =   49
      Top             =   6345
      Width           =   5040
      Begin MSMask.MaskEdBox Perdescnota 
         DataField       =   "percdesc"
         DataSource      =   "datPrimaryrs"
         Height          =   315
         Left            =   1305
         TabIndex        =   51
         Top             =   1455
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalmov 
         Height          =   690
         Left            =   2460
         TabIndex        =   52
         Top             =   990
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   1217
         _Version        =   393216
         ForeColor       =   255
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox DescNota 
         DataField       =   "desconto"
         DataSource      =   "datPrimaryrs"
         Height          =   315
         Left            =   1305
         TabIndex        =   53
         Top             =   1815
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalbruto 
         DataField       =   "totalbruto"
         DataSource      =   "datPrimaryrs"
         Height          =   315
         Left            =   1305
         TabIndex        =   92
         Top             =   1095
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox ValorTotalItens 
         Height          =   315
         Left            =   1305
         TabIndex        =   54
         Top             =   390
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         ForeColor       =   255
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalservicos 
         Height          =   315
         Left            =   1305
         TabIndex        =   55
         Top             =   750
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         ForeColor       =   255
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "TOTAL GERAL"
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
         Height          =   270
         Left            =   2475
         TabIndex        =   61
         Top             =   720
         Width           =   2235
      End
      Begin VB.Label Label2 
         BackColor       =   &H00000000&
         Caption         =   " % Desconto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   60
         Top             =   1485
         Width           =   1230
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   " Vlr. Desconto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   300
         Left            =   75
         TabIndex        =   59
         Top             =   1815
         Width           =   1230
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Total Bruto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   58
         Top             =   1110
         Width           =   1230
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "PRODUTOS"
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
         Height          =   270
         Left            =   75
         TabIndex        =   57
         Top             =   405
         Width           =   1230
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   " SERVIÇOS"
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
         Height          =   255
         Left            =   75
         TabIndex        =   56
         Top             =   780
         Width           =   1230
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "TOTAIS DETALHADOS"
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
         Height          =   315
         Left            =   -45
         TabIndex        =   50
         Top             =   30
         Width           =   5070
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Height          =   2025
      Left            =   345
      TabIndex        =   35
      Top             =   375
      Width           =   5700
      Begin VB.TextBox txtFields 
         DataField       =   "codigo"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   60
         TabIndex        =   111
         Top             =   555
         Width           =   825
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codatendente"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   3
         Left            =   885
         TabIndex        =   0
         Top             =   555
         Width           =   660
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codcliente"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         Left            =   60
         TabIndex        =   4
         Top             =   1605
         Width           =   660
      End
      Begin VB.TextBox dbcombo1 
         DataField       =   "nomecliente"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   720
         TabIndex        =   5
         Top             =   1605
         Width           =   3885
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Cad-F8"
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
         Left            =   4665
         MaskColor       =   &H00000000&
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   1620
         Width           =   960
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "AtendimentoDeServicos.frx":0460
         DataField       =   "nomeatendente"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1545
         TabIndex        =   1
         Top             =   555
         Width           =   3990
         _ExtentX        =   7038
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "dataentrada"
         DataSource      =   "datPrimaryrs"
         Height          =   315
         Left            =   60
         TabIndex        =   2
         Top             =   1110
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "horaentrada"
         DataSource      =   "datPrimaryrs"
         Height          =   315
         Left            =   1275
         TabIndex        =   3
         Top             =   1110
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm"
         PromptChar      =   "_"
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "( 1 ) DADOS DA O.S."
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
         Height          =   285
         Left            =   -30
         TabIndex        =   48
         Top             =   30
         Width           =   5715
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   60
         TabIndex        =   41
         Top             =   885
         Width           =   480
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hora Atend"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   1290
         TabIndex        =   40
         Top             =   885
         Width           =   975
      End
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "OS Nro.:"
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
         Index           =   0
         Left            =   75
         TabIndex        =   39
         Top             =   315
         Width           =   1170
      End
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "Atendente:"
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
         Index           =   4
         Left            =   945
         TabIndex        =   38
         Top             =   315
         Width           =   1125
      End
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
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
         Index           =   5
         Left            =   60
         TabIndex        =   37
         Top             =   1425
         Width           =   990
      End
   End
   Begin VB.Frame famImpressao 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   8340
      TabIndex        =   42
      Top             =   1350
      Width           =   3375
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
         Height          =   600
         Left            =   135
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   255
         Width           =   1695
      End
      Begin VB.OptionButton optImpressora 
         BackColor       =   &H00000000&
         Caption         =   "Bobina (Mini-impressora)."
         Enabled         =   0   'False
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
         Left            =   -30
         TabIndex        =   45
         Top             =   1125
         Visible         =   0   'False
         Width           =   2610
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
         Left            =   240
         TabIndex        =   44
         Top             =   1080
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.CommandButton Command15 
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
         Left            =   1140
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   405
         Width           =   255
      End
      Begin VB.Image Image1 
         Height          =   1350
         Left            =   -765
         Picture         =   "AtendimentoDeServicos.frx":0474
         Top             =   0
         Width           =   4125
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Modelos do Comprovante"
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
         Index           =   9
         Left            =   75
         TabIndex        =   47
         Top             =   180
         Width           =   2265
      End
   End
   Begin VB.CommandButton pagamentos 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Recebimentos"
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
      Left            =   4080
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   8535
      Width           =   1425
   End
   Begin Crystal.CrystalReport carne 
      Left            =   5040
      Top             =   885
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "carne.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   3720
      Top             =   885
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "data"
      DataSource      =   "data7"
      Height          =   450
      Left            =   1890
      TabIndex        =   27
      Top             =   7500
      Visible         =   0   'False
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   794
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H0000FFFF&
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
      Height          =   330
      Left            =   6765
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   8535
      Width           =   1245
   End
   Begin VB.TextBox Cotacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   870
      TabIndex        =   24
      Top             =   1155
      Width           =   1425
   End
   Begin VB.TextBox TECLAENTER 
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
      Left            =   2655
      TabIndex        =   23
      Text            =   "S"
      Top             =   1575
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.TextBox consultacliente 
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
      Left            =   2295
      TabIndex        =   18
      Top             =   1215
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   1845
      Top             =   4425
   End
   Begin VB.TextBox estoque 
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
      Left            =   1785
      TabIndex        =   17
      Top             =   1275
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.TextBox cPermiteDesconto 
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
      Left            =   3240
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   1245
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton Command9 
      Caption         =   " Clientes F8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4515
      Picture         =   "AtendimentoDeServicos.frx":3224
      TabIndex        =   15
      Top             =   1200
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H0000FFFF&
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
      Height          =   330
      Left            =   9255
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   8535
      Width           =   1245
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Gravar - F3"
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
      Left            =   8010
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   8535
      Width           =   1245
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H0000FFFF&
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
      Height          =   330
      Left            =   10500
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   8535
      Width           =   1245
   End
   Begin VB.TextBox DescC 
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
      Left            =   3015
      TabIndex        =   19
      Text            =   "Text3"
      Top             =   1215
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox DescD 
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
      Left            =   3660
      TabIndex        =   20
      Text            =   "Text3"
      Top             =   1200
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   2655
      Top             =   1095
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensAcrescentados where codigo is null"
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
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   1575
      Top             =   975
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from clientes where codigo = null order by nome "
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   1380
      Top             =   1155
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Atendimento where codigo=null"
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
   Begin MSAdodcLib.Adodc data5 
      Height          =   330
      Left            =   2835
      Top             =   1200
      Width           =   1710
      _ExtentX        =   3016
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
      RecordSource    =   "select * from pagtoServico where codigo is null"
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   2070
      Top             =   1215
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from parcServico where codigo is null"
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
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   3015
      Top             =   1575
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from vendedor order by nome"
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
   Begin MSAdodcLib.Adodc tabela 
      Height          =   360
      Left            =   2415
      Top             =   1215
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensacrescentados where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   345
      Left            =   1575
      Top             =   975
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin MSAdodcLib.Adodc data11 
      Height          =   345
      Left            =   1335
      Top             =   1215
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from [TiposdePagamentos]"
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
   Begin MSAdodcLib.Adodc DadosMov 
      Height          =   360
      Left            =   1575
      Top             =   1215
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosmoviEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMoviEstoque 
      Height          =   360
      Left            =   1575
      Top             =   1215
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   360
      Left            =   1575
      Top             =   1575
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   360
      Left            =   3450
      Top             =   975
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ARECEBER where codigo=null"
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   360
      Left            =   735
      Top             =   1215
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin MSAdodcLib.Adodc historico 
      Height          =   360
      Left            =   1815
      Top             =   975
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from moviSituCH where chaveunica=null"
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   390
      Left            =   1335
      Top             =   1215
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cartoes"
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
   Begin MSAdodcLib.Adodc DadosCartao 
      Height          =   390
      Left            =   1845
      Top             =   1575
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from VendaCartao where idunico=null"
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
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   330
      Left            =   2055
      Top             =   1575
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      RecordSource    =   "select * from ParcVendaCartao where CodigoId=null"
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   1440
      Top             =   1095
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from feriados dataferiado=null"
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   1215
      Top             =   1215
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TabParcPagto where idunico=null"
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   3510
      Top             =   1230
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TabeladePreco"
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
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   4785
      TabIndex        =   26
      Top             =   1185
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   2790
      Top             =   1200
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   360
      Left            =   2535
      Top             =   975
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from abrircaixa where codigo=null"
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
   Begin MSAdodcLib.Adodc aliquotas 
      Height          =   345
      Left            =   3900
      Top             =   1140
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Aliquotas"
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
   Begin MSAdodcLib.Adodc CANCELAMENTO 
      Height          =   360
      Left            =   855
      Top             =   1095
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from CANCELAMENTO where codigo=null"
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
   Begin VB.TextBox naofaz 
      Height          =   360
      Left            =   3180
      TabIndex        =   31
      Text            =   "Text3"
      Top             =   1155
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSAdodcLib.Adodc ItensServ 
      Height          =   345
      Left            =   4110
      Top             =   1170
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensParaServico where codigo is null"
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
   Begin MSAdodcLib.Adodc RespServItens 
      Height          =   345
      Left            =   3360
      Top             =   1260
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ResponsaveisServico where codigo is null"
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
   Begin MSAdodcLib.Adodc ServRealizados 
      Height          =   345
      Left            =   2580
      Top             =   1020
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ServicosRealizados where codigo is null"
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
   Begin MSAdodcLib.Adodc TabelaItensServ 
      Height          =   345
      Left            =   660
      Top             =   1185
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensservicos where codigo is null"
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
   Begin VB.TextBox CPFCLIENTE 
      BackColor       =   &H00000000&
      ForeColor       =   &H80000005&
      Height          =   315
      Left            =   4065
      TabIndex        =   29
      Top             =   1095
      Width           =   1950
   End
   Begin MSAdodcLib.Adodc TabelaServicos 
      Height          =   345
      Left            =   2010
      Top             =   1110
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TabeladeServicos where codigo is null"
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
   Begin MSAdodcLib.Adodc tabela2 
      Height          =   360
      Left            =   2835
      Top             =   1095
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ServicosRealizados where codigo=null"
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
   Begin MSAdodcLib.Adodc RespItensAcrescentados 
      Height          =   345
      Left            =   1035
      Top             =   1290
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ResponsaveisItensAcrescentados where codigo is null"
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
   Begin MSAdodcLib.Adodc Responsaveis 
      Height          =   345
      Left            =   2145
      Top             =   1065
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Responsaveis"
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
   Begin VB.TextBox IdServico 
      DataField       =   "idunico"
      DataSource      =   "ServRealizados"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1575
      TabIndex        =   33
      Top             =   825
      Width           =   780
   End
   Begin VB.TextBox idItem 
      DataField       =   "idunico"
      DataSource      =   "data1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1920
      TabIndex        =   34
      Top             =   1245
      Width           =   630
   End
   Begin MSAdodcLib.Adodc ItensServ2 
      Height          =   345
      Left            =   2175
      Top             =   1170
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensParaServico where codigo is null"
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
   Begin Crystal.CrystalReport os 
      Left            =   -180
      Top             =   8895
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "OrdemDeServico.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc RespProdutosAcrescentados 
      Height          =   345
      Left            =   2490
      Top             =   1260
      Width           =   1710
      _ExtentX        =   3016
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ResponsaveisProduto where codigo is null"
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
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Responsavel(eis) pelo(s) Serviço(s)"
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
      Height          =   240
      Left            =   2085
      TabIndex        =   32
      Top             =   7620
      Visible         =   0   'False
      Width           =   3195
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   15
      Top             =   8775
      Width           =   12060
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8985
      Left            =   11800
      Top             =   0
      Width           =   255
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8970
      Left            =   0
      Top             =   0
      Width           =   195
   End
   Begin VB.Label tipodocumento 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DinnamuS - Ordem de Serviço"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   210
      TabIndex        =   21
      Top             =   0
      Width           =   2895
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   0
      Top             =   -165
      Width           =   11985
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar CPF:"
      Height          =   255
      Index           =   3
      Left            =   2805
      TabIndex        =   28
      Top             =   1080
      Width           =   1545
   End
End
Attribute VB_Name = "AtendimentoServicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Public bNaoInserirRegistroNovo As Boolean
Private saidagrade As Integer
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer
Public bDesceLinhaNoGrid As Boolean
Public BLimpaBuffer As Boolean
Public vCodigoControleCX  As String 'Codigo de controle para a identificação dos lançamentos no caixa
Public nParcelasAReceber As Integer
Public dPrimeiroVencimento As Date
                

 
Private Sub btImprimir_Click()
On Error GoTo Erro
        
        If Len(Trim(txtFields(0))) = 0 Then Exit Sub
 
        Dim vTotalLinhas As Integer
        Dim strValor As String
        Dim strImpresso As String
        If optImpressora(0).Value = True Then
             
                Dim vPortaImpressora As String
                'vPortaImpressora = Replace(GetImpressoraComprovante(), ":", "")
                vPortaImpressora = "c:\arqimp.txt"
                If Len(Trim(vPortaImpressora)) > 0 Then
                    Open Trim(vPortaImpressora) For Output As #1
                Else
                    Open "LPT1" For Output As #1
                End If
                Print #1, ""
                Print #1, "Controle de Atendimento nº" & datPrimaryrs.Recordset!Codigo
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, "DATA: " & CStr(Format(datPrimaryrs.Recordset!DATAENTRADA, "dd/mm/yyyy")) & " HORA " & datPrimaryrs.Recordset!HORAENTRADA
                
                Print #1, "----------------------------------------------"
                Print #1, "Responsável: " & IIf(IsNull(Trim(datPrimaryrs.Recordset!nomeatendente)) = True, "", datPrimaryrs.Recordset!nomeatendente)
                Print #1, "CLIENTE    : " & IIf(IsNull(Trim(datPrimaryrs.Recordset!NomeCliente)) = True, "", datPrimaryrs.Recordset!NomeCliente)
                
                
                 If ItensServ.Recordset.RecordCount > 0 Then
                    Print #1, ""
                    Print #1, "----------------------------------------------"
                    Print #1, "****         ITENS EM ATENDIMENTO         ****"
                    Print #1, "----------------------------------------------"
                    Print #1, "DESCRICAO                           QUANTIDADE"
                    Print #1, "----------------------------------------------"
                    
                     
                    With ItensServ.Recordset
                         .MoveFirst
                         While Not .EOF
                                cDescricao = Padl(IIf(IsNull(!Codigo), " ", Trim(!Codigo)), 3, " ")
                                cDescricao = cDescricao & "  " & Trim(Left(Trim(!NOMEITEM), 25))
                                strValor = Padl(IIf(IsNull(!qT), 0, !qT), 0)
                                cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                                cDescricao = cDescricao & strValor
                                Print #1, cDescricao
                                .MoveNext
                         Wend
                         End With
                         Print #1, ""
                 End If
                
                
                If ServRealizados.Recordset.RecordCount > 0 Then
                    Print #1, ""
                    Print #1, "----------------------------------------------"
                    Print #1, "****      ATENDIMENTOS REALIZADOS         ****"
                    Print #1, "----------------------------------------------"
                    Print #1, "DESCRICAO          QUANTIDADE    PRECO   TOTAL"
                    Print #1, "----------------------------------------------"
                    
                    
                    With ServRealizados.Recordset
                         .MoveFirst
                         Dim nTotalAtendimento As Currency
                         nTotalAtendimento = 0
                         While Not .EOF
                                    strImpresso = ""
                                    'strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                                    Print #1, !NOMEITEM
                                    strQtd = Padr(IIf(IsNull(!qT), " ", !qT), 3, " ")
                                    nTotalItens = nTotalItens + !qT
                                    strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                                    strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                                    strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                                    strImpresso = strImpresso & strQtd
                                    strImpresso = strImpresso & Space(37 - (Len(strImpresso) + Len(strValor)))
                                    strImpresso = strImpresso & strValor
                                    strImpresso = strImpresso & Space(45 - (Len(strImpresso) + Len(strValorTotal)))
                                    strImpresso = strImpresso & strValorTotal
                                    nTotalAtendimento = nTotalAtendimento + IIf(IsNull(!Total), 0, !Total)
                                    
                                    
                                    
                                    Print #1, strImpresso
                                    .MoveNext
                         Wend
                         Print #1, "----------------------------------------------"
                         Print #1, "TOTAL EM ATENDIMENTOS REALIZADOS R$ " & Padl(IIf(IsNull(nTotalAtendimento), 0, Format(nTotalAtendimento, "###,##0.00")), 10)
                         Print #1, "----------------------------------------------"
                         End With
                    
                 End If

                
                
                
                If Data1.Recordset.RecordCount > 0 Then
                    Print #1, ""
                    Print #1, "----------------------------------------------"
                    Print #1, "****   PRODUTOS ACRESC. AO ATENDIMENTO    ****"
                    Print #1, "----------------------------------------------"
                    Print #1, "DESCRICAO          QUANTIDADE    PRECO   TOTAL"
                    Print #1, "----------------------------------------------"
                     
                    Dim nTotalProdutosAtendimento As Currency
                    nTotalProdutosAtendimento = 0
                    With Data1.Recordset
                         .MoveFirst
                         While Not .EOF
                                
                                    strImpresso = ""
                                    'strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                                    Print #1, !descricao
                                    strQtd = Padr(IIf(IsNull(!quantidade), " ", !quantidade), 3, " ")
                                    nTotalItens = nTotalItens + !quantidade
                                    strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                                    strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                                    strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                                    strImpresso = strImpresso & strQtd
                                    strImpresso = strImpresso & Space(37 - (Len(strImpresso) + Len(strValor)))
                                    strImpresso = strImpresso & strValor
                                    strImpresso = strImpresso & Space(45 - (Len(strImpresso) + Len(strValorTotal)))
                                    strImpresso = strImpresso & strValorTotal
                                    nTotalProdutosAtendimento = nTotalProdutosAtendimento + IIf(IsNull(!Total), 0, !Total)
                                    Print #1, strImpresso
                                
                                    .MoveNext
                         Wend
                         Print #1, "----------------------------------------------"
                         Print #1, "TOTAL EM PROD. DO ATENDIMENTOS R$ " & Padl(IIf(IsNull(nTotalProdutosAtendimento), 0, Format(nTotalProdutosAtendimento, "###,##0.00")), 10)
                         Print #1, "----------------------------------------------"
                     End With
                 End If
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "TOTAL BRUTO -----------------> R$ " & Padl(IIf(IsNull(totalbruto), 0, Format(totalbruto, "###,##0.00")), 10)
                Print #1, "DESCONTO(-) -----------------> R$ " & Padl(IIf(IsNull(DescNota), 0, Format(DescNota, "###,##0.00")), 10)
                Print #1, "TOTAL LIQUIDO----------------> R$ " & Padl(IIf(IsNull(totalmov), 0, Format(totalmov, "###,##0.00")), 10)
                Print #1, "----------------------------------------------"
                Print #1, "VALOR PAGO   ----------------> R$ " & Padl(IIf(IsNull(vlinformado), 0, Format(vlinformado, "###,##0.00")), 10)
                Print #1, "VALOR A RECEBER--------------> R$ " & Padl(IIf(IsNull(vlAreceber), 0, Format(vlAreceber, "###,##0.00")), 10)
                Print #1, "----------------------------------------------"
                Print #1, "PREVISAO DE ENTREGA " & PrevEntrega & " - " & horaprevista
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, "    --------------------------------------    "
                Print #1, "       Responsável: " & IIf(IsNull(Trim(datPrimaryrs.Recordset!nomeatendente)) = True, "", datPrimaryrs.Recordset!nomeatendente)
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
             
        ElseIf optImpressora(1).Value = True Then
                ret = os.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
                os.SelectionFormula = "{atendimento.codigo}=" & Val(txtFields(0))
                os.RetrieveDataFiles
                os.Destination = crptToWindow
                os.Action = 1

        End If
         
        Exit Sub
Erro:
        MsgBox Err.Description
        Resume Next

End Sub





 

Private Sub cmdPrevisaoEntrega_Click()
On Error GoTo kfjdkjfkd

 
ConsultaAtendimento.atend.RecordSource = "select * from atendimento where previsaoentrega='" & Format(dtPrevisao.Value, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao='Em Execução' and codigo<>" & txtFields(0)
ConsultaAtendimento.atend.Refresh

With ConsultaAtendimento.atend.Recordset
     If .RecordCount > 0 Then
         If MsgBox("Foram Localizadas ORDEM DE SERVIÇO  " & Repli(vbCrLf, 2) & "Com previsão de Entrega para o Dia " & dtPrevisao.Value & Repli(vbCrLf, 2) & "Deseja consultar esta ORDENS DE SERVIÇO? ", vbInformation + vbYesNo) = vbYes Then
            naofaz = "S"
            ConsultaAtendimento.Situacao = "EM EXECUÇÃO"
            ConsultaAtendimento.Show 1
         End If
     Else
        HoraEntrega.SetFocus
     End If
End With
      
 


Exit Sub
kfjdkjfkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdApagarRespProduto_Click()
On Error GoTo skjsjksd
             
            With RespProdutosAcrescentados.Recordset
                 If .AbsolutePosition > 0 Then
                 If Len(!IDUNICO) > 0 Then
                    .Delete
                    RespProdutosAcrescentados.Refresh
                    If .RecordCount = 0 Then
                       .AddNew
                       !Codigo = Val(txtFields(0))
                       .Update
                       RespProdutosAcrescentados.Refresh
                    End If
                  End If
                  End If
            End With
            
            Exit Sub
skjsjksd:
            MsgBox Err.Description
            Resume Next
        
End Sub

Private Sub cmdApagarRespServ_Click()

On Error GoTo skjsjksd
             
            With RespServItens.Recordset
                 If .AbsolutePosition > 0 Then
                 If Len(!IDUNICO) > 0 Then
                    .Delete
                    RespServItens.Refresh
                    If .RecordCount = 0 Then
                       .AddNew
                       !Codigo = Val(txtFields(0))
                       .Update
                       RespServItens.Refresh
                    End If
                  End If
                  End If
            End With
            
            Exit Sub
            
skjsjksd:
            MsgBox Err.Description
            Resume Next

End Sub

Private Sub cmdConsultaOS_Click()

naofaz = "S"
ConsultaAtendimento.Show 1
SomaItens (1)
SomaItens (2)
SomaTotaisFormas
If Not IsDate(dataConclusao) Then
   dataConclusao.Enabled = False
Else
   dataConclusao.Enabled = True
End If

If Not IsDate(DataEntrega) Then
   DataEntrega.Enabled = False
   HoraEntregaOS.Enabled = False
Else
   DataEntrega.Enabled = True
   HoraEntregaOS.Enabled = True
End If
If txtStatus = "Aberto" Or txtStatus = "Em Execução" Then
    nRet = VerificaAcesso("OS-Caixa")
    nRet2 = VerificaAcesso("OS-Atendente")
    Ativar_DesativarDigitacao False
    
    If nRet > 0 And nRet2 > 0 Then
       Ativar_DesativarDigitacao True
       Exit Sub
    End If
    If nRet2 = 1 Then
        Ativar_DesativarDigitacaoPorPerfil ("Atendente")
        Exit Sub
    End If
    
    If nRet = 1 Then
        Ativar_DesativarDigitacaoPorPerfil ("Caixa")
        Exit Sub
    End If
Else
    dataConclusao.Enabled = True
   Ativar_DesativarDigitacao False
   DataEntrega.Enabled = False
   dataConclusao.Enabled = False
   Ativar_DesativarDigitacaoPorPerfil ("Caixa")
End If
 
End Sub

Private Sub codpg_GotFocus()
Me.KeyPreview = False
BLimpaBuffer = False
If CCur(vlAreceber) = 0 Then MsgBox "Não é possivel realizar nenhum recebimento. O saldo a receber é [ 0 ].", vbInformation: FramaFormasDePagamentos.Visible = False: Exit Sub

End Sub

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
   
   With data11.Recordset
        If Len(Trim(codpg)) > 0 Then .MoveFirst
        codpg = !Codigo
        
        data11.Recordset.MoveFirst
        data11.Recordset.Find ("codigo='" & codpg & "'")
        If Not .EOF Then
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
If KeyCode = 27 Then
    FramaFormasDePagamentos.Visible = False
    Exit Sub
End If
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   If data11.Recordset.RecordCount > 0 Then
      data11.Recordset.MoveFirst
   End If
   grdDataGrid.SetFocus
End If


Exit Sub
skjkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Command1_Click()
Command9_Click

End Sub


 

Private Sub Command10_Click()
 On Error GoTo skjsjksd
        
                  With ItensServ.Recordset
                       If .AbsolutePosition > 0 Then
                         
                            .Delete
                            ItensServ.Refresh
                         
                     End If
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    SomaItens (2)
            Exit Sub
skjsjksd:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Command11_Click()
            On Error GoTo DFKDFKJ
            If txtStatus = "Aberto" Then
               MsgBox "Não é possível encerrar OS em Aberto !!!!", vbInformation
               Exit Sub
            End If
            If Not IsDate(dataConclusao) Then
               If CCur(vlAreceber) > 0 Then
                  MsgBox "Existe " & Format(vlAreceber, "R$ ##,##0.00") & " EM ABERTO. " & vbCrLf & vbCrLf & "Para executar o procedimento de  C O N C L U S Ã O  é necessário efetuar  a Q U I T A Ç Ã O  D A   O. S.", vbInformation
                  Exit Sub
               Else
                 dataConclusao.Enabled = True
                 If MsgBox("Você iniciou o prodimento de CONCLUSÃO DA O.S." & Repli(vbCrLf, 2) & "Confirma a conclusão do atendimento nº << " & txtFields(0) & " >> no Dia " & Date, vbYesNo + vbInformation, "Conclução do Serviço") = vbYes Then dataConclusao = Date
               End If
            Else
                           
               dataConclusao.Enabled = True
               dataConclusao.SetFocus
            End If
            
            
            Exit Sub
DFKDFKJ:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Command12_Click()
On Error GoTo DKJSKJS

           If Not IsDate(DataEntrega) Then
               If CCur(vlAreceber) > 0 Then
                  MsgBox "Existe " & Format(vlAreceber, "R$ ##,##0.00") & " EM ABERTO. " & vbCrLf & vbCrLf & "Para executar o procedimento de  E N T R E G A  é necessário efetuar  a  Q U I T A Ç Ã O  D A   O. S.", vbInformation
                  Exit Sub
               Else
                 If Not IsDate(dataConclusao) Then
                    MsgBox "Para executar o procedimento de  E N T R E G A  é necessário efetuar  o procedimento de  Q U I T A Ç Ã O  D A  O. S.", vbInformation
                    Exit Sub
                 End If
                 DataEntrega.Enabled = True
                 HoraEntregaOS.Enabled = True
                 If MsgBox("Você iniciou o prodimento de ENTREGA DA O.S." & Repli(vbCrLf, 2) & "Confirma a Entrega da O.S. nº << " & txtFields(0) & " >> no Dia " & Date & " ?", vbYesNo + vbInformation, "Entrega do Serviço") = vbYes Then
                    DataEntrega = Date
                    HoraEntregaOS = Time
                 End If
               End If
            Else
               DataEntrega.Enabled = True
               HoraEntregaOS.Enabled = True
               DataEntrega = Date
               DataEntrega.SetFocus
            End If
            
Exit Sub
DKJSKJS:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Command13_Click()
On Error GoTo kfjdfkd
If Data1.Recordset.RecordCount > 0 And Data1.Recordset.AbsolutePosition > 0 Then
    If Not Controlador_ConcluirTodosServicos(txtFields(0), datPrimaryrs.ConnectionString, 2) Then
       MsgBox cMensagemProcedimentoNaoConcluido, vbInformation
    Else
       RespProdutosAcrescentados.Refresh
       MsgBox cMensagemProcedimentoOK, vbInformation
    End If
End If
Exit Sub
kfjdfkd:
End Sub


Private Sub Command14_Click()
On Error GoTo asdasdsah

If RespProdutosAcrescentados.Recordset.RecordCount > 0 And RespProdutosAcrescentados.Recordset.AbsolutePosition > 0 Then
    
   If IsNull(RespProdutosAcrescentados.Recordset!codresponsavel) Then
       MsgBox "Esta função necessita, inicialmente,  que UM RESPONSÁVEL SEJA ESCOLHIDO!!", vbInformation
       Exit Sub
   End If
   If Not Controlador_AtribuirRespPadrao(txtFields(0), RespProdutosAcrescentados.Recordset!codresponsavel, RespProdutosAcrescentados.Recordset!nome, datPrimaryrs.ConnectionString, 2, Data1.Recordset!IDUNICO) Then
      MsgBox cMensagemProcedimentoNaoConcluido, vbInformation
   Else
      MsgBox cMensagemProcedimentoOK, vbInformation
   End If
   
End If




Exit Sub
asdasdsah:
MsgBox Err.Description
        
End Sub


Private Sub Command15_Click()
    famImpressao.Visible = False
   cmdAdd_Click
   
End Sub

Private Sub Command16_Click()
MudarPrecoProdutos
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd

Dim bRetornoProcedimento As Boolean

With data5.Recordset
    
    If .AbsolutePosition > 0 And .RecordCount > 0 Then
       If !controlecx <> vCodigoControleCX Then
           MsgBox "Não é possivel excluir um registro de movimentação de Caixa" & vbCrLf & "Realizado dentro de outra Abertura" & vbCrLf & vbCrLf & "A Operação não foi realizada !!!", vbInformation
           Exit Sub
       End If
       If MsgBox("Confirma as exclusão do Registro de Recebimento em Caixa?", vbInformation + vbYesNo, "Exclusão de Registro de Caixa") = vbNo Then Exit Sub
       InicializaConexao (datPrimaryrs.ConnectionString)
       
       bRetornoProcedimento = Atendimento_ExcluirFormaPagamento_OS(Trim(txtFields(0)) & "-" & Trim(CStr(!IDUNICO)), Form1.lojaAtual.Recordset!Codigo, IIf(IsNull(!Situacao), "", !Situacao), IIf(IsNull(!controle), "", !controle))
       
       If bRetornoProcedimento Then
          txtStatus = "Em Execução"
          dataConclusao = "01/01/1900"
       End If
       
       TerminaConexao Not bRetornoProcedimento
       
       If bRetornoProcedimento Then data5.Refresh: data7.Refresh: SomaTotaisFormas
       
    End If
End With

Exit Sub

sjksjkd:

MsgBox Err.Description
 
             
End Sub
Function MudarPrecoProdutos()
On Error GoTo dkfdkj
   With tabeladepreco.Recordset
       
        .MoveNext
        If .EOF Then
           .MoveFirst
        End If
        
        TABELAATIVA = tabeladepreco.Recordset!chaveunica
        tabelaPrecoAtiva = !descricao
        
        With Data1.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                      If IsNumeric(Data1.Recordset!CODITEM) Then
                      
                         ItensMoviEstoque.RecordSource = "SELECT itenstabelapreco.precovenda as Venda FROM itenstabelapreco where itenstabelapreco.codigoproduto=" & Data1.Recordset!CODITEM & "  AND itenstabelapreco.codigo=" & Val(TABELAATIVA)
                         ItensMoviEstoque.Refresh
                         !Preco = ItensMoviEstoque.Recordset!Venda
                         '!tabela = tabelaPrecoAtiva
                         !Total = ItensMoviEstoque.Recordset!Venda * Data1.Recordset!quantidade - IIf(IsNull(Data1.Recordset!descv), 0, Data1.Recordset!descv)
                         .Update
                         
                      End If
                      .MoveNext
                      'dbgrid1_KeyUp 13, 0
                Wend
                .MoveFirst
                DBGRID1.SetFocus
             End If
        End With
        DBGRID1.Refresh
        SomaItens (1)
        SomaItens (2)
        
   End With
Exit Function
dkfdkj:
MsgBox Err.Description
Resume Next
  
End Function
Function ExcluirItens(nIdProdutoOS As Long, nCodigoProduto As Long, nCodigoVendas As Long, nLoja As Integer, nQt As Currency, cSituacaoEstoque As String) As Boolean
On Error GoTo sdksjkj
Dim bSituacao As Boolean
InicializaConexao datPrimaryrs.ConnectionString

bSituacao = ExcluirItem_OS(nIdProdutoOS, nCodigoProduto, nCodigoVendas, nLoja, nQt, cSituacaoEstoque)

TerminaConexao Not bSituacao

ExcluiItens = bSituacao

Exit Function
sdksjkj:

End Function
Function ExcluirItem_OS(nIdUnicoProdutoOs As Long, nCodigoProduto As Long, nCodigoVenda As Long, nLoja As Integer, nQt As Currency, cSituacaoEstoque As String) As Boolean
On Error GoTo skjdak
Dim bSituacao As Boolean
Dim nCodigoMov As Long

If cSituacaoEstoque = "Estoque OK" Then
    nCodigoMov = Atendimento_CriaDetalheMovimentacao(11, nCodigoVenda, nLoja)
    
    If nCodigoMov = 0 Then Exit Function
    
    If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, nCodigoProduto, "11", "Entrada por Estorno", "E", Date, nQt, nLoja) Then Exit Function
    
    If Not Atendimento_BaixaEstoque(nCodigoProduto, nQt, "E") Then Exit Function
End If

cnConexaoUniversal.Execute "delete from ItensAcrescentados where idunico=" & nIdUnicoProdutoOs

ExcluirItem_OS = True

Exit Function
skjdak:
MsgBox "NÃO FOI POSSIVEL CONCLUIR O PROCEDIMENTO DE EXCLUSÃO" & " - " & Err.Description, vbInformation

End Function
Private Sub Command3_Click()
On Error GoTo skjsjksd
                  With Data1.Recordset
                       If .AbsolutePosition > 0 Then
                        If Len(!IDUNICO) > 0 Then
                           
                            If ExcluirItens(!IDUNICO, IIf(IsNull(!CODITEM), 0, !CODITEM), CDbl(txtFields(0)), Form1.lojaAtual.Recordset!Codigo, IIf(IsNull(!quantidade), 0, !quantidade), IIf(IsNull(!Situacao), "Estoque Pendente", !Situacao)) Then
                               Exit Sub
                            Else
                               Data1.Refresh
                            End If

                             If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(txtFields(0))
                                .Update
                                Data1.Refresh
                                
                             End If
                      
                        End If
                        End If
                     
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    SomaItens (1)
            Exit Sub
skjsjksd:
            MsgBox Err.Description
            Resume Next
        
            
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

 

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Command5_Click()
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
End Sub


Private Sub Command4_Click()
      On Error GoTo skjsjksd
        
                  With ServRealizados.Recordset
                       If .AbsolutePosition > 0 Then
                        If Len(!IDUNICO) > 0 Then
                            .Delete
                            ServRealizados.Refresh
                            If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(txtFields(0))
                                .Update
                                Data1.Refresh
                             End If
                      
                        End If
                        End If
                
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    SomaItens (2)
            Exit Sub
skjsjksd:
            MsgBox Err.Description
            Resume Next
        
End Sub

Private Sub Command7_Click()
On Error GoTo kfjdfkd
If RespServItens.Recordset.RecordCount > 0 And RespServItens.Recordset.AbsolutePosition > 0 Then
    If Not Controlador_ConcluirTodosServicos(txtFields(0), datPrimaryrs.ConnectionString, 1) Then
       MsgBox cMensagemProcedimentoNaoConcluido, vbInformation
    Else
       RespServItens.Refresh
       MsgBox cMensagemProcedimentoOK, vbInformation
    End If
End If

Exit Sub
kfjdfkd:
 
End Sub

Private Sub Command61_Click()

On Error GoTo Erro
 
        naofaz = "S"
        ConsultaCaixa.Show 1
        If DBGRID1.Enabled = True Then
           DBGRID1.SetFocus
        End If
  
Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command67_Click()

        naofaz = "S"
        Caixa.Show 1
        If DBGRID1.Enabled = True Then
          DBGRID1.SetFocus
        End If
 
End Sub

 

Private Sub Command6_Click()
On Error GoTo asdasdsah

If RespServItens.Recordset.RecordCount > 0 And RespServItens.Recordset.AbsolutePosition > 0 Then
    
   If IsNull(RespServItens.Recordset!codresponsavel) Then
       MsgBox "Esta função necessita, inicialmente,  que UM RESPONSÁVEL SEJA ESCOLHIDO!!", vbInformation
       Exit Sub
   End If
   If Not Controlador_AtribuirRespPadrao(txtFields(0), RespServItens.Recordset!codresponsavel, RespServItens.Recordset!nome, datPrimaryrs.ConnectionString, 1, ServRealizados.Recordset!IDUNICO) Then
      MsgBox cMensagemProcedimentoNaoConcluido, vbInformation
   Else
      MsgBox cMensagemProcedimentoOK, vbInformation
   End If
   
End If




Exit Sub
asdasdsah:
MsgBox Err.Description

End Sub

Private Sub Command8_Click()


On Error GoTo sajdasdhj

nRet = VerificaAcesso("OS-Caixa")
If nRet = 0 Then Exit Sub
 
If CCur(totalmov) > 0 Then
            If dbcombo1 = "** Consumidor **" Then
               data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(DESCRICAO)='AVISTA' and loja=" & Form1.lojaAtual.Recordset!Codigo
            Else
                data11.RecordSource = "select * from [TiposdePagamentos] where destino<>'Contas a Pagar' and destino<>'Cheques Emitidos' AND destino<>'Pagto Cartao' AND destino<>'Saida Caixa' and loja=" & Form1.lojaAtual.Recordset!Codigo
            End If
            data11.Refresh
  FramaFormasDePagamentos.Visible = True
   codpg.SetFocus
    
    'grdDataGrid.SetFocus
Else
   MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If
sajdasdhj:
Exit Sub
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
            'cNomeCliAtual = dbcombo1
            'nCodCliAtual = Trim(txtFields(2))
            'UltimasCompras.Show 1
            'MsgBox "Pressione qualquer tecla"
            'consultacliente = "teste"
            naofaz = "S"
            cadclientes.CODCONSULTA = txtFields(2)
            cadclientes.Show 1
            
            
            'If nCodCliAtual <> 0 Then
            '   dbcombo1 = cNomeCliAtual
            '
            'End If
            
            
End Sub


Private Sub Data1_Reposition()
            Data1.Caption = "Registro " & Data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub Data10_Reposition()
             'If tabeladegrades.Recordset.RecordCount > 0 Then
             If data10.Recordset.AbsolutePosition + 1 > 0 Then
           
             End If
             'End If
              naoletecla = 0

End Sub

Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then
    
   datPrimaryrs.RecordSource = "select * from dadosorc where codigoorcamento=" & Val(Cotacao)
   datPrimaryrs.Refresh
   With datPrimaryrs.Recordset
        If .RecordCount = 0 Then
           MsgBox "Cotação não cadastrada !!!!!"
           Cotacao = ""
        Else
        txtFields(2).SetFocus
        txtFields(2).SelStart = 0
        txtFields(2).SelLength = Len(txtFields(2))
        
                    tabela.RecordSource = "Select * from itensorc where codigo=" & Val(txtFields(0))
                    tabela.Refresh
            
                    totalmov = 0
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                        totalbruto = totalmov
                         End If
                    End With
        End If
        
   End With
End If
Exit Sub

errork:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Data9_Reposition()
 'GRADEPRODUTOS.RecordSource = "select * from itensgradeproduto where codigo='" & Data9.Recordset!Codigo & "'"
 '              GRADEPRODUTOS.Refresh
End Sub

Private Sub datPrimaryRs_Reposition()
 
            datPrimaryrs.Caption = "Registro " & datPrimaryrs.Recordset.AbsolutePosition + 1
            If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
               
                    
                 

               
               data7.RecordSource = "select * from parcorc where codigo='" & txtFields(0) & "'"
               data7.Refresh
               
               data5.RecordSource = "select * from pagtoorc where codigo='" & txtFields(0) & "'"
               data5.Refresh
               With Data1.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                                
                             totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                             .MoveNext
                       Wend
                       
                       If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
                         If Len(Trim(DescNota)) = 0 Then
                           
                               DescNota = 0
                          
                         End If
                         totalmov = totalmov - DescNota
                       End If
                   Else
                        totalmov = 0
                   End If
               End With
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            Resume Next
            

End Sub

 

Private Sub cpfcliente_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
        
           Data4.RecordSource = "SELECT * FROM CLIENTES WHERE CPF='" & Trim(CPFCLIENTE) & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           Data4.Refresh
           
           With Data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "CPF não cadastrado !!!!!!", vbInformation
                    CPFCLIENTE = ""
                Else
                    txtFields(2) = !Codigo
                    dbcombo1 = !nome
                    txtFields(2).SetFocus
                    SendKeys "{ENTER}"
                End If
           End With
        End If
Exit Sub
skjdaskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dataConclusao_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 Then
    
End If
End Sub

Private Sub dataEntrega_GotFocus()
  
If Not IsDate(DataEntrega) Then
  
     DataEntrega = Date
       
End If
End Sub

Private Sub dataEntrega_KeyPress(KeyAscii As Integer)
On Error GoTo dfkdfkjdf
If KeyAscii = 13 Then
    
   
   If CCur(vlAreceber) > 0 Then
      MsgBox "Existem um saldo devedor de R$ " & Format(vlAreceber, "#0.00") & " Efetue o recebimento. ", vbInformation, "Saldo Devedor"
      
   Else
      cmdUpdate.SetFocus
   End If
End If

Exit Sub

dfkdfkjdf:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DataGrid1_GotFocus()

On Error GoTo kjdjkdkj

With ItensServ.Recordset
     If .RecordCount = 0 And Len(Trim(txtFields(0))) > 0 Then
        .AddNew
        !Codigo = Val(txtFields(0))
       ' !ENTREGUE = "EM ABERTO"
        .Update
        .MoveFirst
        ItensServ.Refresh
     End If
     
End With
DataGrid1.BackColor = &HFFFFFF


Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo dkfdfk
              
          If KeyAscii = 13 Then
              If DataGrid1.Col = 0 Then
               
                  With ItensServ.Recordset
                       nTotal = .RecordCount
                       If .RecordCount > 0 And .AbsolutePosition > 0 Then
                            nRegistroatual = .AbsolutePosition
                            .Update
                            .Requery
                            If nTotal = nRegistroatual Then
                               .MoveLast
                            Else
                               .Move nRegistroatual - 1, 1
                            End If
                       End If
                   End With
                   If ItensServ.Recordset.AbsolutePosition <= 0 Then Exit Sub
                   If IsNull(ItensServ.Recordset!NOMEITEM) = True Then
                      If VerSeDaParaIrAdiante(0) Then
                         ItensServ.Refresh
                         DataGrid3.SetFocus
                         sstab1.Tab = 1
                         SendKeys "{right}" + "{left}"
                      Else
                         DataGrid1.SetFocus
                         If ItensServ.Recordset.RecordCount > 0 Then ItensServ.Recordset.MoveLast
                         DataGrid1_GotFocus
                         
                      End If
                      Exit Sub
                   Else
                      If Len(Trim(ItensServ.Recordset!NOMEITEM)) = 0 Then
                         ItensServ.Recordset.Delete
                         ItensServ.Refresh
                         sstab1.Tab = 1
                         DataGrid3.SetFocus
                         SendKeys "{right}" + "{left}"
                         Exit Sub
                      End If
                   End If
                   KeyAscii = 0
                   naofaz = "S"
                   nIDLinha = ItensServ.Recordset!IDUNICO
                   ConsultaItensServicos.BuscaItensServ = ItensServ.Recordset!NOMEITEM
                   ConsultaItensServicos.Show 1
                   KeyAscii = 0
                   DataGrid1.SetFocus
                   With ItensServ.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           .Find "idunico=" & nIDLinha
                           If Not IsNull(!CODITEM) Then
                              SendKeys "{home}" + "{down}"
                           Else
                               SendKeys "{home}" + "{DOWN}" + "{UP}"
                           End If
                        End If
                   End With
    
                   
                   
        
        ElseIf DataGrid1.Col = 1 Then
                      SendKeys "{home}" + "{down}" + "{right}"
        End If

     End If
Exit Sub
dkfdfk:
MsgBox Err.Description
Resume Next
End Sub
Function VerSeDaParaIrAdiante(nIndex As Integer) As Boolean

On Error GoTo skdjskdjs

If nIndex = 0 Then
   If Not ValidaPasso1_2(ItensServ.Recordset) Then
      MsgBox "É necessário informa pelo menos 1(um) ITEM EM SERVIÇO.", vbInformation, "(2) Passo da Ordem de Serviço"
      Exit Function
   End If
ElseIf nIndex = 1 Then
   If Not ValidaPasso1_2(ServRealizados.Recordset) Then
      MsgBox "É necessário informa pelo menos 1(um) SERVIÇO.", vbInformation, "(2) Passo da Ordem de Serviço"
      Exit Function
   End If

End If



VerSeDaParaIrAdiante = True
Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function
Function ValidaPasso1_2(adoValidacao As ADODB.Recordset) As Boolean
On Error GoTo kdjdkdjs

With adoValidacao
      If .RecordCount > 0 Then
         .MoveFirst
         
         While Not .EOF
                   If Not IsNull(!CODITEM) Then
                      ValidaPasso1_2 = True
                   Else
                      .Delete
                   End If
                   .MoveNext
         Wend
         If Not ValidaPasso1_2 Then Exit Function
      Else
          Exit Function
      End If
End With

ValidaPasso1_2 = True

Exit Function
kdjdkdjs:
MsgBox Err.Description
Resume Next
End Function
Private Sub DataGrid1_LostFocus()
        DataGrid1.BackColor = &H80000018
End Sub

Private Sub DataGrid1_OnAddNew()
On Error GoTo fgjkfgjk
   ItensServ.Recordset!Codigo = Val(txtFields(0))
   'ItensServ.Recordset!ENTREGUE = "EM ABERTO"
   
   Exit Sub
fgjkfgjk:
   MsgBox Err.Description
   Resume Next
End Sub

Private Sub DataGrid2_GotFocus()
On Error GoTo kjdjkdkj
If Len(Trim(idItem)) = 0 Then
    MsgBox "Não existe item selecionado", vbInformation
    DBGRID1.SetFocus
    Exit Sub
End If
If RespItensAcrescentados.Recordset.RecordCount = 0 Then
    RespItensAcrescentados.Refresh
End If
With RespItensAcrescentados.Recordset

     If .RecordCount = 0 Then
         
        .AddNew
        !Codigo = Val(idItem)
        !ENTREGUE = "EM ABERTO"
        .Update
        .MoveFirst
     End If
End With

Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkjdf

If KeyAscii = 13 Then
      
                           With RespItensAcrescentados.Recordset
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
                           If Not IsNull(RespItensAcrescentados.Recordset!nome) > 0 Then
                              If Len(Trim(RespItensAcrescentados.Recordset!nome)) > 0 Then
                                 cInfBusca = RespItensAcrescentados.Recordset!nome
                                 If cInfBusca Like "*#*" Then
                                    Responsaveis.RecordSource = "select * from responsaveis where codigo=" & Val(cInfBusca)
                                    Responsaveis.Refresh
                                    If Responsaveis.Recordset.RecordCount = 0 Then
                                       MsgBox "Responsavel não cadastrado", vbInformation
                                       Exit Sub
                                    Else
                                       
                                       
                                       With RespItensAcrescentados.Recordset
                                            !codresponsavel = Responsaveis.Recordset!Codigo
                                            !nome = Responsaveis.Recordset!nome
                                            .Update
                                            SendKeys "{down}"
                                       End With
                                       nRet = MsgBox("O item << " & Data1.Recordset!NOMEITEM & " >> foi incluido?", vbYesNo, "Atendimento")
                                       RespItensAcrescentados.Recordset!Situacao = IIf(nRet = 6, "OK", "PENDENTE")
                                       RespItensAcrescentados.Recordset.Update
                                    End If
                                    
                                 Else
                                   MsgBox "Informe o codigo do Responsavel", vbInformation
                                   Exit Sub
                                 End If
                              Else
                                  Exit Sub
                              End If
                           Else
                               Exit Sub
                           End If


End If

Exit Sub
dkjdfkjdf:
MsgBox Err.Description
Resume Next


End Sub

Private Sub DataGrid2_OnAddNew()
On Error GoTo dkjdfkj
RespItensAcrescentados.Recordset!Codigo = Val(idItem)
Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next

End Sub


Private Sub DataGrid3_GotFocus()
On Error GoTo kjdjkdkj
If ServRealizados.Recordset.RecordCount = 0 Then
    ServRealizados.Refresh
End If
With ServRealizados.Recordset

     If .RecordCount = 0 Then
         
        .AddNew
        !Codigo = Val(txtFields(0))
        .Update
        .MoveFirst
     End If
End With
DataGrid3.BackColor = &HFFFFFF
Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo dkfdfk
            
              
               If ServRealizados.Recordset.AbsolutePosition > 0 And _
                  UCase(DataGrid3.Columns(DataGrid3.Col).DataField) = "QT" And _
                  (Chr(KeyAscii) = "." Or Chr(KeyAscii) = ",") Then
                  KeyAscii = 0
                  Exit Sub
               End If
               If KeyAscii = 13 And DataGrid3.Col = 0 Then
               
                  With ServRealizados.Recordset
                      
                      If Len(Trim(!NOMEITEM)) = 0 Then
                         Exit Sub
                         
                      End If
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
                   
                   If ServRealizados.Recordset.AbsolutePosition <= 0 Then Exit Sub
                   If IsNull(ServRealizados.Recordset!NOMEITEM) = True Then
                     
                      If VerSeDaParaIrAdiante(1) Then
                         ServRealizados.Refresh
                         
                         sstab1.Tab = 2
                         DBGRID1.SetFocus
                         SendKeys "{right}" + "{left}"
                      Else
                         DataGrid3.SetFocus
                         If ServRealizados.Recordset.RecordCount > 0 Then ServRealizados.Recordset.MoveLast
                         DataGrid3_GotFocus
                      End If
                      Exit Sub
                   Else
                      If Len(Trim(ServRealizados.Recordset!NOMEITEM)) = 0 Then
                         ServRealizados.Recordset.Delete
                         ServRealizados.Refresh
                         DBGRID1.SetFocus
                         sstab1.Tab = 2
                         SendKeys "{right}" + "{left}"
                         Exit Sub
                      End If
                   End If

                  If ServRealizados.Recordset!NOMEITEM Like "*#*" Then
                     TabelaServicos.RecordSource = "select * from tabeladeservicos where codigo=" & Val(ServRealizados.Recordset!NOMEITEM)
                     TabelaServicos.Refresh
                     If TabelaServicos.Recordset.RecordCount = 0 Then
                        MsgBox "Codigo de serviço não cadastrado", vbInformation
                        Exit Sub
                     Else
                         With ServRealizados.Recordset
                               
                              !CODITEM = TabelaServicos.Recordset!Codigo
                              !NOMEITEM = TabelaServicos.Recordset!nome
                              !Preco = TabelaServicos.Recordset!Preco
                              !Precooriginal = TabelaServicos.Recordset!Preco
                              !CUSTO = IIf(IsNull(TabelaServicos.Recordset!CUSTO), 0, TabelaServicos.Recordset!CUSTO)
                              !qT = 1
                              !Total = TabelaServicos.Recordset!Preco
                              .Update
                         End With
                         SomaItens (2)
                         SomaTotaisFormas
                         SendKeys "{right}" + "{right}"
                     End If
                  Else
                    KeyAscii = 0
                    naofaz = "S"
                    ConsultaServicos.BuscaServ = ServRealizados.Recordset!NOMEITEM
                    ConsultaServicos.Show 1
                    KeyAscii = 0
                    DataGrid3.SetFocus
                    With ServRealizados.Recordset
                         If .RecordCount > 0 Then
                            nIDLinha = !IDUNICO
                            .MoveFirst
                            .Find "idunico=" & nIDLinha
                            If Not IsNull(!CODITEM) Then
                               SendKeys "{home}" + "{right}"
                            Else
                                SendKeys "{home}" + "{DOWN}" + "{UP}"
                            End If
                         End If
                    End With

                  End If
               End If
               If KeyAscii = 13 And (DataGrid3.Col = 1 Or DataGrid3.Col <= 4) Then
                  GravaDadosDoGridServicos
                  With ServRealizados.Recordset
                        If DataGrid3.Col = 3 Or DataGrid3.Col = 4 Then
                           Dim nNovoPreco As Currency
                           Dim nPrecoAtual As Currency
                           nPrecoAtual = IIf(IsNull(!Preco), 0, !Preco)
                        End If
                        
                        If DataGrid3.Col = 3 Then
                           
                           nNovoPreco = nPrecoAtual - (nPrecoAtual * Round(IIf(IsNull(!descp), 0, !descp) / 100, 2))
                           !descv = (nPrecoAtual * Round(IIf(IsNull(!descp), 0, !descp) / 100, 2))
                           GravaDadosDoGridServicos
                        ElseIf DataGrid3.Col = 4 Then
                               Dim nPerc As Currency
                               nPerc = Round((100 * IIf(IsNull(!descv), 1, IIf(!descv = 0, 0, !descv))) / nPrecoAtual, 2)
                               !descp = nPerc
                                
                        End If
                       !Total = !qT * !Preco - IIf(Not IsNull(!descv), !descv, 0)
                       .Update
                  End With
                  
                  SomaItens (2)
                  SomaTotaisFormas
                  
               End If
               If KeyAscii = 13 And DataGrid3.Col <= 3 Then
                  SendKeys "{right}"
               ElseIf KeyAscii = 13 And DataGrid3.Col > 2 Then
                  SendKeys "{down}" + "{home}"
               

               End If
               

Exit Sub
dkfdfk:
MsgBox Err.Description
Resume Next
End Sub
Sub GravaDadosDoGridServicos()
On Error GoTo skdjskj

With ServRealizados.Recordset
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
Exit Sub

skdjskj:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub DataGrid3_LostFocus()
DataGrid3.BackColor = &H80000018
End Sub

Private Sub DataGrid3_OnAddNew()
On Error GoTo xkdfjkdf
   ServRealizados.Recordset!Codigo = Val(txtFields(0))
   Exit Sub
xkdfjkdf:
   MsgBox Err.Description
   Resume Next
   
End Sub

Private Sub DataGrid3_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjsdjsk

If ServRealizados.Recordset.AbsolutePosition > 0 Then
   If Not IsNull(ServRealizados.Recordset!IDUNICO) Then
      If Len(Trim(ServRealizados.Recordset!IDUNICO)) > 0 Then
         RespServItens.RecordSource = "select * from ResponsaveisServico where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & ServRealizados.Recordset!IDUNICO
      Else
         RespServItens.RecordSource = "select * from ResponsaveisServico where 1>2"
      End If
      RespServItens.Refresh
   End If
End If
 



Exit Sub
sdkjsdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo1_GotFocus()
            If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(txtFields(3))) = 0 Then
                  MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                  txtFields(3).SetFocus
               End If
            End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)

   
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
          On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If Data4.Recordset.AbsolutePosition > 0 Then
                     DBGRID1.Refresh
                     DataGrid1.SetFocus
                     sstab1.Tab = 0
                     dbcombo1 = Data4.Recordset!nome
                     
                     txtFields(2) = Data4.Recordset!Codigo
                     If Day(Date) = Day(Data4.Recordset!NASC) And Month(Date) = Month(Data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     VerDuplicatas
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                  End If
               Else
                  If Len(Trim(dbcombo1)) = 0 Then
                     dbcombo1 = "** Consumidor **"
                     txtFields(2) = 0
                     
                     DataGrid1.SetFocus
                     dbgrid4.Visible = False
                     SendKeys "{right}" + "{left}"
                      
                     
                  Else
                    If DataGrid1.Enabled = True Then
                     DataGrid1.SetFocus
                     DataGrid1.Col = 0
                    End If
                     sstab1.Tab = 0
                     
                     SendKeys "{right}" + "{left}"
                  End If
               End If
                
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            Resume Next
            
End Sub



Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
If Len(Trim(dbcombo1)) = 1 Then
   Data4.Refresh
End If
            If KeyCode > 40 Then
               
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               'With data4.Recordset
                  
                   Data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' ORDER BY NOME"
                   Data4.Refresh
                   
                   '.Find ("nome LIKE '" & dbcombo1 & "*'")
                   'If .EOF Then
                   '   MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   'End If
               'End With
              
               
               
            End If
            If KeyCode = vbKeyDown Then
               dbgrid4.SetFocus
            
            End If
            Exit Sub
            
errodbcombo1keyup:
            MsgBox Err.Description
            Resume Next

End Sub



Private Sub DBCombo1_LostFocus()
    
   'If Len(DBCombo1) > 0 Then
   '            Data4.Recordset.FindFirst ("nome='" & DBCombo1 & "'")
   ''            If Data4.Recordset.NoMatch Then
   '               MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
   '            Else
   '               txtFields(2) = Data4.Recordset!codigo
   '            End If
   '         End If
   SendKeys "{left}"
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(3).SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            
            If Len(dbcombo2) > 0 Then
               Data2.Recordset.FindFirst ("nome='" & dbcombo2 & "'")
               If Data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(1) = Data2.Recordset!sigla
               End If
            End If
           
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If Data1.Recordset.RecordCount > 0 Then
                   Data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  DBGRID1.SetFocus
               Else
                  MaskEdBox1.SetFocus
               End If
            End If
End Sub


Private Sub DBCombo3_LostFocus()
            
            If Len(dbcombo3) > 0 Then
               Data3.Recordset.MoveFirst
               Data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If Data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(3) = Data3.Recordset!Codigo
               End If
            End If
           
End Sub

 

Private Sub dbgrid1_BeforeUpdate(Cancel As Integer)
On Error GoTo skdjskjdk

'If Not IsNull(Form1.lojaAtual.Recordset!PermitirVendaAbaixoCusto) Then
'    If Not Form1.lojaAtual.Recordset!PermitirVendaAbaixoCusto Then
'        With DATA1.Recordset
'
'             If .RecordCount > 0 And .AbsolutePosition > 0 Then
'                If Not IsNull(!CUSTO) And Not IsNull(!Preco) Then
'                    If !Preco < !CUSTO Then
'                        !Preco = !Precooriginal
'                        MsgBox UCase("Não é permitido preço de venda inferior ao preço de custo"), vbInformation
'                    End If
'                End If
'             End If
'n         End With
'    End If
'End If
Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Click()
If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
    If Len(Trim(txtFields(3))) = 0 Then
       MsgBox "É necessário informa o atendente", vbCritical, "orçamento"
       txtFields(3).SetFocus
    End If
End If
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)

If DataError = 16389 Then
   Response = 0
End If


End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
With Data1.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !Codigo = Val(txtFields(0))
        .Update
        .MoveFirst
     End If
End With
DBGRID1.BackColor = &H80000005
Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub
Public Sub SomaItens(nTipo As Integer)
On Error GoTo dkjfdjf
If nTipo = 1 Then
   tabela.RecordSource = "select sum(total) as totalItensacrescentados from itensacrescentados where codigo=" & Val(txtFields(0))
   tabela.Refresh
   ValorTotalItens = IIf(IsNull(tabela.Recordset!totalItensacrescentados), 0, tabela.Recordset!totalItensacrescentados)
ElseIf nTipo = 2 Then
       tabela2.RecordSource = "select sum(total) as totalserv from servicosrealizados where codigo=" & Val(txtFields(0))
       tabela2.Refresh
       totalservicos = IIf(IsNull(tabela2.Recordset!totalserv), 0, tabela2.Recordset!totalserv)
End If
If Trim(DescNota) = "" Then
   DescNota = 0
Else
    DescNota = CCur(DescNota)
End If

totalbruto = CCur(IIf(Len(Trim(totalservicos)) = 0, 0, totalservicos)) + CCur(IIf(Len(Trim(ValorTotalItens)) = 0, 0, ValorTotalItens))

totalmov = CCur(IIf(Len(Trim(totalservicos)) = 0, 0, totalservicos)) + CCur(IIf(Len(Trim(ValorTotalItens)) = 0, 0, ValorTotalItens)) - DescNota
SomaTotaisFormas

 Exit Sub
dkjfdjf:
 MsgBox Err.Description
 Resume Next
 
End Sub
 

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo
             
            If Data1.Recordset.AbsolutePosition > 0 And Not IsNull(Data1.Recordset!codmov) Then
               If Data1.Recordset!codmov = "Fracionado" And _
                 (Chr(KeyAscii) = "." Or Chr(KeyAscii) = ",") And _
                 UCase(DBGRID1.Columns(DBGRID1.Col).DataField) = "QUANTIDADE" Then
                 KeyAscii = 0
                 Exit Sub
                End If
            End If
             
            If Not IsNull(Data1.Recordset!Situacao) Then
               If Data1.Recordset!Situacao = "Estoque OK" Then
                  KeyAscii = 0
               End If
            End If
             
            If (DBGRID1.Col = 2 Or DBGRID1.Col = 3) And KeyAscii = 13 Then
            
               nPrecoOriginal = Data1.Recordset!Preco
               nPrecoAtual = Data1.Recordset!Preco
               With Data1.Recordset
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

                If Data1.Recordset.AbsolutePosition > 0 Then
                   Data1.Recordset.Update
                   Data1.Recordset!Total = (Data1.Recordset!quantidade * Data1.Recordset!Preco) - IIf(IsNull(Data1.Recordset!descv), 0, Data1.Recordset!descv)
                   Data1.Recordset.Update
                End If
                
                SomaItens (1)
                SomaTotaisFormas
            End If
            If KeyAscii = 13 And (DBGRID1.Col = 3 Or DBGRID1.Col = 4) Then
               VerificaDesconto
               SomaItens (1)
            End If
            
            If KeyAscii = 13 And (DBGRID1.Col = 0) Then
               If Data1.Recordset.AbsolutePosition <= 0 Then Exit Sub
               With Data1.Recordset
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
               
               If Len(Trim(Data1.Recordset!descricao)) = 0 Or IsNull(Data1.Recordset!descricao) And VerificaAcesso("OS-Caixa") > 0 Then
                   Data1.Recordset.Delete
                   Data1.Refresh
                   KeyAscii = 0
                   sstab1.Tab = 3
                                       
                   Command8_Click 'Lista as formas de pagamento
                   codpg.SetFocus
                   
                   Exit Sub
                End If
               
                
               If IsNull(Data1.Recordset!descricao) Then
                   SendKeys "{home}" + "{left}"
                   Exit Sub
               End If
                
               If Len(Trim(Data1.Recordset!descricao)) = 0 Then
                  SendKeys "{home}"
                  Exit Sub
               End If
                 
               cCodBarra = Data1.Recordset!descricao
               KeyAscii = 0
               
               BuscaProduto Data1.Recordset!descricao, Form1.lojaAtual.Recordset!Codigo
                
            End If
Exit Sub

errocampo:
  MsgBox Err.Description
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
End If
Resume Next
 
End Sub
Function BuscaProduto(cStringBusca As String, nLojaAtual As Integer)

On Error GoTo kjfskdjk
naofaz = "S"
With ConsultaProdutos
If Trim(cStringBusca) Like "*#*" Then
    ncodproduto = 0
    .tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & cStringBusca & "' AND loja=" & nLojaAtual
    .tabeladegrades.Refresh
    If .tabeladegrades.Recordset.RecordCount > 0 Then
       ncodproduto = .tabeladegrades.Recordset!Codigo
    Else
       If .tabeladegrades.Recordset.RecordCount = 0 Then
         .tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & cStringBusca & "' AND loja=" & nLojaAtual
         .tabeladegrades.Refresh
           
          If .tabeladegrades.Recordset.RecordCount > 0 Then
             ncodproduto = .tabeladegrades.Recordset!Codigo
          Else
             If .tabeladegrades.Recordset.RecordCount = 0 Then
                .tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & cStringBusca & "' AND loja=" & nLojaAtual
                .tabeladegrades.Refresh
                
                If .tabeladegrades.Recordset.RecordCount > 0 Then
                   ncodproduto = .tabeladegrades.Recordset!Codigo
                Else
                   If .tabeladegrades.Recordset.RecordCount = 0 Then
                      If Len(Trim(cStringBusca)) < 10 Then
                         .data10.RecordSource = "select * from cadproduto where loja=" & nLojaAtual & " and codigo=" & Val(cStringBusca)
                         .data10.Refresh
                          
                         If .data10.Recordset.RecordCount = 0 Then
                             MsgBox "Produto não localizado no cadastro", vbInformation, "Cadastro de Produtos"
                             Exit Function
                         End If
                         .tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & .data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & nLojaAtual
                         .tabeladegrades.Refresh
                         .nTipoBusca = 1
                         .Text1 = ""
                         .nCodigoProduto = .data10.Recordset!Codigo
                         .nLojaProduto = nLojaAtual
                         naofaz = "S"
                         .Show 1
                         
                         AjustaPosicaoCursorNoGrid_Data1
                         
                         Exit Function
                      Else
                           MsgBox "Produto não localizado no cadastro", vbInformation, "Cadastro de Produtos"
                           Exit Function
                      End If
                   End If
                End If
             End If
          End If
       End If
   
    End If
    cnomecorp = .tabeladegrades.Recordset!COR
    ccodtamp = .tabeladegrades.Recordset!tamanho
    ncodChaveid = .tabeladegrades.Recordset!chaveunica
    nprecop = .tabeladegrades.Recordset!Venda
    nprecooriginalp = .tabeladegrades.Recordset!Venda
    crefp = .tabeladegrades.Recordset!codbarraint
    ntotalp = .tabeladegrades.Recordset!Venda
        
    Dim bFracionado As Boolean
    
    .data10.RecordSource = "select * from cadproduto where loja=" & nLojaAtual & " and chaveunica=" & ncodproduto
    .data10.Refresh
    .data10.Recordset.MoveFirst
    
    cicmsp = .data10.Recordset!CodAliquota
    If Not IsNull(.data10.Recordset!francionado) Then bFracionado = .data10.Recordset!francionado
    If Not IsNull(.data10.Recordset!unidade) Then
       nunidadep = .data10.Recordset!unidade
    End If
    
    With Data1.Recordset
         .Update
         !CODITEM = ncodChaveid
         !descricao = ConsultaProdutos.data10.Recordset!nome
         !Preco = nprecop
         !codmov = IIf(bFracionado, "FRACIONADO", "")
         !Precooriginal = nprecop
         !quantidade = 1
         !Total = ntotalp
         !CUSTO = IIf(IsNull(ConsultaProdutos.data10.Recordset!ULTIMOPRECO), 0, ConsultaProdutos.data10.Recordset!ULTIMOPRECO)
         !descp = 0
         !descv = 0
         !Situacao = "Estoque Pendente"
         .Update
         SomaItens (1)
         SomaTotaisFormas
         SendKeys "{right}"
    End With
Else
    .nTipoBusca = 2
    .cNomeProduto = cStringBusca
    .nLojaProduto = nLojaAtual
    .Show 1
    AjustaPosicaoCursorNoGrid_Data1
End If
 
DBGRID1.SetFocus

End With
Exit Function
kjfskdjk:
MsgBox Err.Description
Resume Next
End Function
Sub AjustaPosicaoCursorNoGrid_Data1()
On Error GoTo kdsjdks

    With Data1.Recordset
         If .RecordCount > 0 Then
            nIDLinha = !IDUNICO
            .MoveFirst
            .Find "idunico=" & nIDLinha
            If Not IsNull(!CODITEM) Then
               SendKeys "{home}" + "{right}"
            Else
                SendKeys "{home}" + "{DOWN}" + "{UP}"
            End If
         End If
    End With
    
Exit Sub
kdsjdks:
MsgBox Err.Description
Resume Next
End Sub
Private Sub DBGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
            
             If KeyCode = 13 Then
                With Data1.Recordset
                     If IsNull(Data1.Recordset!descricao) Then Exit Sub
                     If Data1.Recordset.AbsolutePosition <= 0 Then Exit Sub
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
                With Data1.Recordset
                     If DBGRID1.Col >= 1 Then
                        If .AbsolutePosition > 0 Then
                           If Not IsNull(!quantidade) And Not IsNull(!Preco) Then
                              !Total = (!quantidade * !Preco)
                              .Update
                           End If
                           SomaTotaisFormas
                           SomaItens (1)
                        End If
                     End If
                End With
                
                If DBGRID1.Col = 4 Then
                   SendKeys "{home}" + "{down}"
                   
                Else
                   SendKeys "{right}"
                End If
                
             End If
             totalitens = totalItensacrescentados
 
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
Else
   MsgBox Err.Number & " - " & Err.Description
End If
Resume Next

End Sub

 
Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo djskdjsk
 
           
           If Not IsNull(Data1.Recordset!Situacao) Then
              If Data1.Recordset!Situacao = "Estoque OK" Then
                If KeyCode = vbKeyDelete Then
                     nIDRegistroAtual = Data1.Recordset!IDUNICO
                     Data1.Recordset.CancelUpdate
                     Data1.Refresh
                     KeyCode = 0
                     With Data1.Recordset
                         .Find ("idunico=" & nIDRegistroAtual)
                     End With
                     SendKeys "{right}" + "{left}"
                End If
               End If
           End If
Exit Sub
djskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_LostFocus()
DBGRID1.BackColor = &H80000018
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo SDJSHDJSH
        
        Data1.Recordset!Codigo = txtFields(0)
        
Exit Sub
SDJSHDJSH:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo KJDKJFDK


If Data1.Recordset.AbsolutePosition > 0 Then
   If Not IsNull(Data1.Recordset!IDUNICO) Then
      If Len(Trim(Data1.Recordset!IDUNICO)) > 0 Then
         RespProdutosAcrescentados.RecordSource = "select * from ResponsaveisProduto where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & Data1.Recordset!IDUNICO
      Else
         RespProdutosAcrescentados.RecordSource = "select * from ResponsaveisProduto where 1>2"
      End If
      RespProdutosAcrescentados.Refresh
   End If
End If
 
Exit Sub

KJDKJFDK:
MsgBox Err.Description
Resume Next


End Sub

Private Sub DBGrid2_GotFocus()
 If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
End Sub


 

 
Private Sub DBGrid2_OnAddNew()
 data7.Recordset!Codigo = txtFields(0)
End Sub

 
Private Sub DBGrid3_dblClick()
            If data5.Recordset.AbsolutePosition > 0 Then
               
               If data5.Recordset!Destino = "Cheques Recebidos" Then
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
            
End Sub

  
Private Sub DBGrid3_GotFocus()
Me.KeyPreview = True
End Sub

Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
            On Error GoTo msgErroGrades
            
            With data5.Recordset
                If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    If !Situacao = "Caixa OK" Then
                       KeyAscii = 0
                    End If
                End If
            End With
            
            If KeyAscii = 13 Then
               If dbgrid3.Col < 3 Then
                  SendKeys "{right}"
               Else
                  SendKeys "{home}" + "{down}"
               End If
            End If
              If KeyAscii = 13 And dbgrid3.Col = 3 Then
                     
                    ntotalavista = 0
                    data5.Recordset.Update
                    data5.Recordset.Requery
                    If data5.Recordset.RecordCount > 0 Then
                       data5.Recordset.MoveLast
                    End If
                 
                    
                    If data5.Recordset.AbsolutePosition + 1 > 0 Then
                       nDias = data5.Recordset!dias
                    Else
                       nDias = 0
                    End If
                    If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
                       Exit Sub
                    End If
                    data7.Recordset.MoveFirst
                    data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                    If data7.Recordset.EOF Then
                    If data7.Recordset.RecordCount > 0 Then
                        data7.Recordset.MoveLast
                        nParc = data7.Recordset!parcela + 1
               
                    Else
                        nParc = 1
                    End If
                    Else
                       nParc = data7.Recordset!parcela
                    End If
                    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                    tabparcelas.Refresh
                    
                    While Not tabparcelas.Recordset.EOF
                   
                      With data7.Recordset
                           .MoveFirst
                            data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                             cTipoDoc = !tipodoc
                             cDestino = !Destino
                             If .EOF Then
                               .AddNew
                               
                             Else
                                .Delete
                                .AddNew
                             
                             End If
                             nValorParcelado = data5.Recordset!valor
                             
                             nDias = Val(tabparcelas.Recordset!dias)
                             If nDias = 0 Then
                                nDias = data5.Recordset!dias
                             End If
                             nPerc = tabparcelas.Recordset!percentual
                             
                             !Codigo = txtFields(0)
                             !parcela = nParc
                             
                             !Data = DateAdd("d", Val(nDias), Date)
                             
                             !valor = nValorParcelado * Val(nPerc) / 100
                             !tipodoc = cTipoDoc
                             !Destino = cDestino
                             
                             '!valor = Data5.Recordset!valor
                             !controle = data5.Recordset!controle
                             nParc = nParc + 1
                             data7.Recordset.Update
                        End With
                        tabparcelas.Recordset.MoveNext
                     Wend
                  End If
             
            If KeyAscii = 13 And dbgrid3.Col = 0 Then
               
               With ConsPagamentos.datPrimaryrs.Recordset
                    
                    data5.Recordset.Update
                   
                   
                    
                    
                    If Not IsNull(data5.Recordset!controle) Then
                      
                    End If
                    ntotalavista = 0
                    
                    If data5.Recordset.RecordCount > 0 Then
                       
                       
                       data5.Recordset.MoveFirst
                    While Not data5.Recordset.EOF
                            
                             ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
                          
                          data5.Recordset.MoveNext
                    Wend
                      .MoveLast
               
                    
                    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                       data5.Recordset.MoveLast
                     End If
                     
                     .MoveFirst
                    .Find ("codigo='" & data5.Recordset!codforma & "'")
                
                    If .EOF Then
                       MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                       
                       data5.Recordset!forma = " "
                       data5.Recordset!dias = 0
                       data5.Recordset.Update
                    Else
                       data11.Recordset.Find ("codigo='" & data5.Recordset!codforma & "'")
                       grdDataGrid.Visible = True
                       SendKeys "{enter}"
                       grdDataGrid.Visible = False
                       Exit Sub
                       
                       data5.Recordset!GRUPOFORMA = !descricao
                       data5.Recordset!forma = !GRUPOFORMA
                       data5.Recordset!dias = 0
                       data5.Recordset!valor = totalmov - ntotalavista
                       data5.Recordset!datafat = Date
                       cControle = Mid(Time, 7, 2)
                       data5.Recordset!controle = cControle
                       data5.Recordset.Update
                       ConsPagamentos.tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                       ConsPagamentos.tabparcelas.Refresh
                       nValorParcelado = totalmov - ntotalavista
                       If data7.Recordset.RecordCount > 0 Then
                          data7.Recordset.MoveLast
                          nParc = data7.Recordset!parcela + 1
                       Else
                          nParc = 1
                       End If

                       cFoiCheque = IIf(IsNull(ConsPagamentos.datPrimaryrs.Recordset!utilizacheque) = True, "N", ConsPagamentos.datPrimaryrs.Recordset!utilizacheque)
                       With ConsPagamentos.tabparcelas.Recordset
                            If .RecordCount > 0 Then
                               ConsPagamentos.tabparcelas.Recordset.MoveFirst
                               While Not .EOF
                                   'f SemTemPrazoDefinido() = True Then
                                       nDias = Val(!dias)
                                   
                                       nPerc = !percentual
                                       cTipo = "" ' Duplicata normal
                                       If IsNull(ConsPagamentos.datPrimaryrs.Recordset!contaclient) = False Then
                                          If ConsPagamentos.datPrimaryrs.Recordset!contaclient = "S" Then
                                              cTipo = "CC"
                                          End If
                                       End If
                                       If IsNull(ConsPagamentos.datPrimaryrs.Recordset!utilizacheque) = False Then
                                          If ConsPagamentos.datPrimaryrs.Recordset!utilizacheque = "S" Then
                                              cTipo = "CH"
                                          End If
                                       End If
                                        
                                     
                                        
                                        With data7.Recordset
                                            .AddNew
                                            
                                            
                                            !Codigo = txtFields(0)
                                            !parcela = nParc
                                            !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                                            !valor = nValorParcelado * Val(nPerc) / 100
                                            !controle = data5.Recordset!controle
                                            !TIPO = cTipo
                                            data7.Recordset.Update
                                        End With
                                     
                                     If cTipo = "CH" Then
                                           cFoiCheque = "S"
                                           ChequesOrc.datPrimaryrs.Recordset.AddNew
                                           
                                           ChequesOrc.datPrimaryrs.Recordset!orc = txtFields(0)
                                           ChequesOrc.datPrimaryrs.Recordset!parcela = nParc
                                           ChequesOrc.datPrimaryrs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                                           ChequesOrc.datPrimaryrs.Recordset!emissao = Date
                                           ChequesOrc.datPrimaryrs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                                           ChequesOrc.datPrimaryrs.Recordset.Update
                                        
                                         
                                     End If
                                     'End If
                                     .MoveNext
                                     nParc = nParc + 1
                               Wend
                               If cFoiCheque = "S" Then
                                  ChequesOrc.Show 1
                               End If
                            End If
                       End With
                       
                       End If
                    End If
               End With
            End If
            If KeyAscii = 13 Then
               SomaTotaisFormas
            End If
              
              
            Exit Sub
msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   'Data5.Recordset.MoveLast
   'Data5.UpdateRecord

End If

End Sub

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ekrkjrjk
With data5.Recordset
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
        If !Situacao = "Caixa OK" Then
            data5.Refresh
        End If
    End If
End With


If KeyCode = 13 Then
    Dim nvlInv As Currency, nvlinfPendente As Currency
     
    If BLimpaBuffer Then
       BLimpaBuffer = False
       Exit Sub
    End If

    
    With data5.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            nvlinf = 0
            nvlinfPendente = 0
            While Not .EOF
                     If !Situacao = "Caixa OK" Then
                        nvlinf = nvlinf + IIf(IsNull(!valor), 0, !valor)
                     Else
                         nvlinfPendente = nvlinfPendente + IIf(IsNull(!valor), 0, !valor)
                     End If
                     .MoveNext
            Wend
            vlinformado = nvlinf
            vlPendente = nvlinfPendente
            vlAreceber = CCur(totalmov) - nvlinf
            If CCur(vlinformado) + CCur(vlPendente) > CCur(totalmov) Then
               MsgBox "O Sr(a) informou um valor MAIOR QUE O TOTAL DA NOTA" & vbCrLf & "Favor CORRIGI-LO para poder finalizar a operação!!!!", vbInformation, "Erro de Valores"
               VerificaFormasErradas
               vlAreceber = "0"
               vlinformado = "0"
               vlPendente = "0"
             
               
               dbgrid3.Col = 3
               
            End If
            nvlinf = 0
            nvlinfPendente = 0
            If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                          If !Situacao = "Caixa OK" Then
                             nvlinf = nvlinf + IIf(IsNull(!valor), 0, !valor)
                          Else
                             nvlinfPendente = nvlinfPendente + IIf(IsNull(!valor), 0, !valor)
                          End If
                          .MoveNext
                 Wend
            End If
            vlinformado = nvlinf
            vlPendente = nvlinfPendente
            vlAreceber = CCur(totalmov) - nvlinf
            
            If .RecordCount > 0 Then
               .MoveFirst
            End If
         Else
            vlAreceber = CCur(totalmov)
         End If
         
    End With
    SendKeys "{END}"
    

   
   
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub VerificaFormasErradas()
On Error GoTo dkfjdkjk

With data5.Recordset
     If .RecordCount > 0 Then
        
        .MoveFirst
        If !Situacao = "Caixa Ok" Then Exit Sub
        While .EOF = False
            With data7.Recordset
                 If data7.Recordset.AbsolutePosition > 0 Then
                    .MoveFirst
                    While Not .EOF
                             If !controle = data5.Recordset!controle Then
                                If data7.Recordset!Destino = "Cheques Recebidos" Then
                                   ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & Orcamento.txtFields(0) & "'"
                                   ChequesOrc.datPrimaryrs.Refresh
                                   If ChequesOrc.datPrimaryrs.Recordset.RecordCount > 0 Then
                                      ChequesOrc.datPrimaryrs.Recordset.MoveFirst
                                      While Not ChequesOrc.datPrimaryrs.Recordset.EOF
                                            ChequesOrc.datPrimaryrs.Recordset.Delete
                                            ChequesOrc.datPrimaryrs.Recordset.MoveNext
                                     Wend
                                  End If
                                End If
                               .Delete
                            End If
                           .MoveNext
                     Wend
                     If .RecordCount > 0 Then
                        .MoveFirst
                     End If
                 End If
            End With
            data5.Recordset.Delete
            data5.Recordset.MoveNext
        Wend
     End If
End With

Exit Sub
dkfjdkjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErroGrid4_Keyup
            If KeyCode = vbKeyF10 Then
               dbcombo1.SetFocus
               dbcombo1.SelLength = Len(dbcombo1)
               Exit Sub
            End If

            If KeyCode > 40 Then
               
               dbcombo1 = dbcombo1 & IIf(KeyCode = 190, ".", Chr(KeyCode))
               SendKeys "{end}"
               dbcombo1.SetFocus
               With Data4.Recordset
                   .Find ("nome LIKE '" & dbcombo1 & "*'")
                   If .EOF Then
                      MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   End If
               End With
            End If
            If KeyCode = 8 Then
               dbcombo1.SetFocus
               SendKeys "{backspace}"
            End If
            
            If KeyCode = 13 Then
               If Not IsNull(Data4.Recordset!nome) Then
                  If Data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(Data4.Recordset!motivo)

                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                     datPrimaryrs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                    If Not IsNull(Data4.Recordset!NASC) Then
                     If Day(Date) = Day(Data4.Recordset!NASC) And Month(Date) = Month(Data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     End If
                     dbcombo1 = Data4.Recordset!nome
                     txtFields(2) = Data4.Recordset!Codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     sstab1.Tab = 0
                     If DataGrid1.Enabled = True Then
                        DataGrid1.SetFocus
                        SendKeys "{HOME}"
                        SendKeys "{right}" + "{left}"
                     End If

                  End If
                  VerDuplicatas
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
            Exit Sub
            
ErroGrid4_Keyup:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub VerDuplicatas()
 On Error GoTo totjdkj
 
        DATA8.RecordSource = "select * from areceber where codcliente='" & txtFields(2) & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        DATA8.Refresh
        
        If DATA8.Recordset.RecordCount > 0 Then
        
           
           naofaz = "S"
           If MsgBox("Cliente com duplicatas em aberto, Deseja consulta-las", vbYesNo) = vbYes Then
              ConsultaDuplicatas.txtFields(2) = txtFields(2)
              ConsultaDuplicatas.Show 1
           End If
           
        End If
        
        Exit Sub
totjdkj:
        MsgBox Err.Description
Resume Next
End Sub

Private Sub DescNota_GotFocus()
  If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  DBGRID1.SetFocus
               Else
                 DescNota.SelLength = Len(DescNota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
End Sub

Private Sub DescNota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Orçamento" Then
                  If dbcombo1 = "** Consumidor **" Then
                      cmdUpdate.SetFocus
                  Else
                      dbgrid3.SetFocus
                  End If
               Else
                 cmdUpdate.SetFocus
                  
               End If
            End If
End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto
            If Data1.Recordset.RecordCount > 0 Then
            If Len(totalbruto) = 0 Then
               totalbruto = 0
            Else
               totalbruto = CCur(totalbruto)
            End If
            If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
               nPercDesconto = (100 * CCur(DescNota)) / totalbruto
            Else
               Exit Sub
            End If
            
            
            cPermiteDesconto = "S"
            'If nPercDesconto > 10 Then
            '   senhadesconto.Show 1
            'End If
            'If cPermiteDesconto = "N" Then
            '   DescNota = 0
            '   Exit Sub
            'End If
            If cPermiteDesconto = "S" Then
               totalmov = totalbruto - DescNota
               
               With data7.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               With data5.Recordset
                    
                    
                    
                    
                      If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               
            End If
            End If
            
            Exit Sub
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If
Resume Next

End Sub

Private Sub dtPrevisao_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 13 Then
   cmdPrevisaoEntrega_Click
End If

End Sub

Private Sub estorno_Click()


On Error GoTo eorirk
       nRet = InputBox("Digite o numero do Documento para Estornar", "Estorno de Documento")

        If Len(nRet) > 0 Then
           datPrimaryrs.RecordSource = "select * from dadosorc where codigoorcamento=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
           datPrimaryrs.Refresh
           
           If datPrimaryrs.Recordset.RecordCount > 0 Then
             If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo, "Estorno") = vbNo Then
                datPrimaryrs.RecordSource = "select * from dadosorc where codigo=null"
                datPrimaryrs.Refresh
                Exit Sub
             End If
             DadosMov.Refresh
             ItensMoviEstoque.Refresh
              With DadosMov.Recordset
                   .AddNew
                   !codmov = "11"
                   !nomemov = "Entrado por Estorno"
                   !tipomov = "E"
                   !Data = Date
                   '!valor = totalmov
                   !feito = "S"
                   !codigovenda = datPrimaryrs.Recordset!CodigoOrcamento
                   .Update
                   nCodigoMovEstoque = !Codigo
            End With
            With Data1.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                   While Not .EOF
                              nQuantMov = !quantidade
                              nCodprodMov = !CodProd
                              nCodprod = !CodProd
                              cDescricao = !descricao
                              nQuant = !quantidade
                              nPreco = !Preco
                              nTotal = !Total
                              cCodCor = !codcor
                              CCodTam = !codtam
                              cNomeCor = !nomecor
                              cUnidade = !unidade
                              tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                              tabeladegrades.Refresh
                              With tabeladegrades.Recordset
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      If IsNull(!estoqueinicial) = True Then
                                        !estoqueinicial = nQuantMov
                                      Else
                                         !estoqueinicial = !estoqueinicial + nQuantMov
                                     End If
                                      .Update
                                      With ItensMoviEstoque.Recordset
                                          .AddNew
                                          !Codigo = nCodigoMovEstoque
                                          !CodProd = nCodprod
                                          !descricao = cDescricao
                                          !codmov = "11"
                                          !nomemov = "Entrada por Estorno"
                                          !tipomov = "E"
                                          !Data = Date
                                          !quantidade = nQuant
                                          !Preco = nPreco
                                          !Total = nTotal
                                          '!codcor = cCodCor
                                          '!codtam = CCodTam
                                          '!nomecor = cNomeCor
                                          .Update
                                      End With
                                End If
                             End With
                            .MoveNext
                    Wend
                End If
           End With
           DATA8.RecordSource = "select titulo,LOJA from areceber where titulo='" & datPrimaryrs.Recordset!CodigoOrcamento & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
           DATA8.Refresh
           With DATA8.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           'Caixa
           
           
           
           data6.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & datPrimaryrs.Recordset!CodigoOrcamento & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
           data6.Refresh
           With data6.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           cheques.RecordSource = "select numero,LOJA from cheques where numero='" & datPrimaryrs.Recordset!CodigoOrcamento & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           cheques.Refresh
           With cheques.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
          
           DadosCartao.RecordSource = "select DOC,LOJA FROM VENDASCARTAO WHERE DOC='" & datPrimaryrs.Recordset!CodigoOrcamento & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           DadosCartao.Refresh
           With DadosCartao.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           datPrimaryrs.Recordset.Delete
      
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
  Else
    MsgBox "Informação digitada não foi encontrada", vbInformation
  End If
  datPrimaryrs.RecordSource = "select * from dadosorc where codigo=null"
  datPrimaryrs.Refresh

   
   Exit Sub
      
eorirk:
      MsgBox Err.Description
      Resume Next
      
End Sub

Private Sub Form_Activate()
On Error GoTo ErroBloqueio
Dim nCodigoAtendimento As Integer
If naofaz = "S" Then
   naofaz = ""
   Exit Sub
End If

If Form1.vTipoUsuario <> "vendedor" Then
    abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & Form1.CODCAIXA & " and loja=" & Form1.lojaAtual.Recordset!Codigo
    abrir.Refresh
    If abrir.Recordset.RecordCount = 0 Then
        MsgBox "O caixa não esta aberto", vbCritical
        Unload Me
        Exit Sub
    Else
        vCodigoControleCX = abrir.Recordset!controlecx
    End If
End If
shpStatus.BackColor = &HC0C0C0
shpStatus.BorderColor = &HC0C0C0
txtStatus = ""
'abrir.RecordSource = "select * from abrircaixa where data='" & Format(Date, "m/d/yy") & "' and confirmado='S' and loja=" & Form1.lojaAtual.Recordset!codigo
'abrir.Refresh
'If abrir.Recordset.RecordCount = 0 Then
'    MsgBox "Caixa do dia ainda não esta aberto", vbCritical
'    Unload Me
'    Exit Sub
'End If


If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
   tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
   TABELAATIVA = tabeladepreco.Recordset!chaveunica
   
End If
txtFields(3).SetFocus
BloqueaDesbloqueaTudo False
GoTo teste
datPrimaryrs.RecordSource = "select * from atendimento where codigo in (select max(codigo) from atendimento where loja=" & Form1.lojaAtual.Recordset!Codigo & ") and loja=" & Form1.lojaAtual.Recordset!Codigo
datPrimaryrs.Refresh

With datPrimaryrs.Recordset
'      .AddNew
'      !Situacao = "Aberto"
'      !DATAENTRADA = Date
'      !HORAENTRADA = Str(Time)
'      !loja = Form1.lojaAtual.Recordset!Codigo
'      !codcliente = 0
'      !NomeCliente = "** Consumidor **"
'      .Update
      nCodigoAtendimento = !Codigo
End With
txtStatus = "Aberto"
'datPrimaryRs.RecordSource = "select * from atendimento where codigo=" & nCodigoAtendimento
'datPrimaryRs.Refresh

ItensServ.RecordSource = "select * from ItensParaServico where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
ItensServ.Refresh

ServRealizados.RecordSource = "select * from ServicosRealizados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
ServRealizados.Refresh

Data1.RecordSource = "select * from ItensAcrescentados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
Data1.Refresh


data7.RecordSource = "select * from parcServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data7.Refresh

data5.RecordSource = "select * from pagtoServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data5.Refresh

With data5.Recordset
     If .RecordCount = 0 Then
        saldoapagar = 0
     Else
        nValorPago = 0
        While Not .EOF
                 nValorPago = nValorPago + !valor
                  .MoveNext
        Wend
        .MoveFirst
        saldoapagar = CCur(totalmov) - nValorPago
     End If
End With

If ServRealizados.Recordset.RecordCount > 0 And ServRealizados.Recordset.AbsolutePosition <= 0 Then
   RespServItens.RecordSource = "select * from ResponsaveisServico where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & ServRealizados.Recordset!IDUNICO
Else
   RespServItens.RecordSource = "select * from ResponsaveisServico where not codigo is null and codigo is null"
End If
RespServItens.Refresh

If Data1.Recordset.RecordCount > 0 And Data1.Recordset.AbsolutePosition <= 0 Then
   RespProdutosAcrescentados.RecordSource = "select * from ResponsaveisProduto where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & Data1.Recordset!IDUNICO
Else
   RespProdutosAcrescentados.RecordSource = "select * from ResponsaveisProduto where 1>2"
End If
RespProdutosAcrescentados.Refresh
        
With Data1.Recordset
       If .AbsolutePosition + 1 > 0 Then
           .MoveFirst
              totalmov = 0
           While Not .EOF
                    
                 totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                 .MoveNext
           Wend
           
           If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
              If Len(Trim(DescNota)) = 0 Then
                 DescNota = 0
              End If
      
              totalmov = totalmov - DescNota
           End If
       End If
End With
 
ValorTotalItens = 0
totalservicos = 0


SomaItens (1)
SomaItens (2)
  
teste:
 

nRet = VerificaAcesso("OS-Caixa")
nRet2 = VerificaAcesso("OS-Atendente")
Ativar_DesativarDigitacao False
If nRet > 0 And nRet2 > 0 Then
   Ativar_DesativarDigitacao True
   Exit Sub
End If


 
Exit Sub
If nRet2 = 1 Then
    Ativar_DesativarDigitacaoPorPerfil ("Atendente")
    Exit Sub
End If

If nRet = 1 Then
    Ativar_DesativarDigitacaoPorPerfil ("Caixa")
    Exit Sub
End If
  
Exit Sub

ErroBloqueio:
     
  MsgBox Err.Description
    
    
   Resume Next

End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio
Dim nCodigoAtendimento As Integer
BloqueaDesbloqueaTudo True
If datPrimaryrs.Recordset.RecordCount > 0 Then
   If Len(txtFields(3)) = 0 Then
     'MsgBox "Informe o VENDEDOR", vbCritical, "Orçamento"
     'Exit Sub
   End If
  'If Data5.Recordset.RecordCount = 0 And datPrimaryRs.Recordset.RecordCount > 0 Then
  '   MsgBox "É necessário FECHAR A FATURA antes de criar outra", vbCritical, "Vendas"
  '   Exit Sub
  'End If
End If
ValorTotalItens = 0
totalservicos = 0
saldoapagar = 0
vlPendente = 0
vlinformado = 0
vlAreceber = 0
dataConclusao.Enabled = False
DataEntrega.Enabled = False
HoraEntregaOS.Enabled = False
If Not bNaoInserirRegistroNovo Then
    With datPrimaryrs.Recordset
        .AddNew
        !Situacao = "Aberto"
        !DATAENTRADA = Date
        !HORAENTRADA = Str(Time)
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !codcliente = 0
        !NomeCliente = "** Consumidor **"
        .Update
        txtFields(3).SetFocus
         nCodigoAtendimento = !Codigo
    End With
    txtStatus = "Aberto"
    bNaoInserirRegistroNovo = False
Else
   bNaoInserirRegistroNovo = False
End If

datPrimaryrs.RecordSource = "select * from atendimento where codigo=" & IIf(Len(Trim(txtFields(0))) = 0, nCodigoAtendimento, txtFields(0))
datPrimaryrs.Refresh

ItensServ.RecordSource = "select * from ItensParaServico where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
ItensServ.Refresh
           
ServRealizados.RecordSource = "select * from ServicosRealizados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
ServRealizados.Refresh
           
Data1.RecordSource = "select * from ItensAcrescentados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
Data1.Refresh
           
           
data7.RecordSource = "select * from parcServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data7.Refresh

data5.RecordSource = "select * from pagtoServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data5.Refresh

RespServItens.RecordSource = "select * from ResponsaveisServico where 1>2"
RespServItens.Refresh

totalmov = 0
'Ativar_DesativarDigitacao False
'nRet = VerificaAcesso("OS-Caixa")
'If nRet = 0 Then
'    Ativar_DesativarDigitacaoPorPerfil ("Atendente")
'Else
'    Ativar_DesativarDigitacaoPorPerfil ("Caixa")
'End If
              
              
If txtStatus = "Aberto" Or txtStatus = "Em Execução" Then
    nRet = VerificaAcesso("OS-Caixa")
    nRet2 = VerificaAcesso("OS-Atendente")
    Ativar_DesativarDigitacao False
    If nRet > 0 And nRet2 > 0 Then
       Ativar_DesativarDigitacao True
       Exit Sub
    End If
    If nRet2 = 1 Then
        Ativar_DesativarDigitacaoPorPerfil ("Atendente")
        Exit Sub
    End If
    
    If nRet = 1 Then
        Ativar_DesativarDigitacaoPorPerfil ("Caixa")
        Exit Sub
    End If
Else
   Ativar_DesativarDigitacao False
   DataEntrega.Enabled = False
   dataConclusao.Enabled = False
   Ativar_DesativarDigitacaoPorPerfil ("Caixa")
End If
              

Exit Sub

ErroBloqueio:
    MsgBox Err.Description
 Resume Next
 End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr

'If txtStatus <> "Aberto" Then
'     MsgBox "Somente será permitido a exclusão de O.S.  em Aberto" & vbCrLf & vbCrLf & "Esta operação não foi realizada !!!", vbInformation
'    Exit Sub
'' End If

 
If (ServRealizados.Recordset.RecordCount <> 0 Or Data1.Recordset.RecordCount <> 0 Or data5.Recordset.RecordCount <> 0) Then
   MsgBox "Somente será permitido a exclusão de O.S.  em Aberto OU " & vbCrLf & "Em Execução SEM itens/serviços ou recebimentos lancados." & vbCrLf & vbCrLf & "Esta operação não foi realizada !!!", vbInformation
   Exit Sub
End If

With datPrimaryrs.Recordset
        
 If .RecordCount > 0 And .AbsolutePosition > 0 Then
    
 nRet = MsgBox("Deseja  excluir a ORDEM DE SERVIÇO ?", vbYesNo + vbInformation, "Exclusão de Ordem de Serviço")
 If nRet = 6 Then
    datPrimaryrs.Refresh
    .Delete
    txtStatus = ""
    datPrimaryrs.Refresh
    Form_Activate
 End If
  
 End If

  End With
 
  
  Exit Sub
DeleteErr:
  MsgBox Err.Description
  Resume Next
End Sub


Function AtualizaStatus_OS(cStatus As String, nCodigoVenda As Long, dDataConclusao As Date, dDataEntrega As Date, cHoraEntrega As String, _
                          cCodAtendente As String, cNomeAtendente As String, dHoraEntrada As Date, cHoraEntrada As String, _
                          cCodCliente As Integer, cNomeCliente As String, dDataPrevisao As Date, cHoraPrevisao As String, cObs As String, _
                          cPercDesc As String, cDesconto As String, bFechaOS As Boolean) As Boolean
On Error GoTo sdjsdsk

Dim cStringSQL As String
Dim cStringSQL2 As String
Dim cStringSQL3 As String
Dim cStringSQL4 As String
If bFechaOS Then
   cStatus = "Concluido"
   dDataConclusao = Date
Else
    If cStatus = "Aberto" Then
       cStatus = "Em Execução"
    ElseIf cStatus = "Em Execução" And (dDataConclusao) <> CDate("01/01/1900") Then
           cStatus = "Concluido"
    ElseIf cStatus = "Em Execução" And (dDataEntrega) <> CDate("01/01/1900") Then
           cStatus = "Entregue"
    ElseIf cStatus = "Concluido" And (dDataEntrega) <> CDate("01/01/1900") Then
          cStatus = "Entregue"
    End If
End If

If dDataConclusao <> CDate("01/01/1900") Then cStringSQL2 = ", conclusao='" & Format(dDataConclusao, "mm/dd/yy") & "'"

If dDataEntrega <> CDate("01/01/1900") Then cStringSQL3 = ", retirada='" & Format(dDataEntrega, "mm/dd/yy") & "', horaretirada='" & cHoraEntrega & "'"

cStringSQL4 = ", codatendente=" & cCodAtendente & ",nomeatendente='" & cNomeAtendente & "',dataentrada='" & Format(dHoraEntrada, "mm/dd/yy") & "',horaentrada='" & cHoraEntrada & "'," & _
              "previsaoentrega='" & Format(dDataPrevisao, "mm/dd/yy") & "',horaprevista='" & cHoraPrevisao & "'," & _
              "codcliente=" & cCodCliente & ",nomecliente='" & cNomeCliente & "', obs='" & cObs & "',desconto=" & IIf(Len(Trim(cDesconto)) = 0, "0", cDesconto) & ",percdesc=" & IIf(Len(Trim(cPercDesc)) = 0, "0", cPercDesc)


If cStatus = "Concluido" Then
   If Not Atualiza_Custo_Lucro_ServicoProduto(nCodigoVenda, IIf(Len(Trim(cPercDesc)) = 0, "0", cPercDesc)) Then Exit Function
End If
 
cStringSQL = "update Atendimento set situacao='" & cStatus & "' " & _
cStringSQL2 & _
cStringSQL3 & _
cStringSQL4 & _
" Where Codigo = " & nCodigoVenda
cnConexaoUniversal.Execute cStringSQL

AtualizaStatus_OS = True

Exit Function

sdjsdsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "AtualizaStatus_OS", vbInformation

End Function
Function Atualiza_Custo_Lucro_ServicoProduto(nCodigoOs As Long, nPercNota As Currency) As Boolean
On Error GoTo kdjskjk

Dim rstItensVendidos As ADODB.Recordset
Dim rstServicosRealizados As ADODB.Recordset
Dim nLiquido As Currency
Dim nCusto As Currency
Dim cStringSQL As String

cStringSQL = "select idunico,total,quantidade,custo from itensacrescentados where codigo=" & nCodigoOs
Set rstItensVendidos = cnConexaoUniversal.Execute(cStringSQL)

With rstItensVendidos
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
             
            If nPercDesconto = 0 Then
               nLiquido = !Total
            Else
               nLiquido = Round(!Total - (!Total * nPercDesconto) / 100, 2)
            End If
            
            nCusto = Round(IIf(IsNull(!CUSTO), 0, !CUSTO) * !quantidade, 2)
             
            If Not Atendimento_AtualizaLiquido_Custo_Itensorc(!IDUNICO, nLiquido, nCusto, nCodigoOs, 1) Then
                Exit Function
            End If
            .MoveNext
        Wend
    End If
End With

cStringSQL = "select idunico,total,qt,custo from ServicosRealizados where codigo=" & nCodigoOs

Set rstServicosRealizados = cnConexaoUniversal.Execute(cStringSQL)

With rstServicosRealizados
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
             
            If nPercDesconto = 0 Then
               nLiquido = !Total
            Else
               nLiquido = Round(!Total - (!Total * nPercDesconto) / 100, 2)
            End If
            
            nCusto = Round(IIf(IsNull(!CUSTO), 0, !CUSTO) * !qT, 2)
             
            If Not Atendimento_AtualizaLiquido_Custo_Itensorc(!IDUNICO, nLiquido, nCusto, nCodigoOs, 2) Then
                Exit Function
            End If
            .MoveNext
        Wend
    End If

End With

Atualiza_Custo_Lucro_ServicoProduto = True

Exit Function
kdjskjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atualiza_Custo_Lucro_ServicoProduto", vbInformation

End Function
Function AtualizaSituacaoRecebimento(nCodigoOs As Long, cControleCX As String, nCodigoCaixa As Integer, nObjetoCaixa As Integer) As Boolean
On Error GoTo kjgkjdk

Dim cStringSQL As String

cStringSQL = "update PagtoServico set situacao='Caixa OK' , " & _
             "controlecx='" & cControleCX & "',codcaixa=" & nCodigoCaixa & ",objetocaixa=" & nObjetoCaixa & _
             " where codigo=" & nCodigoOs & " and situacao='Caixa Pendente'"
             
cnConexaoUniversal.Execute cStringSQL
AtualizaSituacaoRecebimento = True

Exit Function
kjgkjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "AtualizaSituacaoRecebimento", vbInformation

End Function
Function FechaVenda(nCodigoVenda As Long, nLojas As Integer, rstData1 As ADODB.Recordset, cStatus As String, dDataConclusao As Date, dDataEntrega As Date, cHoraEntrega As String, _
                    rstRecebimentos As ADODB.Recordset, cControleCX As String, cCodigoCaixa As Integer, nObjetoCaixa As Integer, _
                    cCodAtendente As String, cNomeAtendente As String, dDatantrada As Date, cHoraEntrada As String, _
                    cCodCliente As Integer, cNomeCliente As String, dDataPrevisao As Date, cHoraPrevisao As String, _
                    cObs As String, cPercDesc As String, cDesconto As String, bFechaOS As Boolean, bOperadorCaixa As Boolean) As Boolean
                    
On Error GoTo UpdateErr:

 Dim bProcedimentoOK As Boolean
 
 If Not InicializaConexao(datPrimaryrs.ConnectionString) Then Exit Function
 
 
 With rstData1
      If .RecordCount > 0 Then
         bProcedimentoOK = AtualizaEstoqueOS(rstData1, nCodigoVenda, nLojas)
      End If
 End With
  
 bProcedimentoOK = AtualizaStatus_OS(cStatus, nCodigoVenda, dDataConclusao, dDataEntrega, cHoraEntrega, _
                                    cCodAtendente, cNomeAtendente, dDatantrada, cHoraEntrada, _
                                    cCodCliente, cNomeCliente, dDataPrevisao, cHoraPrevisao, cObs, cPercDesc, cDesconto, bFechaOS)
 
 rstRecebimentos.Filter = "Situacao='Caixa Pendente'"
 
 If bOperadorCaixa Then
    If bProcedimentoOK Then
       bProcedimentoOK = RecebePagamento_OS(cControleCX, Me)
    End If
    
    If bProcedimentoOK Then
       bProcedimentoOK = AtualizaSituacaoRecebimento(nCodigoVenda, cControleCX, cCodigoCaixa, nObjetoCaixa)
    End If
 End If
 
 If bProcedimentoOK Then
    bProcedimentoOK = CalculaComissaoServico(nCodigoVenda, 1)
 End If
 
 If bProcedimentoOK Then
    bProcedimentoOK = CalculaComissaoServico(nCodigoVenda, 2)
 End If
 
 rstRecebimentos.Filter = ""
 
 TerminaConexao Not bProcedimentoOK
  
  
 FechaVenda = bProcedimentoOK



  Exit Function
UpdateErr:
   
End Function
Function AtualizaEstoqueOS(rstData1 As ADODB.Recordset, nCodigoOs As Long, nLoja As Integer) As Boolean
On Error GoTo dkjskdjsk

Dim nCodigoMov As Long

nCodigoMov = Atendimento_CriaDetalheMovimentacao(2, nCodigoOs, nLoja)
If nCodigoMov = 0 Then Exit Function

With rstData1
     .MoveFirst
     While Not .EOF
                If !Situacao = "Estoque Pendente" Then
                    If Not Atendimento_BaixaEstoque(CDbl(!CODITEM), CCur(!quantidade), "S") Then Exit Function
                    
                    If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, CDbl(!CODITEM), "2", "Saida por Venda", "S", Date, !quantidade, nLoja) Then Exit Function
                    
                    If Not AtualizaItensOrc(!IDUNICO) Then Exit Function
                End If
                .MoveNext
     Wend

End With

AtualizaEstoqueOS = True

Exit Function
dkjskdjsk:
 

End Function
Function AtualizaItensOrc(nIdItensorc As Long) As Boolean
On Error GoTo skdjskdjs
Dim cStringSQL As String

cStringSQL = "update ItensAcrescentados set situacao='Estoque OK' where idunico=" & nIdItensorc

cnConexaoUniversal.Execute cStringSQL

AtualizaItensOrc = True

Exit Function
skdjskdjs:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "AtualizaItensOrc", vbInformation

End Function
Function CalculaComissaoServico(nCodigoOs As Long, nTipo As Integer, Optional bMantemDataComissao As Boolean) As Boolean
On Error GoTo askjdaskj

If Not ZeraComissaoRespSituacaoPendente(nCodigoOs, nTipo) Then Exit Function

Dim cStringSQL As String
Dim rstListaComissoesServico As New ADODB.Recordset
Dim rstListaRespServico As New ADODB.Recordset

cStringSQL = "select " & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & ".idunico,count(codresponsavel) TotalDeResp, max(" & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & ".Liquido) Liquido from " & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & " inner join " & IIf(nTipo = 1, "ResponsaveisServico ", "ResponsaveisProduto") & " " & _
             "on " & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & ".idunico=" & IIf(nTipo = 1, "ResponsaveisServico ", "ResponsaveisProduto") & ".codigoitemservico " & _
            " where " & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & ".codigo=" & nCodigoOs & " group by " & IIf(nTipo = 1, "servicosRealizados", "ItensAcrescentados") & ".idunico"


Set rstListaComissoesServico = cnConexaoUniversal.Execute(cStringSQL)

With rstListaComissoesServico
     If .RecordCount > 0 Then
        .MoveFirst
        Dim nCodigoIDUnicoServico As Long
        Dim nTotalRespPorServico As Integer
        Dim nPrecoServico  As Currency
        Dim nPrecoServicoPorResp As Currency
        Dim nPercComissao As Currency
        Dim nValorComissao As Currency
        While Not .EOF
                              
                  nCodigoIDUnicoServico = !IDUNICO
                  nTotalRespPorServico = IIf(IsNull(!totalderesp), 1, !totalderesp)
                  nPrecoServico = IIf(IsNull(!liquido), 0, !liquido)
                   
                  nPrecoServicoPorResp = Round(nPrecoServico / nTotalRespPorServico, 2)
                  Set rstListaRespServico = cnConexaoUniversal.Execute("select quantidade,codresponsavel,comissao,situacao from " & IIf(nTipo = 1, "wv_comissao_servico ", "wv_comissao_produtos ") & " where codigo=" & nCodigoOs & " and idunico=" & nCodigoIDUnicoServico)
                  
                  With rstListaRespServico
                       If .RecordCount > 0 Then
                          .MoveFirst
                          While Not .EOF
                                    If Trim(!Situacao) = "Concluido" Then
                                       If IsNull(!codresponsavel) Then Exit Function
                                       nPercComissao = IIf(IsNull(!comissao), 1, !comissao)
                                       nValorComissao = Round(nPrecoServicoPorResp * IIf(nPercComissao > 0, nPercComissao, 1) / 100, 2)
                                       If Not LancaComissaoResponsavel(nCodigoIDUnicoServico, !codresponsavel, nValorComissao, nTipo, bMantemDataComissao) Then Exit Function
                                    End If
                                    .MoveNext
                          Wend
                       End If
                  End With
                  
                  .MoveNext
        Wend
     End If
End With

CalculaComissaoServico = True

Exit Function
askjdaskj:
MsgBox Err.Description

End Function
Function ZeraComissaoRespSituacaoPendente(nCodigoOs As Long, nTipo As Integer) As Boolean
On Error GoTo sdkjskdj

Dim cStringSQL As String

cStringSQL = "update " & IIf(nTipo = 1, "responsaveisServico ", "responsaveisProduto") & " set valor=null,datacomissao=null where codigo=" & nCodigoOs & " and situacao='Pendente'"
cnConexaoUniversal.Execute cStringSQL

ZeraComissaoRespSituacaoPendente = True

Exit Function

sdkjskdj:
MsgBox Err.Description
 

End Function
Function LancaComissaoResponsavel(nIdUnicoServ As Long, nResp As Integer, nComissao As Currency, nTipo As Integer, bMantemDataComissao As Boolean) As Boolean
On Error GoTo dfkdjkj

Dim cStringSQL As String

cStringSQL = "update " & IIf(nTipo = 1, "responsaveisServico ", "responsaveisProduto") & " set valor =" & Replace(Str(nComissao), ",", ".") & IIf(Not bMantemDataComissao, ", datacomissao='" & Format(Date, "mm/dd/yy") & "'", "") & " where codigoitemservico=" & nIdUnicoServ & " and codresponsavel=" & nResp

cnConexaoUniversal.Execute cStringSQL

LancaComissaoResponsavel = True

Exit Function
dfkdjkj:
MsgBox Err.Description

End Function
Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:

If Len(Trim(txtFields(0))) = 0 Then
   Exit Sub
End If

If Len(txtFields(3)) = 0 Then

   MsgBox "Informe o Atendente", vbCritical, "Atendimento"
   Exit Sub
 End If
'If ServRealizados.Recordset.RecordCount = 0 Then
'   MsgBox UCase("Atendimento nao pode ser fechado sem servicos"), vbInformation, "Atendimento"
'   Exit Sub
'End If

If Not IsDate(dtPrevisao) Then
    MsgBox "O campo PREVISÃO DE ENTREGA é OBRIGATORIO", vbInformation
    sstab1.Tab = 4
    dtPrevisao.SetFocus
    Exit Sub
End If

With Data1.Recordset
    If .RecordCount > 0 Then
       .MoveFirst
       .Update
       .Requery
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                 If IsNull(!descricao) Then
                    .Delete
                 Else
                     If Len(Trim(!descricao)) = 0 Then
                        .Delete
                     End If
                 End If
                 
                 .MoveNext
           Wend
        End If
     End If
End With



If Not VerificaResponsaveisServicos_Produtos(txtFields(0), 1) Then Exit Sub

If Not VerificaResponsaveisServicos_Produtos(txtFields(0), 2) Then Exit Sub

Dim nValorRecebimento As Currency
Dim bFechaOS As Boolean
If VerificaAcesso("OS-EncerraQuitacao") = 1 Then
    data5.Refresh
    With data5.Recordset
          If .RecordCount > 0 Then
             .MoveFirst
             While Not .EOF
                        nValorRecebimento = nValorRecebimento + IIf(IsNull(!valor), 0, !valor)
                       .MoveNext
             Wend
             If nValorRecebimento = CCur(totalmov) Then bFechaOS = True
          End If
    End With
End If
 
If bFechaOS Then
   If Not VerificaResponsaveisServicos_Produtos_Pendentes(txtFields(0), 1) Then Exit Sub

   If Not VerificaResponsaveisServicos_Produtos_Pendentes(txtFields(0), 2) Then Exit Sub
End If
 
    
 
If Not FechaVenda(txtFields(0), Form1.lojaAtual.Recordset!Codigo, Data1.Recordset, txtStatus, _
                 IIf(IsNull(dataConclusao), "01/01/1900", dataConclusao), _
                 IIf(IsNull(DataEntrega), "01/01/1900", DataEntrega), HoraEntregaOS, data5.Recordset, _
                 vCodigoControleCX, Form1.CodOperadorCaixa, Form1.CODCAIXA, txtFields(3), dbcombo3, MaskEdBox1, _
                 MaskEdBox2, txtFields(2), dbcombo1, dtPrevisao, HoraEntrega, obs, Perdescnota, DescNota, bFechaOS, IIf(VerificaAcesso("OS-Caixa") = 1, True, False)) Then
   MsgBox cMensagemOSNAOConcluida, vbInformation
   Exit Sub
 
End If
With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("forma='1.1'")
        If Not .EOF Then
           troconota.vFormulario = "Orçamento"
           troconota.AcionaGavetaDinheiro
        End If
        .MoveFirst
        
     End If
End With
datPrimaryrs.Recordset.CancelUpdate
SomaTotaisFormas
nRet = MsgBox("Deseja Imprimir a ORDEM DE SERVIÇO ?", vbYesNo + vbInformation, "ORDEM DE SERVIÇO")

If nRet = 6 Then
  btImprimir_Click
End If

If IsNull(Form1.lojaAtual.Recordset!NaoLimpaGravar) Then
    bNaoInserirRegistroNovo = True
Else
    If Not Form1.lojaAtual.Recordset!NaoLimpaGravar Then
       bNaoInserirRegistroNovo = True
    Else
       bNaoInserirRegistroNovo = False
    End If
End If
cmdAdd_Click
txtStatus = datPrimaryrs.Recordset!Situacao
SomaItens (1)
SomaItens (2)
SomaTotaisFormas
  
 
  
  
  
  
  Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
Dim cStatus, T As String

If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
  cStatus = CTV3.FechaComunicacao(T)
End If

  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo + vbInformation) = vbYes Then
     Unload Me
  End If


End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ekrkjrjk


If naoletecla = 0 Then
    If KeyCode = vbKeyF2 Then
       cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyF6 Then
           Perdescnota.SetFocus
           Perdescnota.SelLength = Len(Perdescnota)
    ElseIf KeyCode = vbKeyF5 Then
           dbgrid3.SetFocus
    ElseIf KeyCode = vbKeyF7 Then
           Command8_Click
    ElseIf KeyCode = vbKeyF8 Then
           Command9_Click
    ElseIf KeyCode = vbKeyF9 Then
           Text2.SetFocus
    ElseIf KeyCode = vbKeyF12 Then
           Command4_Click
    ElseIf KeyCode = vbKeyF10 Then
           dbcombo1.SetFocus
           dbcombo1.SelLength = Len(dbcombo1)
    ElseIf KeyCode = 27 Then
           cmdClose_Click
    End If
Else
   naoletecla = 0
End If

Exit Sub
ekrkjrjk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Form_Load()
 GeraPrimeiro = 0
 
End Sub

 
Private Sub gradeItensServ_GotFocus()
Me.KeyPreview = False
End Sub


Private Sub gradeItensServ_LostFocus()
 

End Sub

Private Sub gradeServicos_KeyPress(KeyAscii As Integer)

End Sub

Private Sub grdDataGrid_GotFocus()
BLimpaBuffer = False
Me.KeyPreview = False
End Sub


Private Sub grdDataGrid_Keydown(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj

If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If


Exit Sub
ssj:
MsgBox Err.Description
Resume Next

End Sub
Sub SomaTotaisFormas()
On Error GoTo dkfjdkfjd
Dim saldoapagar As Currency, Somavlinformado As Currency, SomanvlPendente As Currency

   With data5.Recordset
        If .RecordCount = 0 Then
           saldoapagar = 0
           vlinformado = 0
           vlPendente = 0
           vlAreceber = totalmov
        Else
           nValorPago = 0
           vlinformado = 0
           vlPendente = 0
           .MoveFirst
           nvlinf = 0
           While Not .EOF
                    If !Situacao = "Caixa OK" Then
                       Somavlinformado = Somavlinformado + !valor
                    Else
                       SomanvlPendente = SomanvlPendente + !valor
                    End If
                    .MoveNext
           Wend
           vlinformado = Somavlinformado
           vlPendente = SomanvlPendente
           vlAreceber = CCur(totalmov) - Somavlinformado
        End If
         
   End With

Exit Sub
dkfjdkfjd:
MsgBox Err.Description
Resume Next

End Sub
Private Sub horaprevista_GotFocus()
            horaprevista.Mask = "99:99"
            horaprevista.SelStart = 0
            horaprevista.SelLength = Len(horaprevista)
End Sub

Private Sub horaprevista_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   If Len(Trim(vlinformado)) = 0 Then
        If MsgBox("DESEJA REALIZAR UM RECEBIMENTO ?", vbYesNo + vbInformation, "Atendimento") = vbYes Then
           Command8_Click
        Else
           cmdUpdate.SetFocus
        End If
   Else
      cmdUpdate.SetFocus
   End If
End If
End Sub

Private Sub horaprevista_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   PrevEntrega.SetFocus
End If
End Sub

Private Sub horaprevista_LostFocus()
     horaprevista.Mask = ""
End Sub

Private Sub Localizacao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DataGrid4.SetFocus
   SendKeys "{right}" + "{left}"
End If
If KeyAscii >= 32 Then
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End If
End Sub
 

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)

 
If KeyAscii = 13 Then
    data5.Refresh
    
     
    dPrimeiroVencimento = CDate("01/01/01")
    nParcelasAReceber = 0
    If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
       naofaz = "S"
       DetalheForma.vFormulario = "OS"
       DetalheForma.vTipoPagamento = data11.Recordset!Destino
       DetalheForma.Show 1
       If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
          Exit Sub
       End If
    End If
       
    ntotalavista = 0
    With data5.Recordset 'data5 -> pagtoorc
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                ntotalavista = ntotalavista + IIf(IsNull(!valor), 0, !valor)
                .MoveNext
            Wend
        End If
    End With
    With data5.Recordset 'Adciona no pagtoorc
        
        .AddNew
        !Codigo = txtFields(0)
        !codforma = data11.Recordset!Codigo 'data11 -> TiposdePagamentos
        !forma = data11.Recordset!GRUPOFORMA
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !GRUPOFORMA = data11.Recordset!descricao
        !TEF = data11.Recordset!TEF
        !idforma = data11.Recordset!chaveunica
        !valor = totalmov
        !datafat = Date
        !parcelas = nParcelasAReceber
        !Destino = data11.Recordset!Destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        !Situacao = "Caixa Pendente"
        !geradorparcelas = data11.Recordset!utilizacheque
         data5.Recordset.Update
         data5.Recordset.MoveLast
        
        nIdUnicoPgto = !IDUNICO
        cTipoDoc = data11.Recordset!tipodoc
        cDestino = data11.Recordset!Destino
        nCartao = data11.Recordset!Cartao
        cAvista = data11.Recordset!avista
    
    End With
    data5.Recordset.Update
    
    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
         data5.Recordset.MoveLast
    End If
    
    data5.Recordset!forma = data11.Recordset!GRUPOFORMA
    data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    data5.Recordset!dias = 0
    data5.Recordset!datafat = Date
    cControle = Mid(Time, 7, 2)
    data5.Recordset!controle = cControle
    data5.Recordset!valor = totalmov - ntotalavista
     data5.Recordset.Update
    
    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!idforma & "'"
    tabparcelas.Refresh
    
    nValorParcelado = CCur(totalmov) - ntotalavista
    
    If data7.Recordset.RecordCount > 0 Then
         data7.Recordset.MoveLast
        nParc = data7.Recordset!parcela + 1
    Else
        nParc = 1
    End If
    nPrimeiro = 0
            
    If data11.Recordset!utilizacheque = "N" Then
        
        nParcelasAtual = 1
        nValorParcela = Round(nValorParcelado / nParcelasAReceber, 2)
        nValorDiferenca = Round(nValorParcelado - (nValorParcela * nParcelasAReceber), 2)
        While nParcelasAtual <= nParcelasAReceber
            If nParcelasAtual = 1 Then
                dDataVencimento = dPrimeiroVencimento
            Else
                dDataVencimento = DateAdd("M", nParcelasAtual - 1, dPrimeiroVencimento)
            End If
            If cDestino = "Cheques Recebidos" Then
                Data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                Data4.Refresh
                cCpf = ""
                If Data4.Recordset.RecordCount > 0 Then
                   Data4.Recordset.MoveFirst
                   If Not IsNull(Data4.Recordset!CPF) Then
                      cCpf = Data4.Recordset!CPF
                   End If
                End If
                 
                If nParcelasAReceber = nParcelasAtual Then
                   If nValorDiferenca < 0 Then
                      nValorParcela = nValorParcela - Abs(nValorDiferenca)
                   Else
                      nValorParcela = nValorParcela + Abs(nValorDiferenca)
                   End If
                End If
                Incluir_cheque txtFields(0), nParc, emissao, dDataVencimento, nValorParcela, dbcombo1, dbcombo1, cCpf, cCpf, txtFields(2), cControle, ChequesOrc
                naofaz = "S"
            End If
            Incluir_Parcorc txtFields(0), nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista, AtendimentoServicos
            nParc = nParc + 1
            nParcelasAtual = nParcelasAtual + 1
        Wend
        If nValorDiferenca > 0 Then
            With data7.Recordset
                  If .RecordCount > 0 Then
                     .MoveFirst
                     nParcelaAtual = 0
                     While Not .EOF
                        If !controle = cControle Then
                           nParcelaAtual = nParcelaAtual + 1
                        End If
                        If nParcelaAtual = nParcelasAReceber Then
                           !valor = !valor + nValorDiferenca
                           .Update
                        End If
                        .MoveNext
                     Wend
                  End If
            End With
        End If
    Else
        With tabparcelas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                nDias = Val(!dias)
                nPerc = !percentual
                cTipo = "" ' Duplicata normal
                If cDestino = "Cheques Recebidos" Then
                    Data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                    Data4.Refresh
                    Data4.Recordset.MoveFirst
                    If Not IsNull(Data4.Recordset!CPF) Then
                        cCpf = Data4.Recordset!CPF
                    Else
                       cCpf = ""
                    End If
                    Incluir_cheque txtFields(0), nParc, emissao, DateAdd("d", Val(nDias), Date), nValorParcelado * Val(nPerc) / 100, dbcombo1, dbcombo1, cCpf, cCpf, txtFields(2), cControle, ChequesOrc
                    naofaz = "S"
                End If
                Incluir_Parcorc txtFields(0), nParc, DateAdd("d", Val(nDias), Date), nValorParcelado * Val(nPerc) / 100, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista, AtendimentoServicos
                nParc = nParc + 1
                .MoveNext
                Wend
            End If
        End With
    End If
    
    If cDestino = "Cheques Recebidos" Then
       naofaz = "S"
       ChequesOrc.vFormulario = "OS"
       ChequesOrc.Show 1
       naofaz = "S"
    End If
    
    SomaTotaisFormas
    data5.Recordset.MoveLast
    BLimpaBuffer = True
    FramaFormasDePagamentos.Visible = False
    Me.KeyPreview = True
    KeyAscii = 0
    dbgrid3.SetFocus
    SendKeys "{end}" + "{left}"
    
    
End If

End Sub

Private Sub grdDataGrid_KeyPress2(KeyAscii As Integer)

On Error GoTo KDKFDKJ

If KeyAscii = 13 Then
   data5.Refresh
   With data5.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           .Find ("codforma=" & data11.Recordset!Codigo)
           If Not .EOF Then
               MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
               Me.KeyPreview = True
               Exit Sub
           End If
        End If
    End With
    ntotalavista = 0
                  
    If data5.Recordset.RecordCount > 0 Then
       data5.Recordset.MoveFirst
        While Not data5.Recordset.EOF
              ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
              data5.Recordset.MoveNext
        Wend
    End If
    
    dPrimeiroVencimento = CDate("01/01/01")
    nParcelasAReceber = 0
    If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
       naofaz = "S"
       DetalheForma.vTipoPagamento = data11.Recordset!Destino
       DetalheForma.Show 1
       If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
          Exit Sub
       End If
    End If
    
    With data5.Recordset
         .AddNew
         !Codigo = txtFields(0)
         !codforma = data11.Recordset!Codigo
         !forma = data11.Recordset!GRUPOFORMA
         !GRUPOFORMA = data11.Recordset!descricao
         !valor = totalmov
         !datafat = Date
         !Destino = data11.Recordset!Destino
         !Cartao = data11.Recordset!Cartao
         !avista = data11.Recordset!avista
         !Situacao = "Caixa Pendente"
         
          data5.Recordset.Update
         nIdUnicoPgto = !IDUNICO
         cTipoDoc = data11.Recordset!tipodoc
         cDestino = data11.Recordset!Destino
         nCartao = data11.Recordset!Cartao
         cAvista = data11.Recordset!avista
    End With
            
             
    data5.Recordset.Update
    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
        data5.Recordset.MoveLast
    End If
                    
             
    data5.Recordset!forma = data11.Recordset!GRUPOFORMA
    data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    data5.Recordset!dias = 0
    data5.Recordset!datafat = Date
    cControle = Mid(Time, 7, 2)
    data5.Recordset!controle = cControle
    data5.Recordset!valor = totalmov - ntotalavista
    data5.Recordset.Update
    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
    tabparcelas.Refresh
    nValorParcelado = totalmov - ntotalavista
    If data7.Recordset.RecordCount > 0 Then
       data7.Recordset.MoveLast
       nParc = data7.Recordset!parcela + 1
    Else
       nParc = 1
    End If
    nPrimeiro = 0
    With tabparcelas.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                 While Not .EOF
                           nDias = Val(!dias)
                           nPerc = !percentual
                           cTipo = "" ' Duplicata normal
                           
                           If cDestino = "Cheques Recebidos" Then
                              Data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                              Data4.Refresh
                              Data4.Recordset.MoveFirst
                              If Not IsNull(Data4.Recordset!CPF) Then
                                 cCpf = Data4.Recordset!CPF
                              Else
                                 cCpf = ""
                              End If
                               
                              ChequesOrc.datPrimaryrs.Recordset.AddNew
                              ChequesOrc.datPrimaryrs.Recordset!orc = txtFields(0)
                              ChequesOrc.datPrimaryrs.Recordset!parcela = nParc
                              ChequesOrc.datPrimaryrs.Recordset!depositar = emissao
                              ChequesOrc.datPrimaryrs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                              ChequesOrc.datPrimaryrs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                              ChequesOrc.datPrimaryrs.Recordset!NomeCliente = dbcombo1
                              ChequesOrc.datPrimaryrs.Recordset!titular = dbcombo1
                              ChequesOrc.datPrimaryrs.Recordset!cpftitular = cCpf
                              ChequesOrc.datPrimaryrs.Recordset!CPFCLIENTE = cCpf
                              ChequesOrc.datPrimaryrs.Recordset!codcliente = txtFields(2)
                              ChequesOrc.datPrimaryrs.Recordset!controle = cControle
                              ChequesOrc.datPrimaryrs.Recordset.Update
                              naofaz = "S"
                                                                           
                           End If
                           
                           With data7.Recordset
                             
                                .AddNew
                                 !Codigo = txtFields(0)
                                 !parcela = nParc
                                 !Data = DateAdd("d", Val(nDias), Date)
                                 !valor = nValorParcelado * Val(nPerc) / 100
                                 !controle = cControle
                                 !TIPO = cTipo
                                 !tipodoc = cTipoDoc
                                 !Destino = cDestino
                                 !Cartao = nCartao
                                 !avista = cAvista
                                  data7.Recordset.Update
                           End With
         
                           nParc = nParc + 1
                          .MoveNext
      
                 Wend
                 If cDestino = "Cheques Recebidos" Then
                     ChequesOrc.Show 1
                  End If
         End If
    End With
           
    If KeyAscii = 13 Then
       With data5.Recordset
            SomaTotaisFormas
            .MoveFirst
            .Find ("idunico=" & nIdUnicoPgto)
       End With
    End If
    BLimpaBuffer = True
    FramaFormasDePagamentos.Visible = False
    Me.KeyPreview = True
    KeyAscii = 0
    dbgrid3.SetFocus
    SendKeys "{end}" + "{left}"
    
     
    
End If

Exit Sub
KDKFDKJ:
MsgBox Err.Description
Resume Next
End Sub


Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 27 Then codpg_KeyUp 27, 0

End Sub

Private Sub grdDataGrid_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub HoraEntrega_GotFocus()
HoraEntrega.Mask = "99:99"
End Sub

Private Sub HoraEntrega_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    obs.SetFocus
End If
End Sub

Private Sub HoraEntrega_LostFocus()
HoraEntrega.Mask = ""
End Sub

Private Sub HoraEntregaOS_GotFocus()
HoraEntregaOS.Mask = "99:99"
End Sub

Private Sub HoraEntregaOS_LostFocus()
HoraEntregaOS.Mask = ""
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
  
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_GotFocus()
            MaskEdBox2.Mask = "99:99"
            MaskEdBox2.SelStart = 0
            MaskEdBox2.SelLength = Len(MaskEdBox2)
            
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
            txtFields(2).SetFocus
        End If
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
           
            MonthView1.Visible = False
            MaskEdBox1 = DateClicked
End Sub

Private Sub MonthView1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               MonthView1.Visible = False
            End If
End Sub

Private Sub MonthView1_LostFocus()
            MonthView1.Visible = False
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(MaskEdBox3)
MaskEdBox3.Mask = "99/99/99"
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd


If KeyAscii = 13 Then
   If data7.Recordset.AbsolutePosition > 0 Then
      data7.Recordset.MoveNext
      MaskEdBox3.SelStart = 0
      MaskEdBox3.SelLength = Len(MaskEdBox3)
      If data7.Recordset.AbsolutePosition < 0 Then
         data7.Recordset.MoveFirst
      End If
   End If
End If

Exit Sub

sksjskd:
MsgBox Err.Description
Resume Next
End Sub


Private Sub MaskEdBox3_LostFocus()

MaskEdBox3.Mask = ""
End Sub

Private Sub MaskEdBox5_Change()

End Sub

Private Sub MaskEdBox6_Change()

End Sub

Private Sub MaskEdBox6_GotFocus()

End Sub

Private Sub MaskEdBox4_Change()

End Sub

Private Sub obs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdUpdate.SetFocus
End If
End Sub

Private Sub Pagamentos_Click()
    If tipodocumento <> "Cotação" Then
        naofaz = "S"
        PagarDoc.Show 1
        If DBGRID1.Enabled = True Then
          DBGRID1.SetFocus
        End If
    End If
    
End Sub

Private Sub Perdescnota_GotFocus()
On Error Resume Next

            If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                   
               Else
                 Perdescnota.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
            
End Sub

Private Sub Perdescnota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DescNota.SetFocus
               DescNota.SelLength = Len(DescNota)
            End If
            
            
End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
            If Val(Perdescnota) > 10 Then
                'Rotina de verificacao de permissao
            End If
            If Len(totalbruto) > 0 And Len(Perdescnota) Then
            DescNota = (CCur(totalbruto) * CCur(Perdescnota)) / 100
            'totalmov = totalmov - DescNota
            End If
            Exit Sub
            
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   Perdescnota = 0
   Perdescnota.SetFocus
   Perdescnota.SelLength = Len(Perdescnota)
Else
   MsgBox Err.Description
End If
Resume Next
End Sub

 

Private Sub PrevEntrega_GotFocus()

PrevEntrega.Mask = "99/99/99"
PrevEntrega.SelStart = 0
PrevEntrega.SelLength = Len(PrevEntrega)
End Sub

Private Sub PrevEntrega_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjdfk


If KeyAscii = 13 Then
   If Not IsDate(PrevEntrega) Then
      MsgBox "Informe uma previsão de entrega valida", vbInformation
      
   Else
      naofaz = "S"
      ServicosAbertos.Show 1
      horaprevista.SetFocus
   End If
  
End If



Exit Sub
dfkjdfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub PrevEntrega_LostFocus()
PrevEntrega.Mask = ""
 
End Sub

Private Sub reimprimir_Click()
On Error GoTo eorirk
       nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota/Carne")

        If Len(nRet) > 0 Then
           datPrimaryrs.RecordSource = "select * from dadosorc where codigoorcamento=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
           datPrimaryrs.Refresh
           
           If datPrimaryrs.Recordset.RecordCount > 0 Then
              If MsgBox("Deseja Imprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeOrcamentoModoTexto (1)
              End If
              If MsgBox("Deseja Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeCarne
              End If
              datPrimaryrs.RecordSource = "select * from dadosorc where codigo=null"
              datPrimaryrs.Refresh
              Exit Sub
            
           Else
              MsgBox "Informação digitada não foi encontrada", vbInformation
           End If
           MsgBox datPrimaryrs.RecordSource
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
        
        cmdAdd_Click
   
   Exit Sub
      
eorirk:
      MsgBox Err.Description
      Resume Next
      

End Sub

Private Sub SoundRec1_GotFocus()

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
If sstab1.Tab = 4 Then
  
   If dtPrevisao.Enabled = True Then
      dtPrevisao.SetFocus
      SendKeys "%{down}"
   End If
 
  
 
End If
End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
        End If
        DBGRID1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  Resume Next

End Sub



Private Sub Timer1_Timer()
  'Gradedeprodutos.Refresh
   
End Sub



 
Private Sub TDBGrid1_ComboSelect(ByVal ColIndex As Integer)
         
        
        If ColIndex = 0 Then
           TDBGrid1.Col = 1
           TDBGrid1_KeyPress (13)
        Else
           TDBGrid1.Col = 0
           SendKeys "{down}"
        End If
        
        
End Sub

Private Sub TDBGrid1_GotFocus()
On Error GoTo kjdjkdkj
If ServRealizados.Recordset.AbsolutePage <= 0 Then Exit Sub

If IsNull(ServRealizados.Recordset!IDUNICO) Then
   MsgBox "Não existem um serviço selecionado, que permita a inclusão de responsáveis", vbInformation
   Exit Sub
End If

If Len(Trim(ServRealizados.Recordset!IDUNICO)) = 0 Then
   MsgBox "Não existem um serviço selecionado, que permita a inclusão de responsáveis", vbInformation
   Exit Sub
End If

RespServItens.RecordSource = "select * from ResponsaveisServico where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & ServRealizados.Recordset!IDUNICO
RespServItens.Refresh
 
With RespServItens.Recordset

     If .RecordCount = 0 Then
        .AddNew
        !Codigo = Val(txtFields(0))
        !codigoitemservico = ServRealizados.Recordset!IDUNICO
        .Update
        .MoveFirst
     End If
End With

Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub TDBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo dkfdjfkd
If KeyAscii = 13 And TDBGrid1.Col = 1 Then
    
    With RespServItens.Recordset
         If .AbsolutePosition <= 0 Then Exit Sub
         If Len(Trim(!nome)) = 0 Then
            Exit Sub
         End If
         Dim nCodResp As Integer
         Dim nIDLinha As Long
         
         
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
     Dim cNomeResp As String
     If Len(Trim(RespServItens.Recordset!nome)) > 0 Then
        cNomeResp = Trim(RespServItens.Recordset!nome)
     Else
        Exit Sub
     End If
     If Not cNomeResp Like "*#*" Then
        With Responsaveis.Recordset
             .MoveFirst
             .Find ("nome like '" & cNomeResp & "*'")
             If .EOF Then .MoveFirst
        End With
        TDBDropDown1.DataSource = Responsaveis.Recordset
        SendKeys "%{down}"
        Exit Sub
     End If
     nIDLinha = RespServItens.Recordset!IDUNICO
     If VerificaResponsavelNaLista(txtFields(0), CInt(cNomeResp), 1, RespServItens.Recordset!IDUNICO, RespServItens.Recordset!codigoitemservico, datPrimaryrs.ConnectionString) Then
        RespServItens.Recordset.Delete
        RespServItens.Refresh
        MsgBox "Responsável ja foi incluido neste serviço!!!", vbInformation
        
        Exit Sub
     End If
     With Responsaveis.Recordset
          If .RecordCount > 0 Then .MoveFirst
          
          .Find ("codigo =" & cNomeResp)
          If .EOF Then
             MsgBox "Responsavel não localizado !!!", vbInformation, "Responsavel"
             Exit Sub
          Else
             RespServItens.Recordset!codresponsavel = !Codigo
             RespServItens.Recordset!Situacao = "Pendente"
             
             RespServItens.Recordset!nome = !nome
             RespServItens.Recordset.Update
          End If
           
          
     End With
End If


Exit Sub
dkfdjfkd:
MsgBox Err.Description
Resume Next

End Sub

Private Sub TDBGrid1_OnAddNew()
On Error GoTo dkjdfkj


If ServRealizados.Recordset.AbsolutePosition > 0 Then
   If RespServItens.Recordset.AbsolutePosition > 0 Then
      RespServItens.Recordset!Codigo = Val(txtFields(0))
     RespServItens.Recordset!codigoitemservico = ServRealizados.Recordset!IDUNICO
   End If
End If
Exit Sub

dkjdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub txtFields_Change(Index As Integer)
        If Index = 0 Then
           ItensServ.RecordSource = "select * from ItensParaServico where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
           ItensServ.Refresh
           
           ServRealizados.RecordSource = "select * from ServicosRealizados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
           ServRealizados.Refresh
           
           Data1.RecordSource = "select * from ItensAcrescentados where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
           Data1.Refresh
           
           
           data7.RecordSource = "select * from parcServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data7.Refresh
           
           data5.RecordSource = "select * from pagtoServico where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data5.Refresh
           
           With data5.Recordset
                If .RecordCount = 0 Then
                   saldoapagar = totalmov
                Else
                   nValorPago = 0
                   While Not .EOF
                            nValorPago = nValorPago + !valor
                             .MoveNext
                   Wend
                   .MoveFirst
                   If IsNumeric(totalmov) Then
                      saldoapagar = CCur(totalmov) - nValorPago
                   End If
                End If
           End With
           
           If ServRealizados.Recordset.RecordCount > 0 And ServRealizados.Recordset.AbsolutePosition <= 0 Then
              RespServItens.RecordSource = "select * from ResponsaveisServico where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & ServRealizados.Recordset!IDUNICO
              RespServItens.Refresh
           End If
     
           
        End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
    
    
    If Index = 3 Then
        
            If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) > 0 Then
               'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
    End If
    txtFields(Index).SelStart = 0
    txtFields(Index).SelLength = Len(txtFields(2))
    Data4.Refresh
    
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
              If Len(Trim(txtFields(3))) = 0 Then
                 Exit Sub
              End If
             If tipodocumento = "Cotação" Then
                If Data1.Recordset.RecordCount > 0 Then
                   Data1.Recordset.MoveFirst
                End If
                SendKeys "{right}"
                DataGrid1.SetFocus
                
             Else
               MaskEdBox1.SetFocus
               
             End If
              
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     
                     dbcombo1.SelLength = Len(dbcombo1)
                     
                  Else
                     SendKeys "{right}"
                     DBGRID1.SetFocus
                  End If
           End If
           
        End If
        Exit Sub
eorkrk:
        MsgBox Err.Description
        Resume Next
End Sub

 
 

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
            If Index = 1 Then
            If Len(txtFields(1)) > 0 Then
               Data2.Recordset.FindFirst ("sigla='" & txtFields(1) & "'")
               If Data2.Recordset.NoMatch Then
                    
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(1).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codoperador = Data2.Recordset!sigla
                  dbcombo2 = Data2.Recordset!nome
                  'datPrimaryRs.UpdateRecord
               End If
            End If
            End If
            If Index = 3 Then
            If Len(txtFields(3)) > 0 Then
               Data3.Recordset.MoveFirst
               Data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
               If Data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(3).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codvendedor = Data3.Recordset!Codigo
                  dbcombo3 = Data3.Recordset!nome
                  
                  'datPrimaryRs.UpdateRecord
               End If
            Else
                'txtFields(3).SetFocus
            End If
            End If
            If Index = 2 Then
              If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
                
                
                
                 If Len(txtFields(2)) > 0 And txtFields(2) <> 0 Then
                 Data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                 Data4.Refresh
                 
                  dbgrid4.Visible = False
               If Data4.Recordset.RecordCount = 0 Then
                  MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(2).SetFocus
               Else
                 
                  If Data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(Data4.Recordset!motivo)
                     
                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                      
                     datPrimaryrs.Recordset.Update
                     txtFields(2).SetFocus
                     Exit Sub
                  Else
                     If Day(Date) = Day(Data4.Recordset!NASC) And Month(Date) = Month(Data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        Beep
                        Beep
                        Beep
                     End If
                     dbcombo1 = Data4.Recordset!nome
                      
                     
                     datPrimaryrs.Recordset.Update
                  End If
                   VerDuplicatas

                  
               End If
               End If
            End If
            End If
          Exit Sub
errotxtfls:
            MsgBox Err.Description
            Resume Next
End Sub


Function ImprimeOrcamentoModoTexto(nCopias As Variant) As Integer
 On Error GoTo eorjkrj
         
         
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         Exit Function
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         If tipodocumento = "Orçamento" Then
            IMPRESSORA.ShowPrinter
         End If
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
         
         Printer.Print "Doc Nº " & txtFields(0) & "    " & MaskEdBox1 & "   " & MaskEdBox2
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print txtFields(2) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         If dbcombo1 <> "** Consumidor **" Then
            
            ' data4.Recordset.Find ("codigo='" & txtFields(0) & "'")
            Data4.RecordSource = "select * from clientes where codigo=" & txtFields(2) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
            Data4.Refresh
            Data4.Recordset.MoveFirst
            Printer.Print "Endereço: " & Data4.Recordset!Endereco
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print "Bairro: " & Data4.Recordset!bairro & "    Cidade: " & Data4.Recordset!Cidade & "   FONE:" & Data4.Recordset!fone1
         End If
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Vendedor " & txtFields(3) & "  " & dbcombo3
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Ref.  Descrição      Qt.     Preco         Total"
                       ' 123456 12345678901234567890  9999 9999.99 99999.99
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not Data1.Recordset.EOF
               
               
               
               
               Printer.CurrentX = 1
                If Not IsNull(Data1.Recordset!unidade) Then
                  Printer.Print Left(Data1.Recordset!descricao, 37) & "-" & Left(Data1.Recordset!unidade, 2)
               Else

                 Printer.Print Left(Data1.Recordset!descricao, 40)
               End If
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print Data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 3500
               Printer.Print Data1.Recordset!quantidade
               
               nTotalItens = nTotalItens + Data1.Recordset!quantidade
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 4500
               Printer.Print Format(Data1.Recordset!Preco, "#,###.00")
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 5500
               Printer.Print Format(Data1.Recordset!Total, "#,###.00")
               
               Data1.Recordset.MoveNext
               Printer.CurrentY = Printer.CurrentY + 10
         Wend
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL BRUTO R$ " & Format(totalbruto, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "                DESCONTO R$ " & Format(DescNota, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "              TOTAL LIQ. R$ " & Format(totalmov, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL DE ITENS " & nTotalItens
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         
         
         Printer.CurrentY = Printer.CurrentY + 10
         
         If tipodocumento = "Orçamento" Then
         Printer.Print "Forma de Pagamento"
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Printer.Print !codforma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                   .MoveNext
                   Printer.CurrentY = Printer.CurrentY + 10
              Wend
         End With
         Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         
               
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> Date Then
                 .MoveFirst
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "Detalhes do Pagamento"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
                 
                 While Not .EOF
                       Printer.CurrentY = Printer.CurrentY + 10
                       Printer.Print !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "------------------------------------------------"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "RECONHECO E PAGAREI A QUANTIA ACIMA"
              End If
         End With
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         If IsNull(datPrimaryrs.Recordset!Entrega) = False Then
            Printer.Print "End. de Entrega"
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print datPrimaryrs.Recordset!Entrega
            Printer.CurrentY = Printer.CurrentY + 10
         End If
         End If
         Printer.Print "------------------------------------------------"
         'Printer.Print Chr(14) & "GRATO. VOLTE SEMPRE !" & Chr(18)
         Printer.CurrentY = Printer.CurrentY + 10
         'Printer.Print "O ATENDIMENTO QUE CONQUISTA"
         'Printer.CurrentY = Printer.CurrentY + 10
         'Printer.Print "------------ EM VALOR FISCAL --------------------"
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
Function imprimeBuleto(vencimento As Date, valor As Currency, cliente As String)
            With buletas.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     .Delete
                     .MoveNext
               Wend
             End If
               .AddNew
               buletas.UpdateRecord
               .MoveLast
               .Edit
               !localpagamento = "QUALQUER BANCO ATE O VENCIMENTO"
               !vencimento = vencimento
               !DATADOC = Date
               !valor = valor
               !MENSAGEM1 = "APOS O VENCIMENTO COBRAR JUROS DE 0,34% AO DIA"
               !MENSAGEM2 = "+ 2% DE MULTA"
               !SACADO = cliente
               buletas.UpdateRecord
               nRetBul = MsgBox("Confirma a Impressão da Buleta?", vbYesNo, "Impressão de Buletas")
               If nRetBul = 6 Then
                    
                   
                  CrystalReport1.RetrieveDataFiles
                   CrystalReport1.Action = 1
               End If
               
            
            End With
            imprimeBuleto = 0
               
End Function

Function CupomCorisco() As Integer

   Dim cStatus As String
   Dim T As String
   Dim cMens As String
   Dim txtCodigo, txtforma, txtMensagem, txtDescricao, txtAliquota, txtqtde, txtvalorunitario As String
   
   
    cStatus = CTV3.AbrirCupom(T)

    'Função que analisa o retorno da impressora
    
    
    
    With Data1.Recordset
         .MoveFirst
         While Not .EOF
                   TipoDesconto = "%" 'percentual
                   txtDesconto = "0"
                   txtCodigo = !ref
                   txtDescricao = Left(!descricao, 20)
                   txtAliquota = !ICMS
                   txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
                   If Int(!quantidade) = !quantidade Then
                      TipoQuantidade = "I" 'fracionária
                      txtqtde = Int(!quantidade)
                   Else
                      TipoQuantidade = "F" 'fracionária
                      txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
                   End If
                   cMens = ""
                   cStatus = CTV3.RegistrarItem(txtCodigo, txtDescricao, "T", txtAliquota, txtqtde, txtvalorunitario, cMens)
                   .MoveNext
         Wend
         ' Inicial fechamento
   

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    cMens = ""
    cStatus = CTV3.TotalizarCupom(cMens)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!valor) = data5.Recordset!valor Then
            
            txtforma = Int(data5.Recordset!valor) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
            
         End If
         cMens = ""
         
         cStatus = CTV3.PagarCupom("1", "", "", txtforma, cMens)
         
         
         data5.Recordset.MoveNext
    Wend
    cMens = ""
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    cStatus = CTV3.MensagemPromocional(txtMensagem, "", "", "", "", "", "", "", cMens)
    ' Fecha cupom
    cMens = ""
    cStatus = CTV3.FecharCupom(cMens)
     
    End With
End Function


Function CupomBematech() As Integer
    
    Retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    With Data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
      
            TipoQuantidade = "I" 'fracionária
         
         
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         
         
        
        'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
         txtDesconto = "0"
         txtCodigo = !ref
         txtDescricao = Left(!descricao, 20)
         
         aliquotas.RecordSource = "select * from aliquotas where codigo='" & !ICMS & "'"
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = tiraVirgula(aliquotas.Recordset!ICMS) & "00"
         Else
            txtAliquota = "1700"
         End If
         
         
         
         txtvalorunitario = tiraVirgula(CStr(Format(!Preco - IIf(IsNull(!descv), 0, !descv), "###,###.00")))
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         Retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
         Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
         
         .MoveNext
                  
         
         
   Wend
   ' Inicial fechamento
    AcrescimoDesconto = "D" 'Desconto

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    
    Retorno = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!valor) = data5.Recordset!valor Then
            
            txtforma = Int(data5.Recordset!valor) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
            
         End If
         
         Retorno = Bematech_FI_EfetuaFormaPagamento(data5.Recordset!GRUPOFORMA, txtforma)
         data5.Recordset.MoveNext
    Wend
    
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    
    ' Fecha cupom
     Retorno = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
     
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    End With
End Function
Function tiraVirgula(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula = cTextoSemVirgula
End Function

Private Sub ImprimeCarne()
On Error GoTo sakjdsa

            cImpressoraAtual = Printer.DriverName
            cPortaAtual = Printer.port
            


            
            IMPRESSORA.ShowPrinter
            
            ret = carne.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            carne.PrinterName = Printer.DriverName
            carne.PrinterPort = Printer.port
            carne.PrinterDriver = Printer.DriverName
            'Printer.PaperSize = "Personalizado"
            
            
            
            
            carne.SelectionFormula = "{parcorc.codigo}=" & datPrimaryrs.Recordset!Codigo & "  and {parcorc.data} <> #" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# "
            carne.RetrieveDataFiles
            
            carne.PrintReport
            
            
            'Printer.de= cImpressoraAtual
            'Printer.Port = cPortaAtual
            'Printer.PaperSize = "Carta"
            


Exit Sub



sakjdsa:
MsgBox Err.Description
Resume Next

End Sub

Private Sub TDBGrid2_ComboSelect(ByVal ColIndex As Integer)
        
        If ColIndex = 0 Then
           TDBGrid2.Col = 1
           TDBGrid2_KeyPress (13)
        Else
          TDBGrid2.Col = 0
           SendKeys "{down}"
        End If
        
End Sub

Private Sub TDBGrid2_GotFocus()
On Error GoTo kjdjkdkj
If Data1.Recordset.AbsolutePage <= 0 Then Exit Sub
 
If IsNull(Data1.Recordset!IDUNICO) Then
   MsgBox "Não existem um serviço selecionado, que permita a inclusão de responsáveis", vbInformation
   Exit Sub
End If

If Len(Trim(Data1.Recordset!IDUNICO)) = 0 Then
   MsgBox "Não existem um serviço selecionado, que permita a inclusão de responsáveis", vbInformation
   Exit Sub
End If
 
RespProdutosAcrescentados.RecordSource = "select * from ResponsaveisProduto where codigo =" & Val(txtFields(0)) & " and codigoitemservico=" & Data1.Recordset!IDUNICO
RespProdutosAcrescentados.Refresh
 
With RespProdutosAcrescentados.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !Codigo = Val(txtFields(0))
        !codigoitemservico = Data1.Recordset!IDUNICO
        .Update
        .MoveFirst
     End If
End With

Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub TDBGrid2_KeyPress(KeyAscii As Integer)
On Error GoTo dkfdjfkd
If KeyAscii = 13 And TDBGrid2.Col = 1 Then
    KeyAscii = 0
    With RespProdutosAcrescentados.Recordset
         If .AbsolutePosition <= 0 Then Exit Sub
         If Len(Trim(!nome)) = 0 Then
            Exit Sub
         End If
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
     Dim cNomeResp As String
     If Len(Trim(RespProdutosAcrescentados.Recordset!nome)) > 0 Then
        cNomeResp = Trim(RespProdutosAcrescentados.Recordset!nome)
     Else
        Exit Sub
     End If
     If Not cNomeResp Like "*#*" Then
        With Responsaveis.Recordset
             .MoveFirst
             .Find ("nome like '" & cNomeResp & "*'")
             If .EOF Then .MoveFirst
        End With
        TDBDropDown2.DataSource = Responsaveis.Recordset
        SendKeys "%{down}"
        Exit Sub
     End If
     If VerificaResponsavelNaLista(txtFields(0), CInt(cNomeResp), 2, RespProdutosAcrescentados.Recordset!IDUNICO, RespProdutosAcrescentados.Recordset!codigoitemservico, datPrimaryrs.ConnectionString) Then
        RespProdutosAcrescentados.Recordset.Delete
        RespProdutosAcrescentados.Refresh
        MsgBox "Responsável ja foi incluido neste serviço!!!", vbInformation
        
        Exit Sub
     End If
     With Responsaveis.Recordset
          If .RecordCount > 0 Then .MoveFirst
          
          .Find ("codigo =" & cNomeResp)
          If .EOF Then
             MsgBox "Responsavel não localizado !!!", vbInformation, "Responsavel"
             Exit Sub
          Else
             RespProdutosAcrescentados.Recordset!codresponsavel = !Codigo
             RespProdutosAcrescentados.Recordset!Situacao = "Pendente"
             RespProdutosAcrescentados.Recordset!nome = !nome
             RespProdutosAcrescentados.Recordset.Update
          End If
           
          
     End With
End If


Exit Sub
dkfdjfkd:
MsgBox Err.Description
Resume Next

End Sub

Private Sub TDBGrid2_OnAddNew()
On Error GoTo dkjdfkj


If RespProdutosAcrescentados.Recordset.AbsolutePosition > 0 Then
   If RespProdutosAcrescentados.Recordset.AbsolutePosition > 0 Then
      RespProdutosAcrescentados.Recordset!Codigo = Val(txtFields(0))
      RespProdutosAcrescentados.Recordset!codigoitemservico = Data1.Recordset!IDUNICO
   End If
End If
Exit Sub

dkjdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub txtStatus_Change()
If txtStatus = "Aberto" Then
    shpStatus.BackColor = nAberto_Amarelo
    shpStatus.BorderColor = &H80000012
ElseIf txtStatus = "Em Execução" Then
    shpStatus.BackColor = nExecucao_Verde
    shpStatus.BorderColor = &H80000012
ElseIf txtStatus = "Concluido" Then
       shpStatus.BackColor = nConcluido_Azul
       shpStatus.BorderColor = &H80000012
ElseIf txtStatus = "Entregue" Then
        shpStatus.BackColor = nEntregue_Preto
        shpStatus.BorderColor = &H80000012
Else
    shpStatus.BackColor = &HC0C0C0
    shpStatus.BorderColor = &HC0C0C0
End If

End Sub

Sub Ativar_DesativarDigitacao(bSituacao As Boolean)
On Error GoTo dsjdkjs

DataGrid1.Enabled = bSituacao
Command10.Enabled = bSituacao

Command13.Enabled = bSituacao
Command14.Enabled = bSituacao
Command6.Enabled = bSituacao
Command7.Enabled = bSituacao

DataGrid3.Enabled = bSituacao
TDBGrid1.Enabled = bSituacao
TDBGrid2.Enabled = bSituacao
Command4.Enabled = bSituacao
cmdApagarRespProduto.Enabled = bSituacao
cmdApagarRespServ.Enabled = bSituacao
DBGRID1.Enabled = bSituacao
dtPrevisao.Enabled = bSituacao
 
obs.Enabled = bSituacao
HoraEntregaOS.Enabled = bSituacao
Perdescnota.Enabled = bSituacao
DescNota.Enabled = bSituacao
Command11.Enabled = bSituacao
Command12.Enabled = bSituacao
Command3.Enabled = bSituacao
Frame7.Enabled = bSituacao





Exit Sub
dsjdkjs:
MsgBox Err.Description


End Sub



Sub Ativar_DesativarDigitacaoPorPerfil(cPerfil As String)
    On Error GoTo dsjdkjs


If cPerfil = "Caixa" Then
    Frame7.Enabled = True
ElseIf cPerfil = "Atendente" Then
        DataGrid1.Enabled = True
        Command10.Enabled = True
        Command3.Enabled = True
        Command13.Enabled = True
        Command14.Enabled = True

        Command6.Enabled = True
        Command7.Enabled = True

        
        DataGrid3.Enabled = True
        TDBGrid1.Enabled = True
        TDBGrid2.Enabled = True
        Command4.Enabled = True
        cmdApagarRespProduto.Enabled = True
        cmdApagarRespServ.Enabled = True
        DBGRID1.Enabled = True
        dtPrevisao.Enabled = True
        HoraEntrega.Enabled = True
        obs.Enabled = True
        
        Perdescnota.Enabled = True
        DescNota.Enabled = True
        Command11.Enabled = True
        Command12.Enabled = True

End If




Exit Sub
dsjdkjs:
MsgBox Err.Description


End Sub


Function ValidarAcesso(cAcao As String) As Boolean
On Error GoTo ddmdsdsd
 
nRet = VerificaAcesso(tipodocumento)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Function
End If

Exit Function
ddmdsdsd:
MsgBox Err.Description



End Function


Sub VerificaDesconto()
On Error GoTo jskdsjdks

       With Data1.Recordset
            With Data1.Recordset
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
                 LiberadoDesconto = ""
              If DBGRID1.Col = 3 Then
                 If Not IsNull(!Precooriginal) Then
                    If !descp > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And IIf(IsNull(!permitidodesconto), "N", !permitidodesconto) = "N" Then
                       MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                       naofaz = "S"
                       LiberadoDesconto = ""
                       LiberarComSenha.dados = "NOTA " & txtFields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !descp
                       LiberarComSenha.vLiberaConsulta = "N"
                       LiberarComSenha.Show 1
                       If LiberadoDesconto <> "S" Then
                          MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                          !descp = 0
                          .Update
                          SendKeys "{0}" + "{enter}"
                          Exit Sub
                       End If
                       nRet = Auditar("Desconto", "O usuário permitiu o desconto de " & CStr(!descp) & " na O.S." & txtFields(0).Text & ".")
                        
                   End If
                   nPrecoProduto = !Preco
                   nTotalSemDesconto = nPrecoProduto * !quantidade
                   nPerc = Round(IIf(IsNull(!descp), 0, !descp) / 100, 2)
                   nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                   !descv = nDesconto
                   If LiberadoDesconto = "S" Then
                      !permitidodesconto = "S"
                   End If
                   !Total = (!Preco * !quantidade) - nDesconto
                   .Update
                End If
            End If
            If DBGRID1.Col = 4 Then
               If !descv > !Preco * !quantidade Then
                   MsgBox "Desconto acima do limite permitido", vbInformation
                   !descp = 0
                   .Update
                   SendKeys "{0}" + "{enter}"
                   Exit Sub
               End If
                  nPercv = IIf(IsNull(!Preco) Or (CCur(!Preco) = 0), 1, Round((100 * !descv) / (!Preco * !quantidade), 1))
                  If nPercv > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And IIf(IsNull(!permitidodesconto), "N", !permitidodesconto) = "N" Then
                     MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                     naofaz = "S"
                     LiberarComSenha.dados = "NOTA " & txtFields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !nPercv
                     LiberarComSenha.Show 1
                     If LiberadoDesconto <> "S" Then
                         MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                         !descv = 0
                         .Update
                         SendKeys "{0}" '+ "{enter}" + "{up}" + "{end}"
                      Exit Sub
                  End If
                  LiberadoDesconto = ""
               End If
                 !descp = nPercv
                 !permitidodesconto = "S"
                 !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                 .Update
            End If
     
End With
            
             
            
            
Exit Sub
jskdsjdks:
MsgBox Err.Description
Resume Next

End Sub
Function VerificaResponsaveisServicos_Produtos_Pendentes(nCodigoOs As Long, nTipo As Integer) As Boolean
On Error GoTo sdkjsdksj
Dim cStringConn As String
Dim conn_Consulta As New ADODB.Connection
Dim rst_servicos_sem_resp As New ADODB.Recordset
Dim cStringSQL As String

If nTipo = 1 Then
cStringSQL = "select DISTINCT servicosrealizados.coditem,servicosrealizados.nomeitem from servicosrealizados  " & _
             "left outer join responsaveisservico on servicosrealizados.idunico=responsaveisservico.codigoitemservico " & _
             "Where servicosrealizados.Codigo = " & nCodigoOs & " And responsaveisservico.situacao='Pendente'"
Else

cStringSQL = "select DISTINCT itensacrescentados.descricao from itensacrescentados left outer join responsaveisproduto " & _
             "on itensacrescentados.idunico = responsaveisproduto.codigoitemservico " & _
             "Where responsaveisproduto.situacao ='Pendente' And itensacrescentados.Codigo = " & nCodigoOs

End If
cStringConn = datPrimaryrs.ConnectionString

conn_Consulta.CursorLocation = adUseClient
conn_Consulta.Open cStringConn


Set rst_servicos_sem_resp = conn_Consulta.Execute(cStringSQL)

With rst_servicos_sem_resp
     If .RecordCount > 0 Then
        .MoveFirst
        Dim cStringMensagem As String
        While Not .EOF
                   If nTipo = 1 Then
                      cStringMensagem = cStringMensagem & "(*) " & !NOMEITEM & vbCrLf & vbCrLf
                   Else
                      cStringMensagem = cStringMensagem & "(*) " & !descricao & vbCrLf & vbCrLf
                   End If
                  .MoveNext
        Wend
        cStringMensagem = "O(s) " & IIf(nTipo = 1, "serviço", "produto") & "(s) abaixo esta(ão) COM SITUAÇÃO PENDENTE" & vbCrLf & vbCrLf & vbCrLf & cStringMensagem & vbCrLf & vbCrLf & "Favor Verificar e tentar novamente!!!!"
        MsgBox cStringMensagem, vbInformation
        Exit Function
     End If
End With

VerificaResponsaveisServicos_Produtos_Pendentes = True


Exit Function
sdkjsdksj:
MsgBox Err.Description
 
End Function

Function VerificaResponsaveisServicos_Produtos(nCodigoOs As Long, nTipo As Integer) As Boolean
On Error GoTo sdkjsdksj
Dim cStringConn As String
Dim conn_Consulta As New ADODB.Connection
Dim rst_servicos_sem_resp As New ADODB.Recordset
Dim cStringSQL As String

If nTipo = 1 Then
cStringSQL = "select servicosrealizados.coditem,servicosrealizados.nomeitem, responsaveisservico.codresponsavel, responsaveisservico.nome  from servicosrealizados  " & _
             "left outer join responsaveisservico on servicosrealizados.idunico=responsaveisservico.codigoitemservico " & _
             "Where servicosrealizados.Codigo = " & nCodigoOs & " And codresponsavel Is Null and responsaveisservico.codigo=" & nCodigoOs
Else

cStringSQL = "select distinct itensacrescentados.descricao from itensacrescentados left outer join responsaveisproduto " & _
             "on itensacrescentados.idunico = responsaveisproduto.codigoitemservico " & _
             "Where codresponsavel Is Null And itensacrescentados.Codigo = " & nCodigoOs & " and responsaveisproduto.codigo=" & nCodigoOs

End If
cStringConn = datPrimaryrs.ConnectionString

conn_Consulta.CursorLocation = adUseClient
conn_Consulta.Open cStringConn


Set rst_servicos_sem_resp = conn_Consulta.Execute(cStringSQL)

With rst_servicos_sem_resp
     If .RecordCount > 0 Then
        .MoveFirst
        Dim cStringMensagem As String
        While Not .EOF
                   If nTipo = 1 Then
                      cStringMensagem = cStringMensagem & "(*) " & !NOMEITEM & vbCrLf & vbCrLf
                   Else
                      cStringMensagem = cStringMensagem & "(*) " & !descricao & vbCrLf & vbCrLf
                   End If
                  .MoveNext
        Wend
        cStringMensagem = "O(s) " & IIf(nTipo = 1, "serviço", "produto") & "(s) abaixo esta(ão) SEM RESPONSÁVEL" & vbCrLf & vbCrLf & vbCrLf & cStringMensagem & vbCrLf & vbCrLf & "Favor Verificar e tentar novamente!!!!"
        MsgBox cStringMensagem, vbInformation
        Exit Function
     End If
End With

VerificaResponsaveisServicos_Produtos = True


Exit Function
sdkjsdksj:
MsgBox Err.Description
 
End Function
Function Controlador_AtribuirRespPadrao(nCodigoOs As Long, nCodigoResp As Integer, cNomeResp As String, cStringConn As String, nTipo As Integer, nID_Item As Long) As Boolean
On Error GoTo dkfjdk
Dim bRetorno As Boolean

InicializaConexao (cStringConn)

bRetorno = AtribuirRespPadrao(nCodigoOs, nCodigoResp, cNomeResp, nTipo, nID_Item)

TerminaConexao Not bRetorno

Controlador_AtribuirRespPadrao = bRetorno


Exit Function
dkfjdk:
MsgBox Err.Description

End Function
Function AtribuirRespPadrao(nCodigoOs As Long, nCodigoResp As Integer, cNomeResp As String, nTipo As Integer, nID_Item As Long) As Boolean
On Error GoTo dfkdkj


Dim cStringSQL As String
 
     
    
    cStringSQL = "insert into " & IIf(nTipo = 1, "responsaveisservico", "responsaveisproduto") & "  (codigo,codresponsavel,nome,situacao,codigoitemservico)  " & _
             "( select  " & nCodigoOs & ",'" & nCodigoResp & "','" & cNomeResp & "','Pendente', idunico from " & IIf(nTipo = 1, "servicosrealizados", "itensacrescentados") & " " & _
             "where not idunico in ( select codigoitemservico from " & IIf(nTipo = 1, "responsaveisservico", "responsaveisproduto") & " where codresponsavel =" & nCodigoResp & "and codigo=" & nCodigoOs & ") and codigo=" & nCodigoOs & ")"

 

             
cnConexaoUniversal.Execute cStringSQL


AtribuirRespPadrao = True
              
Exit Function
dfkdkj:
MsgBox Err.Description

End Function
Function Controlador_ConcluirTodosServicos(nCodigoOs As Long, cStringConn As String, nTipo As Integer) As Boolean
On Error GoTo sdsdkjskj
Dim bRetorno As Boolean
InicializaConexao cStringConn
 
bRetorno = ConcluirTodosServicos(nCodigoOs, nTipo)

TerminaConexao Not bRetorno

Controlador_ConcluirTodosServicos = bRetorno

Exit Function
sdsdkjskj:
  

End Function
Function ConcluirTodosServicos(nCodigoOs As Long, nTipo As Integer) As Boolean
On Error GoTo dfkdkj


Dim cStringSQL As String
cnConexaoUniversal.Execute "update " & IIf(nTipo = 1, "responsaveisservico", "responsaveisproduto") & " set situacao='Concluido' where codigo=" & nCodigoOs & " AND SITUACAO='Pendente'"

            
ConcluirTodosServicos = True
              
Exit Function
dfkdkj:
MsgBox Err.Description

End Function


Function VerificaResponsavelNaLista(nCodigoOs As Long, nCodigoResp As Integer, nTipo As Integer, nId_Linha As Long, nCodigoItem As Long, cStringConn As String) As Boolean
On Error GoTo dsjdfkjd

Dim conn_Consulta As New ADODB.Connection

conn_Consulta.CursorLocation = adUseClient

conn_Consulta.Open cStringConn

If conn_Consulta.Execute("select 1 from " & IIf(nTipo = 1, "responsaveisservico", "responsaveisproduto") & " where codigo=" & nCodigoOs & " and idunico <> " & nId_Linha & " and codresponsavel=" & nCodigoResp & " and codigoitemservico=" & nCodigoItem).RecordCount > 0 Then
   VerificaResponsavelNaLista = True
End If

conn_Consulta.Close
Set conn_Consulta = Nothing

Exit Function
dsjdfkjd:
MsgBox Err.Description

End Function
Sub BloqueaDesbloqueaTudo(bSituacao As Boolean)
On Error Resume Next

Frame1.Enabled = bSituacao
sstab1.Enabled = bSituacao
Frame8.Enabled = bSituacao

End Sub

Public Function RecebePagamento_OS(cControleCX As String, frmOwner As Form) As Boolean
On Error GoTo Erro

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
    If .data5.Recordset.RecordCount = 0 Then
       RecebePagamento_OS = True
       Exit Function
    End If
    .data5.Refresh
    
    If .Data1.Recordset.AbsolutePosition + 1 > 0 Then
       .Data1.Recordset.Update
    End If
    nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
    nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!incidencia), 0, Form1.lojaAtual.Recordset!incidencia)
    nTipo = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 0, Form1.lojaAtual.Recordset!TIPO)

    .data5.Recordset.MoveFirst
     
    While Not .data5.Recordset.EOF
       If .data5.Recordset!Situacao = "Caixa Pendente" Then
        vResposta = False
        vTentativas = 0
        If .data5.Recordset!Destino = "A Receber & Crediario" Then
            DoEvents
            If Efetiva_Crediario(CDbl(nIncidencia), CDbl(nJuros), CStr(nTipo), cControleCX, AtendimentoServicos, True, .data5.Recordset!IDUNICO) = False Then
                TerminaConexao True
                RecebePagamento_OS = False
                Exit Function
            End If
        ElseIf .data5.Recordset!Destino = "Cartao de Credito" Then
            DoEvents
            If Efetiva_Cartao(cControleCX, AtendimentoServicos, True, .data5.Recordset!IDUNICO) = False Then
                TerminaConexao True
                RecebePagamento_OS = False
                Exit Function
            End If
        ElseIf .data5.Recordset!Destino = "Cheques Recebidos" Then
            DoEvents
            If Efetiva_Cheque(cControleCX, AtendimentoServicos, True, .data5.Recordset!IDUNICO) = False Then
                TerminaConexao True
                RecebePagamento_OS = False
                Exit Function
            End If
        ElseIf .data5.Recordset!Destino = "Caixa" Then
            DoEvents
            If Efetiva_Dinheiro(cControleCX, AtendimentoServicos, True, .data5.Recordset!IDUNICO) = False Then
                TerminaConexao True
                RecebePagamento_OS = False
                Exit Function
            End If
        End If
      End If
        If Not .data5.Recordset.EOF Then
          .data5.Recordset.MoveNext
        End If
     Wend
 
     
     
End With

    RecebePagamento_OS = True

Exit Function
Erro:
MsgBox "Erro ao efetivar formas de pagamento." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"

End Function
