VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmDetalhesClientes 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   8670
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   11880
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDetalhesClientes.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.Frame fraGeral 
      BackColor       =   &H00DDECEE&
      Height          =   7740
      Left            =   315
      TabIndex        =   0
      Top             =   795
      Width           =   11295
      Begin TabDlg.SSTab SSTab1 
         Height          =   2355
         Left            =   165
         TabIndex        =   58
         Top             =   5295
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   4154
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Histórico"
         TabPicture(0)   =   "frmDetalhesClientes.frx":1E5A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "dlHistorico"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "txOcorrencia"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "btGravar"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "btCancelar"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Frame3"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).ControlCount=   6
         TabCaption(1)   =   "Autorizados a Comprar"
         TabPicture(1)   =   "frmDetalhesClientes.frx":1E76
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "dbgListaAutorizados"
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame3 
            Height          =   580
            Left            =   2940
            TabIndex        =   64
            Top             =   1740
            Width           =   3840
            Begin VB.CommandButton btSair 
               Caption         =   "&Fechar"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   2985
               Style           =   1  'Graphical
               TabIndex        =   68
               Top             =   160
               Width           =   765
            End
            Begin VB.CommandButton btAlterar 
               Caption         =   "Alte&rar"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   1080
               Style           =   1  'Graphical
               TabIndex        =   67
               Top             =   160
               Width           =   795
            End
            Begin VB.CommandButton btAdd 
               Caption         =   "&Adicionar"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   120
               Style           =   1  'Graphical
               TabIndex        =   66
               Top             =   160
               Width           =   930
            End
            Begin VB.CommandButton btDestacar 
               Caption         =   "&Destacar"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   1890
               Style           =   1  'Graphical
               TabIndex        =   65
               Top             =   160
               Width           =   1080
            End
         End
         Begin VB.CommandButton btCancelar 
            BackColor       =   &H00D9EEF2&
            Caption         =   "Ca&ncelar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1500
            Style           =   1  'Graphical
            TabIndex        =   63
            Top             =   1950
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.CommandButton btGravar 
            BackColor       =   &H00D9EEF2&
            Caption         =   "&Gravar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   270
            Style           =   1  'Graphical
            TabIndex        =   62
            Top             =   1950
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.TextBox txOcorrencia 
            Height          =   1110
            Left            =   75
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   59
            Top             =   720
            Visible         =   0   'False
            Width           =   10935
         End
         Begin VB.ListBox dlHistorico 
            Columns         =   1
            Height          =   1110
            Left            =   75
            TabIndex        =   61
            Top             =   705
            Width           =   10920
         End
         Begin MSDataGridLib.DataGrid dbgListaAutorizados 
            Height          =   1875
            Left            =   -74925
            TabIndex        =   69
            Top             =   375
            Width           =   10905
            _ExtentX        =   19235
            _ExtentY        =   3307
            _Version        =   393216
            AllowUpdate     =   0   'False
            AllowArrows     =   -1  'True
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
            BeginProperty Column02 
               DataField       =   "cpf"
               Caption         =   "CPF"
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
               DataField       =   "rg"
               Caption         =   "RG"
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
                  ColumnWidth     =   1379,906
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   5414,74
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1800
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1679,811
               EndProperty
            EndProperty
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "HISTÓRIO DO CLIENTE"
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
            Height          =   270
            Left            =   75
            TabIndex        =   60
            Top             =   465
            Width           =   10950
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Novo Cadastro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9030
         Style           =   1  'Graphical
         TabIndex        =   57
         Top             =   675
         Width           =   2130
      End
      Begin VB.CommandButton btCadastro 
         Caption         =   "&Editar Cadastro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   9030
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   330
         Width           =   2130
      End
      Begin VB.CommandButton cmdAmpliar 
         Caption         =   "&Ampliar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   8520
         TabIndex        =   55
         Top             =   3360
         Width           =   2625
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00DDECEE&
         Height          =   735
         Left            =   210
         TabIndex        =   3
         Top             =   4065
         Width           =   10935
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00D9EEF2&
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   29
            Left            =   8940
            TabIndex        =   11
            Top             =   180
            Width           =   570
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00D9EEF2&
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   28
            Left            =   5685
            TabIndex        =   10
            Top             =   195
            Width           =   825
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00D9EEF2&
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   27
            Left            =   3120
            TabIndex        =   9
            Top             =   210
            Width           =   570
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00D9EEF2&
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   26
            Left            =   120
            TabIndex        =   8
            Top             =   210
            Width           =   2085
         End
         Begin VB.Label lbEmpresa 
            BackColor       =   &H00DCF9FA&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   120
            TabIndex        =   7
            Top             =   405
            Width           =   2895
         End
         Begin VB.Label lbCargo 
            BackColor       =   &H00DCF9FA&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   3120
            TabIndex        =   6
            Top             =   405
            Width           =   2535
         End
         Begin VB.Label lbEmprEndec 
            BackColor       =   &H00DCF9FA&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   5685
            TabIndex        =   5
            Top             =   390
            Width           =   3240
         End
         Begin VB.Label lbEmprbar 
            BackColor       =   &H00DCF9FA&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   8940
            TabIndex        =   4
            Top             =   375
            Width           =   1935
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Nome do Cliente"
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
         Height          =   735
         Left            =   240
         TabIndex        =   1
         Top             =   225
         Width           =   8760
         Begin VB.Label lbNome 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000040&
            Height          =   495
            Index           =   0
            Left            =   15
            TabIndex        =   2
            Top             =   180
            Width           =   8430
         End
      End
      Begin MSAdodcLib.Adodc adoConsulta 
         Height          =   330
         Left            =   7545
         Top             =   4380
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
         RecordSource    =   ""
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Image iFoto 
         BorderStyle     =   1  'Fixed Single
         DataField       =   "Foto"
         Height          =   1800
         Left            =   8535
         Stretch         =   -1  'True
         Top             =   1560
         Width           =   2625
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOTO"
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
         Height          =   270
         Left            =   8520
         TabIndex        =   54
         Top             =   1245
         Width           =   2655
      End
      Begin VB.Label Label4 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   4665
         TabIndex        =   53
         Top             =   4965
         Width           =   1215
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00D9EEF2&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente Desde:"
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
         Index           =   14
         Left            =   3360
         TabIndex        =   52
         Top             =   4980
         Width           =   1260
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "- Para que a ocorrência seja exibida na tela de vendas, selecione-a clique em DESTACAR."
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   6075
         TabIndex        =   51
         Top             =   4950
         Width           =   5115
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "- Para alterar uma das ocorrências, selecione-a e clique em ALTERAR."
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   6075
         TabIndex        =   50
         Top             =   4785
         Width           =   4365
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   38
         Left            =   4080
         TabIndex        =   47
         Top             =   2535
         Width           =   1155
      End
      Begin VB.Label CPF 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2280
         TabIndex        =   46
         Top             =   3585
         Width           =   1710
      End
      Begin VB.Label CPF 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   17
         Left            =   240
         TabIndex        =   45
         Top             =   3615
         Width           =   1335
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   12
         Left            =   2760
         TabIndex        =   44
         Top             =   3075
         Width           =   765
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   11
         Left            =   1560
         TabIndex        =   43
         Top             =   3075
         Width           =   1080
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   10
         Left            =   210
         TabIndex        =   42
         Top             =   3075
         Width           =   1320
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   9
         Left            =   2640
         TabIndex        =   41
         Top             =   2535
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   8
         Left            =   1440
         TabIndex        =   40
         Top             =   2535
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   7
         Left            =   240
         TabIndex        =   39
         Top             =   2535
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   4440
         TabIndex        =   38
         Top             =   3585
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   7710
         TabIndex        =   37
         Top             =   2025
         Width           =   315
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   2400
         TabIndex        =   36
         Top             =   2025
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   240
         TabIndex        =   35
         Top             =   2025
         Width           =   570
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   34
         Top             =   1545
         Width           =   885
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   1380
         TabIndex        =   33
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   32
         Top             =   1080
         Width           =   660
      End
      Begin VB.Label lbCodigo 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   1275
         Width           =   1140
      End
      Begin VB.Label lbEndereco 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   1740
         Width           =   7395
      End
      Begin VB.Label lbBairro 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   2220
         Width           =   2055
      End
      Begin VB.Label lbFone1 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   28
         Top             =   2730
         Width           =   1095
      End
      Begin VB.Label lbCPF 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   3810
         Width           =   1935
      End
      Begin VB.Label lbNome 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Index           =   1
         Left            =   1380
         TabIndex        =   26
         Top             =   1275
         Width           =   7035
      End
      Begin VB.Label lbNascimento 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   240
         TabIndex        =   25
         Top             =   3270
         Width           =   1215
      End
      Begin VB.Label lbCidade 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   2400
         TabIndex        =   24
         Top             =   2220
         Width           =   5235
      End
      Begin VB.Label lbFone2 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   1440
         TabIndex        =   23
         Top             =   2730
         Width           =   1095
      End
      Begin VB.Label lbClular 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   2640
         TabIndex        =   22
         Top             =   2730
         Width           =   1335
      End
      Begin VB.Label lbNaturalidade 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   4080
         TabIndex        =   21
         Top             =   2730
         Width           =   4350
      End
      Begin VB.Label lbUF 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   7710
         TabIndex        =   20
         Top             =   2205
         Width           =   615
      End
      Begin VB.Label lbEstCivil 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   1560
         TabIndex        =   19
         Top             =   3270
         Width           =   1095
      End
      Begin VB.Label lbConjuge 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   2760
         TabIndex        =   18
         Top             =   3270
         Width           =   5655
      End
      Begin VB.Label lbRG 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   2280
         TabIndex        =   17
         Top             =   3810
         Width           =   2055
      End
      Begin VB.Label lbCep 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   4440
         TabIndex        =   16
         Top             =   3825
         Width           =   1575
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00D9EEF2&
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   31
         Left            =   225
         TabIndex        =   15
         Top             =   4980
         Width           =   1470
      End
      Begin VB.Label lbLimite 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   1785
         TabIndex        =   14
         Top             =   4950
         Width           =   1515
      End
      Begin VB.Label lbTipo 
         BackColor       =   &H00DCF9FA&
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Left            =   7710
         TabIndex        =   13
         Top             =   1740
         Width           =   735
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   13
         Left            =   7710
         TabIndex        =   12
         Top             =   1545
         Width           =   390
      End
   End
   Begin VB.Label lbTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "INFORMAÇÕES DO CLIENTE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Left            =   3090
      TabIndex        =   48
      Top             =   360
      Width           =   5715
   End
   Begin VB.Label lbFundo 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   1  'Fixed Single
      Height          =   8385
      Left            =   240
      TabIndex        =   49
      Top             =   240
      Width           =   11535
   End
End
Attribute VB_Name = "frmDetalhesClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vNomeCliente As String
Public vCodCliente As String
Public vIDCliente As Currency
Public vIDOcorrencia As Integer
Public vIDArr As Variant

Private Sub Command1_Click()

On Error GoTo Erro
    
    cadclientes.Show 1
Exit Sub
Erro:
MsgBox Err.Description
Resume Next




End Sub

Private Sub cmdAmpliar_Click()
On Error GoTo sdkjskj


Set frmFotoAmpliada.iFoto.DataSource = iFoto.DataSource
frmFotoAmpliada.Show 1

Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub FlatBttn1_Click()

End Sub

Private Sub Form_Activate()
On Error GoTo Erro
    
    lbFundo.Width = Me.Width - 500
    lbFundo.Height = Me.Height - 600
    fraGeral.Top = (Me.Height / 2) - (fraGeral.Height / 2)
    fraGeral.Left = (Me.Width / 2) - (fraGeral.Width / 2)
    lbTitulo.Top = lbFundo.Top + 120
    lbTitulo.Left = (Me.Width / 2) - (lbTitulo.Width / 2)
    dlHistorico.Clear
    
    
    adoConsulta.RecordSource = "SELECT CLIENTES.*, CLIENTES_FOTO.FOTO FROM CLIENTES LEFT OUTER JOIN  CLIENTES_FOTO ON CLIENTES_FOTO.CODIGOCLIENTE=CLIENTES.IDUNICO WHERE CODIGO=" & vCodCliente & " and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, adoConsulta.ConnectionString) & ")"
    adoConsulta.Refresh
    
    If adoConsulta.Recordset.RecordCount = 1 Then
        Set dbgListaAutorizados.DataSource = Orcamento.dDaoDinnamus.GerarResultSet("select * from clientes where codigoclienteresp=" & adoConsulta.Recordset!idunico)
        With adoConsulta.Recordset
            vIDCliente = !idunico
            lbNome(0).Caption = IIf(Not IsNull(!nome), !nome, "")
            lbCodigo.Caption = " " & IIf(Not IsNull(!Codigo), !Codigo, "")
            lbNome(1).Caption = " " & IIf(Not IsNull(!nome), !nome, "")
            lbEndereco.Caption = " " & IIf(Not IsNull(!Endereco), !Endereco, "")
            If IsNull(!TipoCli) = False And Trim(!TipoCli) = "J" Then
                lbTipo.Caption = " " & "Jurídica"
            ElseIf IsNull(!TipoCli) = False And Trim(!TipoCli) = "F" Then
                lbTipo.Caption = " " & "Física"
            Else
                lbTipo.Caption = ""
            End If
            lbBairro.Caption = " " & IIf(Not IsNull(!Bairro), !Bairro, "")
            lbCidade.Caption = " " & IIf(Not IsNull(!Cidade), !Cidade, "")
            lbUF.Caption = " " & IIf(Not IsNull(!uf), !uf, "")
            lbFone1.Caption = " " & IIf(Not IsNull(!fone1), !fone1, "")
            lbFone2.Caption = " " & IIf(Not IsNull(!fone2), !fone2, "")
            lbClular.Caption = " " & IIf(Not IsNull(!Celular), !Celular, "")
            lbNaturalidade.Caption = " " & IIf(Not IsNull(!NATURALIDADE), !NATURALIDADE, "")
            If Not IsNull(!dataad) Then
                Label4.Caption = " " & CStr(Format(!dataad, "dd/mm/yyyy)"))
            Else
                Label4.Caption = ""
            End If
            If IsNull(!NASC) = False And IsDate(!NASC) = True Then
                lbNascimento.Caption = " " & CStr(Format(!NASC, "dd/mm/yyyy)"))
            Else
                lbNascimento.Caption = ""
            End If
            Set iFoto.DataSource = adoConsulta.Recordset
            lbEstCivil.Caption = " " & IIf(Not IsNull(!ESTADOCIVIL), !ESTADOCIVIL, "")
            lbConjuge.Caption = " " & IIf(Not IsNull(!conjuge), !conjuge, "")
            lbCPF.Caption = " " & IIf(Not IsNull(!CPF), !CPF, "")
            lbRG.Caption = " " & IIf(Not IsNull(!RG), !RG, "")
            lbCep.Caption = " " & IIf(Not IsNull(!CEP), !CEP, "")
            lbEmpresa.Caption = " " & IIf(Not IsNull(!ONDETRABALHA), !ONDETRABALHA, "")
            lbCargo.Caption = " " & IIf(Not IsNull(!cargo), !cargo, "")
            lbEmprEndec.Caption = " " & IIf(Not IsNull(!ENDERECOTRABALHO), !ENDERECOTRABALHO, "")
            lbEmprbar.Caption = " " & IIf(Not IsNull(!BAIRROTRABALHO), !BAIRROTRABALHO, "")
            lbLimite.Caption = " " & IIf(Not IsNull(!limite), !limite, "")
        End With
        
        adoConsulta.RecordSource = "SELECT OcorrenciasDosClientes.idunico, OcorrenciasDosClientes.idcliente, OcorrenciasDosClientes.codocorrencia, TabelaDeOcorrenciaClientes.descricao, OcorrenciasDosClientes.DATA, " & _
                                   "OcorrenciasDosClientes.Detalhes, OcorrenciasDosClientes.Exibir FROM OcorrenciasDosClientes INNER JOIN TabelaDeOcorrenciaClientes ON OcorrenciasDosClientes.codocorrencia = TabelaDeOcorrenciaClientes.idunico " & _
                                   "WHERE OcorrenciasDosClientes.idcliente=" & vIDCliente & " ORDER BY OcorrenciasDosClientes.DATA"
        adoConsulta.Refresh
        With adoConsulta.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                Dim vData As String
                Dim vOcorrencia As String
                Dim vDetalhes As String
                Dim vExibir As String
                Dim vArr As String
                Dim vContador As Integer
                While Not .EOF
                    If IsNull(!Data) = False And IsDate(!Data) = True Then
                        vData = CStr(Format(!Data, "dd/m/yyyy"))
                    Else
                        vData = "00/00/0000"
                    End If
                    If IsNull(!descricao) = False And Len(Trim(!descricao)) > 0 Then
                        vOcorrencia = !descricao
                    Else
                        vOcorrencia = "Desconhecida"
                    End If
                    If IsNull(!Detalhes) = False And Len(Trim(!Detalhes)) > 0 Then
                        vDetalhes = !Detalhes
                    Else
                        vDetalhes = ""
                    End If

                    If !Exibir = False Or IsNull(!Exibir) = True Then
                        vExibir = ""
                    ElseIf !Exibir = True Then
                        vExibir = " << EXIBIR >>"
                    End If
                    dlHistorico.AddItem (vData & " - " & vOcorrencia & ". " & vDetalhes & vExibir)
                    
                    
                    
                    vArr = vArr & !idunico & "|"
                    vContador = vContador + 1
                    .MoveNext
                Wend
                vIDArr = Split(vArr, "|", vContador + 1)
            End If
        End With
    Else
        MsgBox "Cliente inexistente ou duplicado. Verifique no módulo de cadastro.", vbInformation, "DinnamuS - Consulta"
        Unload Me
    End If
   
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btSair_Click()
    Unload Me
End Sub

Public Sub Linpa_Tela()
    txOcorrencia.Visible = False
    btGravar.Visible = False
    btCancelar.Visible = False
    btAlterar.Enabled = True
    btCadastro.Enabled = True
    btSair.Enabled = True
    dlHistorico.Enabled = True
    btAdd.Enabled = True
    'dlHistorico.Height = 4470
End Sub

Public Sub Abre_Tela()
    'dlHistorico.Height = 2700
    btGravar.Visible = True
    btCancelar.Visible = True
    txOcorrencia.Visible = True
    txOcorrencia.Text = ""
    btAlterar.Enabled = False
    btCadastro.Enabled = False
    btSair.Enabled = False
    dlHistorico.Enabled = False
    btAdd.Enabled = False
    txOcorrencia.SetFocus
End Sub

Private Sub btAdd_Click()
    vIDOcorrencia = 0
    Abre_Tela
End Sub

Private Sub btGravar_Click()
On Error GoTo Erro
   
    If Len(Trim(txOcorrencia.Text)) > 0 Then
        If Len(Trim(txOcorrencia.Text)) < 200 Then
            Dim vIDTabocorrncia As Integer
            adoConsulta.RecordSource = "SELECT * FROM TabelaDeOcorrenciaClientes WHERE (descricao = 'Informações')"
            adoConsulta.Refresh
            With adoConsulta.Recordset
                If .RecordCount > 0 Then
                    vIDTabocorrncia = !idunico
                Else
                    .AddNew
                    !descricao = "Informações"
                    .Update
                    vIDTabocorrncia = !idunico
                End If
            End With
            
            adoConsulta.RecordSource = "SELECT * FROM OcorrenciasDosClientes WHERE idunico=0"
            adoConsulta.Refresh
            If vIDOcorrencia = 0 Then
                With adoConsulta.Recordset
                    .AddNew
                    !idcliente = vIDCliente
                    !idunico = GerarNovoCodigoTabela(adoConsulta.ConnectionString, "OcorrenciasDosClientes")
                    !codocorrencia = vIDTabocorrncia
                    !Data = Format(date, "mm/dd/yy")
                    !Detalhes = txOcorrencia.Text
                    .Update
                End With
            Else
                adoConsulta.RecordSource = "SELECT * FROM OcorrenciasDosClientes WHERE idunico=" & vIDOcorrencia
                adoConsulta.Refresh
                With adoConsulta.Recordset
                    If .RecordCount > 0 Then
                        !Detalhes = txOcorrencia.Text
                        .Update
                    End If
                End With
            End If
        Else
            MsgBox "O limite máxiomo do campo é de 200 caracteres.", vbInformation, "DinnamuS - Consulta Cliente"
            txOcorrencia.SetFocus
        End If
    End If

    Linpa_Tela
    
    Form_Activate
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCancelar_Click()
    Linpa_Tela
End Sub


Private Sub btAlterar_Click()
On Error GoTo Erro
If dlHistorico.SelCount > 0 Then
        Dim i As Integer
        i = dlHistorico.ListIndex
        txOcorrencia.Text = ""
        vIDOcorrencia = 0
        
        adoConsulta.RecordSource = "SELECT OcorrenciasDosClientes.idunico,OcorrenciasDosClientes.idcliente, OcorrenciasDosClientes.codocorrencia, TabelaDeOcorrenciaClientes.descricao, OcorrenciasDosClientes.DATA, " & _
                                   "OcorrenciasDosClientes.Detalhes FROM OcorrenciasDosClientes INNER JOIN TabelaDeOcorrenciaClientes ON OcorrenciasDosClientes.codocorrencia = TabelaDeOcorrenciaClientes.idunico " & _
                                   "WHERE OcorrenciasDosClientes.idunico=" & vIDArr(i) & " ORDER BY OcorrenciasDosClientes.DATA"
        adoConsulta.Refresh
        With adoConsulta.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                If Trim(!descricao) = "Informações" Then
                    Abre_Tela
                    vIDOcorrencia = !idunico
                    'lbTituloOcorrencia.Caption = "Ocorrência de " & !Data
                    txOcorrencia.Text = CStr(!Detalhes)
                Else
                    MsgBox "Você só pode alterar ocorrências do tipo 'INFORMAÇÕES'.", vbInformation, "DinnamuS - consulta Clientes"
                    dlHistorico.SetFocus
                End If
            End If
        End With
Else
    MsgBox "Selecione uma Ocorrência", vbInformation, "DinnamuS - Consulta Clientes"
    dlHistorico.SetFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btDestacar_Click()
On Error GoTo Erro
If dlHistorico.SelCount > 0 Then
        Dim i As Integer
        i = dlHistorico.ListIndex
        txOcorrencia.Text = ""
        vIDOcorrencia = 0
        
        adoConsulta.RecordSource = "SELECT OcorrenciasDosClientes.idunico,OcorrenciasDosClientes.idcliente, OcorrenciasDosClientes.codocorrencia, OcorrenciasDosClientes.DATA, " & _
                                   "OcorrenciasDosClientes.Detalhes, OcorrenciasDosClientes.Exibir FROM OcorrenciasDosClientes  " & _
                                   "WHERE OcorrenciasDosClientes.idunico=" & vIDArr(i) & " ORDER BY OcorrenciasDosClientes.DATA"
        adoConsulta.Refresh
        With adoConsulta.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                If !Exibir = False Or IsNull(!Exibir) = True Then
                    !Exibir = True
                    .Update
                    Form_Activate
                ElseIf !Exibir = True Then
                    !Exibir = False
                    .Update
                    Form_Activate
                End If
            End If
        End With
Else
    MsgBox "Selecione uma Ocorrência", vbInformation, "DinnamuS - Consulta Clientes"
    dlHistorico.SetFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub dlHistorico_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
If dlHistorico.SelCount > 0 Then
    dlHistorico.ToolTipText = dlHistorico.Text
End If
End Sub


Private Sub btCadastro_Click()
On Error GoTo Erro
    cadclientes.codconsulta = lbCodigo
    cadclientes.Show 1
Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then Unload Me
End Sub

