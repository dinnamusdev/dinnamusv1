VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmusuario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de usuários"
   ClientHeight    =   8865
   ClientLeft      =   4455
   ClientTop       =   2595
   ClientWidth     =   7185
   Icon            =   "frmusuario.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8865
   ScaleWidth      =   7185
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin TabDlg.SSTab SSTab1 
      Height          =   1485
      Left            =   120
      TabIndex        =   45
      Top             =   7305
      Width           =   5595
      _ExtentX        =   9869
      _ExtentY        =   2619
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Opções Gerenciais"
      TabPicture(0)   =   "frmusuario.frx":1CFA
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "chkFields(3)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "chkFields(4)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "chkFields(1)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Limite de Desconto"
      TabPicture(1)   =   "frmusuario.frx":1D16
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "FrameLimite"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.CheckBox chkFields 
         Caption         =   "Acesso a Retaguarda"
         DataField       =   "Gerente"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   1
         Left            =   -74820
         TabIndex        =   48
         Top             =   585
         Width           =   2190
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "(Permite ao usuário o acesso a caixas.)"
         DataField       =   "Acesso_Caixa"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   4
         Left            =   -72585
         TabIndex        =   47
         Top             =   600
         Width           =   3105
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "Permitir visualização total de sistema ( SUPER USUÁRIO )"
         DataField       =   "Acesso_Sistema"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   3
         Left            =   -74805
         TabIndex        =   46
         Top             =   990
         Width           =   4530
      End
      Begin VB.Frame FrameLimite 
         Caption         =   "Opções do Limite Máximo de Desconto"
         Height          =   870
         Left            =   165
         TabIndex        =   49
         Top             =   405
         Width           =   5265
         Begin VB.CheckBox chkAtivarLimite 
            Caption         =   "Ativar Limite de Desconto"
            DataField       =   "ativarlimitedesc"
            DataSource      =   "datPrimaryRS"
            Height          =   255
            Left            =   75
            TabIndex        =   51
            Top             =   405
            Width           =   2400
         End
         Begin VB.TextBox txtLimiteMaximo 
            BackColor       =   &H00FFFFFF&
            DataField       =   "descontomaximo"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Left            =   3135
            TabIndex        =   50
            Top             =   495
            Width           =   1140
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Valor Máximo Permitido ao Usuário:"
            Height          =   195
            Index           =   9
            Left            =   2610
            TabIndex        =   52
            Top             =   240
            Width           =   2490
         End
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Quanto a Senha"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1530
      Left            =   3375
      TabIndex        =   39
      Top             =   4575
      Width           =   2295
      Begin VB.CheckBox Check1 
         Caption         =   "Usuário Altera Senha?"
         DataField       =   "UsuarioAlteraSenha"
         DataSource      =   "datPrimaryRs"
         Height          =   330
         Left            =   150
         TabIndex        =   44
         Top             =   1080
         Width           =   1890
      End
      Begin VB.TextBox txtDias 
         DataField       =   "ValidadeDias"
         DataSource      =   "datPrimaryRs"
         Height          =   300
         Left            =   495
         TabIndex        =   42
         Top             =   675
         Width           =   630
      End
      Begin VB.CheckBox chkExpirar 
         Caption         =   "Expirar Senha?"
         DataField       =   "ExpirarSenha"
         DataSource      =   "datPrimaryRs"
         Height          =   240
         Left            =   150
         TabIndex        =   40
         Top             =   300
         Width           =   1485
      End
      Begin VB.Label lblDias 
         Caption         =   "Dias"
         Height          =   180
         Left            =   1215
         TabIndex        =   43
         Top             =   705
         Width           =   495
      End
      Begin VB.Label lblEm 
         Caption         =   "Em"
         Height          =   180
         Left            =   195
         TabIndex        =   41
         Top             =   705
         Width           =   495
      End
   End
   Begin VB.TextBox txtCodigo 
      BackColor       =   &H00FFFFFF&
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Left            =   2835
      TabIndex        =   38
      Top             =   1920
      Visible         =   0   'False
      Width           =   795
   End
   Begin VB.Frame FraBio 
      Caption         =   "Biometria"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1530
      Left            =   150
      TabIndex        =   36
      Top             =   4575
      Width           =   3225
      Begin VB.CommandButton cmdBiometria 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Capturar Digital"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   90
         MaskColor       =   &H00000000&
         Picture         =   "frmusuario.frx":1D32
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   270
         Width           =   1530
      End
      Begin VB.Line Line1 
         BorderColor     =   &H000000FF&
         BorderWidth     =   5
         Visible         =   0   'False
         X1              =   2730
         X2              =   2055
         Y1              =   435
         Y2              =   1185
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H000000FF&
         BorderWidth     =   5
         Height          =   1035
         Left            =   1725
         Shape           =   3  'Circle
         Top             =   285
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Image Image1 
         Height          =   1080
         Left            =   1635
         Picture         =   "frmusuario.frx":3F3C
         Stretch         =   -1  'True
         Top             =   270
         Visible         =   0   'False
         Width           =   1485
      End
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H00FFFFFF&
      DataField       =   "Loja_trabalho"
      DataSource      =   "datPrimaryRS"
      Height          =   315
      Index           =   8
      Left            =   1440
      TabIndex        =   9
      Top             =   3840
      Width           =   690
   End
   Begin MSDataListLib.DataCombo cbLojas 
      Height          =   315
      Left            =   2145
      TabIndex        =   10
      Top             =   3840
      Width           =   3435
      _ExtentX        =   6059
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.CommandButton btAlterar 
      Caption         =   "Alterar"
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
      Left            =   2640
      TabIndex        =   34
      Top             =   4275
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      DataField       =   "email"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   7
      Left            =   3240
      TabIndex        =   6
      Top             =   3075
      Width           =   2295
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmusuario.frx":926A
      Height          =   1725
      Left            =   120
      TabIndex        =   25
      Top             =   120
      Width           =   5550
      _ExtentX        =   9790
      _ExtentY        =   3043
      _Version        =   393216
      BackColor       =   16777215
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "sigla"
         Caption         =   "Sigla"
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
         DataField       =   "departamento"
         Caption         =   "Departamento"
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
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2715,024
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1365,165
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   120
      Top             =   600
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
      RecordSource    =   "select * from usuario"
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
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   5
      Left            =   4440
      PasswordChar    =   "*"
      TabIndex        =   13
      Top             =   4275
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H00FFFFFF&
      DataField       =   "departamento"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   2
      Left            =   1440
      TabIndex        =   4
      Top             =   2670
      Width           =   4080
   End
   Begin VB.TextBox txtFields 
      DataField       =   "senha"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   4
      Left            =   1440
      PasswordChar    =   "*"
      TabIndex        =   11
      Top             =   4275
      Width           =   1140
   End
   Begin VB.TextBox txtFields 
      DataField       =   "motivo"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   3
      Left            =   3225
      TabIndex        =   8
      Top             =   3435
      Width           =   2310
   End
   Begin VB.CheckBox chkFields 
      DataField       =   "bloqueio"
      DataSource      =   "datPrimaryRS"
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   2
      Left            =   1455
      TabIndex        =   7
      Top             =   3435
      Width           =   300
   End
   Begin VB.TextBox txtFields 
      DataField       =   "nome"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   1440
      TabIndex        =   3
      Top             =   2295
      Width           =   4080
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H00FFFFFF&
      DataField       =   "sigla"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   2
      Top             =   1920
      Width           =   795
   End
   Begin VB.TextBox txtFields 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   6
      Left            =   4440
      PasswordChar    =   "*"
      TabIndex        =   12
      Top             =   4275
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSAdodcLib.Adodc vendedor 
      Height          =   330
      Left            =   120
      Top             =   210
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
      RecordSource    =   "SELECT * FROM vendedor WHERE (nome IS NOT NULL) ORDER BY nome"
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
      Height          =   8820
      Left            =   5760
      TabIndex        =   29
      Top             =   0
      Width           =   1335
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
         Left            =   105
         Picture         =   "frmusuario.frx":9285
         Style           =   1  'Graphical
         TabIndex        =   0
         Top             =   630
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   105
         Picture         =   "frmusuario.frx":9E44
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   2640
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   120
         Picture         =   "frmusuario.frx":A8B8
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   4635
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   750
         Left            =   120
         Picture         =   "frmusuario.frx":B52E
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   6645
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   8655
         Left            =   30
         TabIndex        =   30
         Top             =   120
         Width           =   1260
      End
   End
   Begin VB.Frame frmOperadorCaixa 
      Caption         =   "Opções para Operadores de Caixa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   180
      TabIndex        =   26
      Top             =   6120
      Width           =   5500
      Begin VB.CommandButton btVendedor 
         Caption         =   "Cad. Vendedor"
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
         Left            =   4080
         TabIndex        =   35
         Top             =   720
         Width           =   1335
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "(O usuário possui a função de caixa.)"
         DataField       =   "caixa"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   0
         Left            =   2070
         TabIndex        =   14
         Top             =   278
         Width           =   3270
      End
      Begin MSDataListLib.DataCombo codvenda 
         Bindings        =   "frmusuario.frx":C130
         Height          =   315
         Left            =   2040
         TabIndex        =   15
         Top             =   713
         Width           =   1980
         _ExtentX        =   3493
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         BoundColumn     =   "codigo"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Vendedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   8
         Left            =   150
         TabIndex        =   28
         Top             =   750
         Width           =   1740
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Operador de Caixa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   7
         Left            =   135
         TabIndex        =   27
         Top             =   285
         Width           =   1740
      End
   End
   Begin MSAdodcLib.Adodc adoLojas 
      Height          =   330
      Left            =   120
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
      RecordSource    =   "select * from Lojas"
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
   Begin MSMask.MaskEdBox Data 
      Height          =   300
      Left            =   1440
      TabIndex        =   5
      Top             =   3045
      Width           =   1020
      _ExtentX        =   1799
      _ExtentY        =   529
      _Version        =   393216
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "E-mail:"
      Height          =   195
      Index           =   14
      Left            =   2730
      TabIndex        =   33
      Top             =   3120
      Width           =   465
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Data de Nasc:"
      Height          =   195
      Index           =   13
      Left            =   180
      TabIndex        =   32
      Top             =   3120
      Width           =   1035
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Loja de Atuação:"
      Height          =   195
      Index           =   12
      Left            =   180
      TabIndex        =   31
      Top             =   3855
      Width           =   1215
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "Confirme:"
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
      Index           =   6
      Left            =   3420
      TabIndex        =   24
      Top             =   4312
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Departamento:"
      Height          =   195
      Index           =   5
      Left            =   180
      TabIndex        =   23
      Top             =   2715
      Width           =   1050
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Senha:"
      Height          =   195
      Index           =   4
      Left            =   180
      TabIndex        =   22
      Top             =   4290
      Width           =   510
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Motivo:"
      Height          =   195
      Index           =   3
      Left            =   2640
      TabIndex        =   21
      Top             =   3480
      Width           =   555
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Bloqueio:"
      Height          =   195
      Index           =   2
      Left            =   180
      TabIndex        =   20
      Top             =   3480
      Width           =   660
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Nome:"
      Height          =   195
      Index           =   1
      Left            =   180
      TabIndex        =   19
      Top             =   2310
      Width           =   465
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Sigla:"
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   1
      Top             =   1905
      Width           =   390
   End
End
Attribute VB_Name = "frmusuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nTipoBioMetriaDinnamuS As Integer
Private vVolta As Integer

Private Sub btAlterar_Click()
If Len(Trim(txtFields(4).Text)) > 0 Then
    lblLabels(6).Visible = True
    lblLabels(6) = "Senha Atual"
    txtFields(5).Visible = True
    txtFields(6).Visible = False
    txtFields(5).SetFocus
End If
End Sub

Private Sub btVendedor_Click()
On Error GoTo Erro
    vVolta = 1
    frmvendedor.Show 1
    vendedor.Refresh
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbLojas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If txtFields(4).Enabled = True Then
            txtFields(4).SetFocus
       Else
            cmdUpdate.SetFocus
       End If
    End If
    KeyAscii = 0
End Sub

Private Sub cbLojas_LostFocus()
        txtFields(8) = cbLojas.BoundText
End Sub

Private Sub chkAtivarLimite_Click()
On Error GoTo sdkjskj
If chkAtivarLimite.Value = 0 Then
   txtLimiteMaximo.Enabled = False
Else
    txtLimiteMaximo.Enabled = True
End If
Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub chkAtivarLimite_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtLimiteMaximo.SetFocus
End Sub

Private Sub chkExpirar_Click()
On Error GoTo skdjskj

If chkExpirar.Value = 0 Or chkExpirar.Value = 2 Then
   txtDias.Enabled = False
   lblEm.Enabled = False
   lblDias.Enabled = False
Else
   txtDias.Enabled = True
   lblEm.Enabled = True
   lblDias.Enabled = True
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub chkFields_Click(Index As Integer)
On Error GoTo DKDJDKFJD
If chkFields(0).Value = 0 Then
   codvenda.Enabled = False
   
Else
   codvenda.Enabled = True
   
End If

If chkFields(1).Value = 0 Then
   'chkAtivarLimite.Value = 0
   'FrameLimite.Enabled = False
Else
   'chkAtivarLimite.Value = 1
   'FrameLimite.Enabled = True
End If


    If chkFields(1).Value = 1 And chkFields(3).Enabled = True Then
        chkFields(3).Value = 0
        chkFields(0).Value = 0
        chkFields(3).Enabled = False
        chkFields(0).Enabled = False
        frmOperadorCaixa.Enabled = False
    ElseIf chkFields(1).Value = 0 And chkFields(3).Enabled = False Then
        chkFields(3).Enabled = True
        frmOperadorCaixa.Enabled = True
        chkFields(0).Enabled = True
        chkFields(0).Value = 0
        chkFields(3).Value = 0
    End If

Exit Sub
DKDJDKFJD:
MsgBox Err.Description
Resume Next
End Sub

Private Sub chkFields_GotFocus(Index As Integer)
chkFields(Index).BackColor = &H80FFFF
End Sub

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(3).SetFocus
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

Private Sub chkFields_LostFocus(Index As Integer)
chkFields(Index).BackColor = &H8000000F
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

Private Sub cmdBiometria_Click()
On Error GoTo kdjskdj

With datPrimaryRs.Recordset
     If .AbsolutePosition > 0 Then
        Bio_CapturarDigital !Codigo
        txtCodigo_Change
     End If
End With



Exit Sub
kdjskdj:
MsgBox Err.Description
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

Private Sub Data_GotFocus()
Data.Mask = "99/99/99"
End Sub

Private Sub Data_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtFields(7).SetFocus
    End If
End Sub

Private Sub Data_LostFocus()
Data.Mask = ""
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Erro
    Dim i As Integer
    
If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    If IsNull(datPrimaryRs.Recordset!Senha) = True Or Len(Trim(datPrimaryRs.Recordset!Loja_trabalho)) <= 0 Then
        txtFields(4).Text = ""
        txtFields(4).Enabled = True
    Else
        txtFields(4).Enabled = False
    End If
    If IsNull(datPrimaryRs.Recordset!Acesso_Sistema) = True Then
        chkFields(3).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!bloqueio) = True Then
        chkFields(2).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!caixa) = True Then
        chkFields(0).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!Gerente) = True Then
        chkFields(1).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!Acesso_Caixa) = True Then
        chkFields(4).Value = 0
    End If
    If Not IsNull(datPrimaryRs.Recordset!nascimento) Then
        Data.Mask = ""
        Data.Text = datPrimaryRs.Recordset!nascimento
    Else
        Data.Text = "  /  /  "
    End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
If vVolta = 1 Then
    If codvenda.Enabled = True Then
        codvenda.SetFocus
    Else
        btVendedor.SetFocus
    End If
    Exit Sub
Else

    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
   
    
    
    
    
    nRet = 1
    
 
   
   Inicializa_UI
    
    
    cmdAdd.SetFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
    If Not Iniciar_DaoCadastro() Then
       MsgBox "Não conseguiu estabelece comunicação com o servidor", vbExclamation
       Unload Me
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
  
  Fechar_DaoCadastro
  
End Sub
Function Inicializa_UI() As Boolean
On Error GoTo skdjskj

If Not Inicializa_UI_CbLojas Then Exit Function

Inicializa_UI = True

Exit Function
skdjskj:
MsgBox Err.Description


End Function
Function Inicializa_UI_CbLojas() As Boolean
On Error GoTo skdjskj

'cbLojas.DataField = "Loja_Trabalho"
'Set cbLojas.DataSource = datPrimaryRs.Recordset
cbLojas.BoundColumn = "Codigo"
cbLojas.ListField = "Nome"
Set cbLojas.RowSource = get_DaoCadastro.GerarResultSet("select 0 Codigo,'TODAS AS LOJAS' Nome union select codigo,nome from lojas ")



Inicializa_UI_CbLojas = True

Exit Function
skdjskj:
MsgBox Err.Description


End Function


Private Sub cmdAdd_Click()
On Error GoTo AddErr
   With datPrimaryRs.Recordset
                 .AddNew
                 !Codigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "usuario")
                 txtFields(0).SetFocus
                 lblLabels(6) = "Confirme"
                 .Update
            End With
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
     With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    nRet = MsgBox("Confirma exclusão do usuário ?", vbYesNo, "Cadastro de usuários")
                    If nRet = 6 Then
                      .Delete
                       
                    End If
                 End If
            End With
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
   With datPrimaryRs.Recordset
                 If .AbsolutePosition > 0 Then
                     If Len(Trim(codvenda)) > 0 Then
                        With vendedor.Recordset
                             If .RecordCount > 0 Then
                                .MoveFirst
                                .Find ("nome='" & codvenda & "'")
                                datPrimaryRs.Recordset!codvenda = !Codigo
                             End If
                        End With
                     End If
                     
                     If Len(Trim(Data.Text)) > 0 And IsDate(Data.Text) Then
                        datPrimaryRs.Recordset!nascimento = Format(Data.Text, "mm/dd/yy")
                     End If
                     datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
                     .MoveNext
                     .MovePrevious
                 End If
            End With
    Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub


Private Sub txtCodigo_Change()
On Error GoTo skdjsk
nTipoBioMetriaDinnamuS = IIf(IsNull(Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario), 0, Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario)
If nTipoBioMetriaDinnamuS <> 0 Then
   Image1.Visible = True
   Line1.Visible = True
   Shape1.Visible = True
   If IsNumeric(txtCodigo) Then
      If get_DaoCadastro.GetObjetoConexao.State = 0 Then
         If Not Iniciar_DaoCadastro() Then
            MsgBox "Não pode iniciar a conexao", vbInformation
            Exit Sub
         End If
      End If
      If Bio_VerificarDigital(txtCodigo) Then
       
         Line1.Visible = False
         Shape1.Visible = False
      End If
   End If
Else
    FraBio.Enabled = False
    cmdBiometria.Enabled = False
    'lblStatusBio.Enabled = False
  
End If

Exit Sub
skdjsk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo skdjskdjk
If Index = 0 Then
    If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
        If IsNull(datPrimaryRs.Recordset!codvenda) = False And datPrimaryRs.Recordset!codvenda <> 0 Then
           codvenda.BoundText = datPrimaryRs.Recordset!codvenda
           codvenda.Enabled = True
        Else
           codvenda.Enabled = False
           codvenda = ""
        End If
    Else
        codvenda.Enabled = False
       codvenda = ""
    End If
ElseIf Index = 8 Then
       If IsNumeric(txtFields(8)) Then
          cbLojas.BoundText = txtFields(8)
       End If
End If
Exit Sub
skdjskdjk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub txtFields_GotFocus(Index As Integer)
        txtFields(Index).BackColor = &HC0FFFF
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            
            If KeyAscii = 13 Then
               If Index >= 0 And Index <= 1 Then
                  txtFields(Index + 1).SetFocus
               ElseIf Index = 2 Then
                      Data.SetFocus
                      Data.SelLength = Len(Data.Text)
               ElseIf Index = 3 Then
                      txtFields(8).SetFocus
               ElseIf Index = 4 Then
                      lblLabels(6).Visible = True
                      lblLabels(6) = "Confirme:"
                      txtFields(6).Visible = True
                      txtFields(5).Visible = False
                      txtFields(6) = ""
                      txtFields(6).SetFocus
               ElseIf Index = 6 Then
                      If Trim(UCase(txtFields(4))) <> Trim(UCase(txtFields(6))) Then
                         MsgBox "Senha não confere", vbExclamation, "Cadastro de usuários"
                         txtFields(6) = ""
                         txtFields(6).SetFocus
                      Else
                         lblLabels(6).Visible = False
                         txtFields(5).Visible = False
                         txtFields(6).Visible = False
                         txtFields(4).Enabled = False
                         cmdUpdate.SetFocus
                      End If
               ElseIf Index = 5 Then
                      If Trim(UCase(datPrimaryRs.Recordset!Senha)) <> Trim(UCase(txtFields(5))) Then
                         MsgBox "Senha Atual não confere. Tente novamente", vbExclamation, "Cadastro de Usuários"
                         txtFields(5).SetFocus
                      Else
                          txtFields(4).Enabled = True
                          txtFields(4) = ""
                          txtFields(4).SetFocus
                          txtFields(5) = ""
                      End If
               ElseIf Index = 7 Then
                      chkFields(2).SetFocus
               Else
                    SendKeys "{tab}"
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
txtFields(Index).BackColor = &H80000005
End Sub

Private Sub txtLimiteMaximo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then cmdUpdate.SetFocus
End Sub
