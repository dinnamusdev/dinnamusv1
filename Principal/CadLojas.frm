VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "comct232.ocx"
Begin VB.Form cadlojas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Lojas - Contas"
   ClientHeight    =   7560
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   9615
   Icon            =   "CadLojas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7560
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab tabPrincipal 
      Height          =   4575
      Left            =   105
      TabIndex        =   89
      Top             =   1905
      Width           =   9345
      _ExtentX        =   16484
      _ExtentY        =   8070
      _Version        =   393216
      Style           =   1
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "CadLojas.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblLabels(9)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblLabels(8)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblLabels(5)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblLabels(7)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblLabels(6)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "lblLabels(4)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblLabels(3)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "lblLabels(2)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "lblLabels(1)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "lblLabels(0)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "lblLabels(40)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "lblLabels(41)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "lblLabels(42)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "lblLabels(43)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "lblLabels(44)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "lblLabels(45)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "lblLabels(46)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "lblLabels(10)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "lblLabels(47)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "lblLabels(26)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "lblLabels(27)"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "lblLabels(29)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "lblLabels(35)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "lblLabels(38)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "MaskEdBox1"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtFields(8)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtFields(7)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtFields(6)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtFields(5)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtFields(4)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "txtFields(3)"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "txtFields(2)"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtFields(1)"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "txtFields(0)"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "txtFields(21)"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "txtFields(22)"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "txtFields(23)"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "txtFields(24)"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "txtFields(25)"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "txtFields(26)"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "txtFields(27)"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "dcRegimeTributario"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "txtFields(9)"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "txtFields(28)"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "txtFields(34)"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "txtFields(35)"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "txtFields(36)"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "txtFields(37)"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "txtFields(38)"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).ControlCount=   49
      TabCaption(1)   =   "Configurações"
      TabPicture(1)   =   "CadLojas.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cmdLimparLogo"
      Tab(1).Control(1)=   "cmdLogo"
      Tab(1).Control(2)=   "Frame11"
      Tab(1).Control(3)=   "dcTipoIdUsuario"
      Tab(1).Control(4)=   "Frame2"
      Tab(1).Control(5)=   "txtFields(10)"
      Tab(1).Control(6)=   "txtFields(11)"
      Tab(1).Control(7)=   "txtFields(13)"
      Tab(1).Control(8)=   "MaskEdBox2"
      Tab(1).Control(9)=   "dcTipoIdVendedor"
      Tab(1).Control(10)=   "imgLogo"
      Tab(1).Control(11)=   "lblLabels(32)"
      Tab(1).Control(12)=   "lblLabels(31)"
      Tab(1).Control(13)=   "lblLabels(11)"
      Tab(1).Control(14)=   "lblLabels(12)"
      Tab(1).Control(15)=   "lblLabels(13)"
      Tab(1).Control(16)=   "lblLabels(19)"
      Tab(1).ControlCount=   17
      TabCaption(2)   =   "Métodos de Trabalho"
      TabPicture(2)   =   "CadLojas.frx":1D32
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "SSTab1"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Impressoras"
      TabPicture(3)   =   "CadLojas.frx":1D4E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "cbModeloComprovante"
      Tab(3).Control(1)=   "cbRelatorios"
      Tab(3).Control(2)=   "cbComprovante"
      Tab(3).Control(3)=   "cbCarne"
      Tab(3).Control(4)=   "cbOrcamento"
      Tab(3).Control(5)=   "cbCotacao"
      Tab(3).Control(6)=   "btCaptura"
      Tab(3).Control(7)=   "txPortaCotacao"
      Tab(3).Control(8)=   "txPortaOrc"
      Tab(3).Control(9)=   "txPortacarne"
      Tab(3).Control(10)=   "txPortaComprov"
      Tab(3).Control(11)=   "txPortaRelatorios"
      Tab(3).Control(12)=   "Label18"
      Tab(3).Control(13)=   "Label9"
      Tab(3).Control(14)=   "Label8"
      Tab(3).Control(15)=   "Label2"
      Tab(3).Control(16)=   "Label3"
      Tab(3).Control(17)=   "Label4"
      Tab(3).Control(18)=   "Label5"
      Tab(3).Control(19)=   "Label6"
      Tab(3).Control(20)=   "Label7"
      Tab(3).Control(21)=   "Label14"
      Tab(3).ControlCount=   22
      TabCaption(4)   =   "Loja Ativa"
      TabPicture(4)   =   "CadLojas.frx":1D6A
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "lsLoas"
      Tab(4).Control(1)=   "dcFilial"
      Tab(4).Control(2)=   "txLojaAtivaAtual"
      Tab(4).Control(3)=   "btAtivaLoja"
      Tab(4).Control(4)=   "Label24"
      Tab(4).Control(5)=   "Label13"
      Tab(4).Control(6)=   "Label11"
      Tab(4).Control(7)=   "Label10"
      Tab(4).Control(8)=   "Label12"
      Tab(4).ControlCount=   9
      Begin VB.TextBox txtFields 
         DataField       =   "ibs_aliquota_municipio"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   38
         Left            =   6720
         TabIndex        =   221
         Top             =   4200
         Width           =   750
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cbs_aliquota"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   37
         Left            =   8490
         TabIndex        =   219
         Top             =   4185
         Width           =   660
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ibs_aliquota_uf"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   36
         Left            =   4755
         TabIndex        =   216
         Top             =   4170
         Width           =   750
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cofins_aliquota"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   35
         Left            =   3105
         TabIndex        =   22
         Top             =   4155
         Width           =   735
      End
      Begin VB.TextBox txtFields 
         DataField       =   "pis_aliquota"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   34
         Left            =   1245
         TabIndex        =   21
         Top             =   4140
         Width           =   825
      End
      Begin VB.CommandButton cmdLimparLogo 
         Caption         =   "Limpar"
         Height          =   300
         Left            =   -66495
         TabIndex        =   202
         Top             =   1755
         Width           =   765
      End
      Begin VB.CommandButton cmdLogo 
         Caption         =   "..."
         Height          =   300
         Left            =   -68280
         TabIndex        =   201
         Top             =   960
         Width           =   360
      End
      Begin VB.Frame Frame11 
         Caption         =   "Servidor de Email"
         Height          =   1005
         Left            =   -74895
         TabIndex        =   196
         Top             =   3480
         Width           =   9165
         Begin VB.CheckBox Check27 
            Caption         =   "Servidor Requer SSL"
            DataField       =   "SMTP_SSL"
            DataSource      =   "dtgrupo"
            Height          =   240
            Left            =   5520
            TabIndex        =   37
            Top             =   705
            Width           =   2610
         End
         Begin VB.CheckBox Check26 
            Caption         =   "Servidor Requer Autenticação"
            DataField       =   "SMTP_Autenticar"
            DataSource      =   "dtgrupo"
            Height          =   240
            Left            =   2955
            TabIndex        =   36
            Top             =   705
            Width           =   2610
         End
         Begin VB.TextBox Text6 
            DataField       =   "SMTP_Password"
            DataSource      =   "dtgrupo"
            Height          =   315
            IMEMode         =   3  'DISABLE
            Left            =   1320
            MaxLength       =   100
            PasswordChar    =   "#"
            TabIndex        =   35
            Top             =   660
            Width           =   1560
         End
         Begin VB.TextBox Text5 
            DataField       =   "SMTP_UserName"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   6960
            MaxLength       =   100
            TabIndex        =   34
            Top             =   300
            Width           =   2115
         End
         Begin VB.TextBox Text4 
            DataField       =   "SMTP_Port"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   5415
            MaxLength       =   5
            TabIndex        =   33
            Top             =   300
            Width           =   795
         End
         Begin VB.TextBox Text3 
            DataField       =   "SMTP_Servidor"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   1320
            MaxLength       =   100
            TabIndex        =   32
            Top             =   285
            Width           =   3105
         End
         Begin VB.Label Label36 
            Caption         =   "Senha"
            Height          =   195
            Left            =   150
            TabIndex        =   200
            Top             =   720
            Width           =   1185
         End
         Begin VB.Label Label35 
            Caption         =   "Usuario"
            Height          =   195
            Left            =   6315
            TabIndex        =   199
            Top             =   360
            Width           =   1185
         End
         Begin VB.Label Label34 
            Caption         =   "Porta SMTP"
            Height          =   195
            Left            =   4470
            TabIndex        =   198
            Top             =   360
            Width           =   1185
         End
         Begin VB.Label Label33 
            Caption         =   "Servidor SMTP"
            Height          =   195
            Left            =   150
            TabIndex        =   197
            Top             =   345
            Width           =   1185
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "im"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   28
         Left            =   1260
         TabIndex        =   18
         Top             =   3540
         Width           =   2190
      End
      Begin VB.TextBox txtFields 
         DataField       =   "IE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   9
         Left            =   3960
         TabIndex        =   16
         Top             =   3090
         Width           =   1740
      End
      Begin MSDataListLib.DataCombo dcRegimeTributario 
         DataField       =   "regimetributario"
         DataSource      =   "dtgrupo"
         Height          =   315
         Left            =   6795
         TabIndex        =   20
         Top             =   3600
         Width           =   2400
         _ExtentX        =   4233
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         BoundColumn     =   "codigo"
         Text            =   ""
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cnae"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   27
         Left            =   4005
         TabIndex        =   19
         Top             =   3585
         Width           =   1740
      End
      Begin VB.TextBox txtFields 
         DataField       =   "IEst"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   26
         Left            =   7170
         TabIndex        =   17
         Top             =   3075
         Width           =   1965
      End
      Begin VB.TextBox txtFields 
         DataField       =   "nomefantasia"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   25
         Left            =   6540
         TabIndex        =   3
         Top             =   765
         Width           =   2610
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cep"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   24
         Left            =   7590
         TabIndex        =   12
         Top             =   2205
         Width           =   1530
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codigocidade"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   23
         Left            =   1260
         TabIndex        =   9
         Top             =   2160
         Width           =   720
      End
      Begin VB.TextBox txtFields 
         DataField       =   "complemento"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   22
         Left            =   6240
         TabIndex        =   8
         Top             =   1695
         Width           =   2880
      End
      Begin VB.TextBox txtFields 
         DataField       =   "numero"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   21
         Left            =   4830
         TabIndex        =   7
         Top             =   1680
         Width           =   795
      End
      Begin MSDataListLib.DataList lsLoas 
         Height          =   2940
         Left            =   -74520
         TabIndex        =   165
         Top             =   840
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   5186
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
      End
      Begin MSDataListLib.DataCombo dcFilial 
         Height          =   315
         Left            =   -74040
         TabIndex        =   163
         Top             =   3840
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.ComboBox cbModeloComprovante 
         Height          =   315
         ItemData        =   "CadLojas.frx":1D86
         Left            =   -69615
         List            =   "CadLojas.frx":1D90
         TabIndex        =   148
         Top             =   3855
         Width           =   2250
      End
      Begin MSDataListLib.DataCombo dcTipoIdUsuario 
         DataField       =   "TipoIdentificacaoUsuario"
         DataSource      =   "dtgrupo"
         Height          =   315
         Left            =   -72615
         TabIndex        =   27
         Top             =   1320
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BoundColumn     =   "Codigo"
         Text            =   ""
      End
      Begin VB.ComboBox cbRelatorios 
         Height          =   315
         Left            =   -72240
         TabIndex        =   88
         Text            =   "cbRelatorios"
         Top             =   3465
         Width           =   2355
      End
      Begin VB.ComboBox cbComprovante 
         Height          =   315
         Left            =   -72240
         TabIndex        =   87
         Text            =   "cbComprovante"
         Top             =   2865
         Width           =   2355
      End
      Begin VB.ComboBox cbCarne 
         Height          =   315
         Left            =   -72240
         TabIndex        =   86
         Text            =   "cbCarne"
         Top             =   2280
         Width           =   2355
      End
      Begin VB.ComboBox cbOrcamento 
         Height          =   315
         Left            =   -72240
         TabIndex        =   85
         Text            =   "cbOrcamento"
         Top             =   1680
         Width           =   2355
      End
      Begin VB.ComboBox cbCotacao 
         Height          =   315
         Left            =   -72240
         TabIndex        =   84
         Text            =   "cbCotacao"
         Top             =   1080
         Width           =   2355
      End
      Begin VB.TextBox txLojaAtivaAtual 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -70320
         Locked          =   -1  'True
         TabIndex        =   81
         Top             =   1320
         Width           =   4095
      End
      Begin VB.CommandButton btAtivaLoja 
         Caption         =   "&Ativar Loja"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69300
         TabIndex        =   80
         Top             =   3765
         Width           =   2055
      End
      Begin VB.CommandButton btCaptura 
         Caption         =   "Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -67245
         TabIndex        =   76
         Top             =   3855
         Width           =   945
      End
      Begin VB.TextBox txPortaCotacao 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   73
         Top             =   1095
         Width           =   2250
      End
      Begin VB.TextBox txPortaOrc 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   72
         Top             =   1695
         Width           =   2250
      End
      Begin VB.TextBox txPortacarne 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   71
         Top             =   2280
         Width           =   2250
      End
      Begin VB.TextBox txPortaComprov 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   70
         Top             =   2880
         Width           =   2250
      End
      Begin VB.TextBox txPortaRelatorios 
         Height          =   285
         Left            =   -69600
         Locked          =   -1  'True
         TabIndex        =   69
         Top             =   3480
         Width           =   2250
      End
      Begin VB.Frame Frame2 
         Caption         =   "Impressões"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1485
         Left            =   -74880
         TabIndex        =   58
         Top             =   1980
         Width           =   8805
         Begin VB.ComboBox cbTipoCalc 
            DataField       =   "ArredondamentoOuTrucamento"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1DB8
            Left            =   6240
            List            =   "CadLojas.frx":1DC2
            TabIndex        =   193
            Top             =   180
            Width           =   2430
         End
         Begin VB.ComboBox Combo5 
            DataField       =   "PadraoImpressao"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1DE3
            Left            =   4485
            List            =   "CadLojas.frx":1DED
            TabIndex        =   31
            Text            =   "Bobina (Mini-Impressora)"
            Top             =   1080
            Width           =   2895
         End
         Begin VB.TextBox txtFields 
            DataField       =   "mensagem"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   12
            Left            =   1845
            MaxLength       =   100
            TabIndex        =   29
            Top             =   210
            Width           =   2535
         End
         Begin VB.ComboBox Combo3 
            DataField       =   "campoimpressonota"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1E15
            Left            =   4485
            List            =   "CadLojas.frx":1E25
            TabIndex        =   30
            Text            =   "Combo3"
            Top             =   675
            Width           =   2880
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "ECF Tipo Calculo Total"
            Height          =   195
            Index           =   49
            Left            =   4500
            TabIndex        =   194
            Top             =   270
            Width           =   1635
         End
         Begin VB.Label lblLabels 
            Caption         =   "Padrão de Impressão nas telas de Venda e Conrole de Caixa:"
            Height          =   195
            Index           =   23
            Left            =   90
            TabIndex        =   61
            Top             =   1080
            Width           =   4335
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Mensagem ECF"
            Height          =   195
            Index           =   18
            Left            =   120
            TabIndex        =   60
            Top             =   255
            Width           =   1125
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Identificador do Produto Impresso no Comprovante"
            Height          =   195
            Index           =   20
            Left            =   75
            TabIndex        =   59
            Top             =   720
            Width           =   3585
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "TIPO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   10
         Left            =   -73065
         TabIndex        =   24
         Top             =   615
         Width           =   645
      End
      Begin VB.TextBox txtFields 
         DataField       =   "INCIDENCIA"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   11
         Left            =   -70755
         TabIndex        =   25
         Top             =   630
         Width           =   645
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00E0E0E0&
         DataField       =   "caminhologo"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   13
         Left            =   -73545
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   26
         Top             =   975
         Width           =   5250
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Codigo"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   0
         Left            =   1275
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   675
         Width           =   660
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Nome"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   2
         Top             =   720
         Width           =   2790
      End
      Begin VB.TextBox txtFields 
         DataField       =   "adm"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   2
         Left            =   1275
         TabIndex        =   4
         Top             =   1170
         Width           =   4620
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ENDERECO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   3
         Left            =   1260
         TabIndex        =   6
         Top             =   1665
         Width           =   3030
      End
      Begin VB.TextBox txtFields 
         DataField       =   "BAIRRO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   4
         Left            =   5415
         TabIndex        =   11
         Top             =   2190
         Width           =   1635
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CIDADE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   5
         Left            =   1995
         TabIndex        =   10
         Top             =   2175
         Width           =   2820
      End
      Begin VB.TextBox txtFields 
         DataField       =   "ESTADO"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   6
         Left            =   1260
         TabIndex        =   13
         Top             =   2625
         Width           =   2955
      End
      Begin VB.TextBox txtFields 
         DataField       =   "FONE"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   7
         Left            =   5415
         TabIndex        =   14
         Top             =   2670
         Width           =   2220
      End
      Begin VB.TextBox txtFields 
         DataField       =   "CNPJ"
         DataSource      =   "dtgrupo"
         Height          =   285
         Index           =   8
         Left            =   1260
         TabIndex        =   15
         Top             =   3075
         Width           =   2250
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "Data"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   7770
         TabIndex        =   5
         Top             =   1170
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "JUROS"
         DataSource      =   "dtgrupo"
         Height          =   285
         Left            =   -74790
         TabIndex        =   23
         Top             =   615
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   4020
         Left            =   -74850
         TabIndex        =   90
         Top             =   405
         Width           =   9030
         _ExtentX        =   15928
         _ExtentY        =   7091
         _Version        =   393216
         Style           =   1
         Tabs            =   8
         Tab             =   2
         TabsPerRow      =   8
         TabHeight       =   520
         TabCaption(0)   =   "Vendas"
         TabPicture(0)   =   "CadLojas.frx":1E74
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "TreeOpcoes1"
         Tab(0).Control(1)=   "Frame4"
         Tab(0).Control(2)=   "DataCombo1"
         Tab(0).Control(3)=   "lblLabels(24)"
         Tab(0).ControlCount=   4
         TabCaption(1)   =   "Check-Out"
         TabPicture(1)   =   "CadLojas.frx":1E90
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame8"
         Tab(1).Control(1)=   "dcTabelaPrecoPadrao"
         Tab(1).Control(2)=   "lblLabels(14)"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "Cotação/Orçamento/Venda"
         TabPicture(2)   =   "CadLojas.frx":1EAC
         Tab(2).ControlEnabled=   -1  'True
         Tab(2).Control(0)=   "lblLabels(21)"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).Control(1)=   "Label15"
         Tab(2).Control(1).Enabled=   0   'False
         Tab(2).Control(2)=   "Label16"
         Tab(2).Control(2).Enabled=   0   'False
         Tab(2).Control(3)=   "Label17"
         Tab(2).Control(3).Enabled=   0   'False
         Tab(2).Control(4)=   "lblLabels(17)"
         Tab(2).Control(4).Enabled=   0   'False
         Tab(2).Control(5)=   "lblLabels(22)"
         Tab(2).Control(5).Enabled=   0   'False
         Tab(2).Control(6)=   "lblLabels(25)"
         Tab(2).Control(6).Enabled=   0   'False
         Tab(2).Control(7)=   "lblLabels(30)"
         Tab(2).Control(7).Enabled=   0   'False
         Tab(2).Control(8)=   "lblLabels(33)"
         Tab(2).Control(8).Enabled=   0   'False
         Tab(2).Control(9)=   "lblLabels(37)"
         Tab(2).Control(9).Enabled=   0   'False
         Tab(2).Control(10)=   "lblLabels(50)"
         Tab(2).Control(10).Enabled=   0   'False
         Tab(2).Control(11)=   "lblLabels(51)"
         Tab(2).Control(11).Enabled=   0   'False
         Tab(2).Control(12)=   "dcTipoReset"
         Tab(2).Control(12).Enabled=   0   'False
         Tab(2).Control(13)=   "Frame7"
         Tab(2).Control(13).Enabled=   0   'False
         Tab(2).Control(14)=   "Frame6"
         Tab(2).Control(14).Enabled=   0   'False
         Tab(2).Control(15)=   "txtFields(15)"
         Tab(2).Control(15).Enabled=   0   'False
         Tab(2).Control(16)=   "txtComprovanteCotacao"
         Tab(2).Control(16).Enabled=   0   'False
         Tab(2).Control(17)=   "txtComprovanteOrc"
         Tab(2).Control(17).Enabled=   0   'False
         Tab(2).Control(18)=   "txtComprovanteVda"
         Tab(2).Control(18).Enabled=   0   'False
         Tab(2).Control(19)=   "cmdProcurarArquivoCotacao"
         Tab(2).Control(19).Enabled=   0   'False
         Tab(2).Control(20)=   "cmdProcurarArquivoOrc"
         Tab(2).Control(20).Enabled=   0   'False
         Tab(2).Control(21)=   "cmdProcuraComprovanteVda"
         Tab(2).Control(21).Enabled=   0   'False
         Tab(2).Control(22)=   "txtFields(14)"
         Tab(2).Control(22).Enabled=   0   'False
         Tab(2).Control(23)=   "txtFields(16)"
         Tab(2).Control(23).Enabled=   0   'False
         Tab(2).Control(24)=   "cbUltimoCamposGrid"
         Tab(2).Control(24).Enabled=   0   'False
         Tab(2).Control(25)=   "txtFields(17)"
         Tab(2).Control(25).Enabled=   0   'False
         Tab(2).Control(26)=   "txtFields(20)"
         Tab(2).Control(26).Enabled=   0   'False
         Tab(2).Control(27)=   "Combo4"
         Tab(2).Control(27).Enabled=   0   'False
         Tab(2).Control(28)=   "txtFields(33)"
         Tab(2).Control(28).Enabled=   0   'False
         Tab(2).Control(29)=   "cmdConfigurarGrid"
         Tab(2).Control(29).Enabled=   0   'False
         Tab(2).ControlCount=   30
         TabCaption(3)   =   "Multi-Loja"
         TabPicture(3)   =   "CadLojas.frx":1EC8
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "cmdGerarArquivoFilial"
         Tab(3).Control(1)=   "Frame5"
         Tab(3).Control(2)=   "dcFilialPadrao"
         Tab(3).Control(3)=   "dcLojaFilial"
         Tab(3).Control(4)=   "lblLabels(36)"
         Tab(3).Control(5)=   "lblLabels(34)"
         Tab(3).ControlCount=   6
         TabCaption(4)   =   "Estoque"
         TabPicture(4)   =   "CadLojas.frx":1EE4
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Frame3"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Cartão Fidelidade"
         TabPicture(5)   =   "CadLojas.frx":1F00
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "Frame9"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "NFE"
         TabPicture(6)   =   "CadLojas.frx":1F1C
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "Frame10"
         Tab(6).ControlCount=   1
         TabCaption(7)   =   "TEF"
         TabPicture(7)   =   "CadLojas.frx":1F38
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "Command1"
         Tab(7).Control(1)=   "txtPastaResp"
         Tab(7).Control(2)=   "cmdPasta"
         Tab(7).Control(3)=   "txtPastaReq"
         Tab(7).Control(4)=   "Text2"
         Tab(7).Control(5)=   "Label39"
         Tab(7).Control(6)=   "Label38"
         Tab(7).Control(7)=   "lblLabels(48)"
         Tab(7).ControlCount=   8
         Begin VB.CommandButton cmdConfigurarGrid 
            Caption         =   "Configurar Grid (Cotação/Orçamento/Venda)"
            Height          =   390
            Left            =   105
            TabIndex        =   125
            Top             =   3570
            Width           =   3825
         End
         Begin MSComctlLib.TreeView TreeOpcoes1 
            Height          =   2505
            Left            =   -74910
            TabIndex        =   213
            Top             =   480
            Width           =   8865
            _ExtentX        =   15637
            _ExtentY        =   4419
            _Version        =   393217
            LabelEdit       =   1
            LineStyle       =   1
            Style           =   7
            ImageList       =   "ImageList1"
            Appearance      =   1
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
         Begin VB.CommandButton Command1 
            Appearance      =   0  'Flat
            Caption         =   "..."
            Height          =   315
            Left            =   -67500
            TabIndex        =   212
            Top             =   1365
            Width           =   660
         End
         Begin VB.TextBox txtPastaResp 
            BackColor       =   &H00FFFFFF&
            DataField       =   "tef_pasta_resp"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   -70725
            TabIndex        =   210
            Text            =   "C:\TEF_DIAL\RESP"
            Top             =   1365
            Width           =   3270
         End
         Begin VB.CommandButton cmdPasta 
            Appearance      =   0  'Flat
            Caption         =   "..."
            Height          =   315
            Left            =   -71460
            TabIndex        =   209
            Top             =   1320
            Width           =   660
         End
         Begin VB.TextBox txtPastaReq 
            BackColor       =   &H00FFFFFF&
            DataField       =   "tef_pasta_req"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   -74685
            TabIndex        =   208
            Text            =   "C:\TEF_DIAL\REQ"
            Top             =   1320
            Width           =   3270
         End
         Begin VB.TextBox Text2 
            DataField       =   "tipotef"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   -72300
            TabIndex        =   204
            Text            =   "1"
            Top             =   615
            Width           =   645
         End
         Begin VB.TextBox txtFields 
            DataField       =   "QTMAXIMA"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   33
            Left            =   2220
            TabIndex        =   120
            Top             =   2565
            Width           =   645
         End
         Begin VB.ComboBox Combo4 
            DataField       =   "ArredondamentoOuTrucamento"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1F54
            Left            =   5370
            List            =   "CadLojas.frx":1F5E
            Style           =   2  'Dropdown List
            TabIndex        =   121
            Top             =   2475
            Width           =   3585
         End
         Begin VB.Frame Frame10 
            Caption         =   "Configuração NFE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3315
            Left            =   -74760
            TabIndex        =   175
            Top             =   510
            Width           =   8490
            Begin VB.CommandButton cmdAlterarSeq 
               Caption         =   "Alterar Sequencia"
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
               Left            =   3495
               TabIndex        =   190
               Top             =   2715
               Width           =   1650
            End
            Begin VB.TextBox txtFields 
               BackColor       =   &H00E0E0E0&
               DataField       =   "nfe_numeronota"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   32
               Left            =   2070
               Locked          =   -1  'True
               TabIndex        =   188
               Top             =   2745
               Width           =   1395
            End
            Begin VB.TextBox txtFields 
               DataField       =   "nfe_serie"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   31
               Left            =   2085
               TabIndex        =   186
               Text            =   "55"
               Top             =   2400
               Width           =   840
            End
            Begin VB.TextBox txtFields 
               DataField       =   "nfe_modelo"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   30
               Left            =   2085
               TabIndex        =   185
               Text            =   "1"
               Top             =   2055
               Width           =   840
            End
            Begin VB.TextBox txtFields 
               DataField       =   "nfe_natureza_op"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   29
               Left            =   2085
               TabIndex        =   183
               Text            =   "VENDA DENTRO DO ESTADO"
               Top             =   1635
               Width           =   2580
            End
            Begin MSDataListLib.DataCombo cbAmbiente 
               DataField       =   "nfe_ambiente"
               DataSource      =   "dtgrupo"
               Height          =   315
               Left            =   2100
               TabIndex        =   177
               Top             =   345
               Width           =   2025
               _ExtentX        =   3572
               _ExtentY        =   556
               _Version        =   393216
               ListField       =   "Nome"
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbUFFG 
               DataField       =   "nfe_uf"
               DataSource      =   "dtgrupo"
               Height          =   315
               Left            =   2085
               TabIndex        =   178
               Top             =   765
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               ListField       =   "Nome"
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbMunicipioFatoGerador 
               DataField       =   "nfe_municipio_fg"
               DataSource      =   "dtgrupo"
               Height          =   315
               Left            =   2085
               TabIndex        =   180
               Top             =   1185
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               ListField       =   "Nome"
               BoundColumn     =   "Codigo"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbVersaoLayOut 
               DataField       =   "nfe_versaoLayout"
               DataSource      =   "dtgrupo"
               Height          =   315
               Left            =   5820
               TabIndex        =   191
               Top             =   375
               Width           =   2025
               _ExtentX        =   3572
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               ListField       =   "Nome"
               BoundColumn     =   "IdLayOut"
               Text            =   ""
            End
            Begin VB.Label Label32 
               Caption         =   "Versão do LayOut"
               Height          =   240
               Left            =   4410
               TabIndex        =   192
               Top             =   420
               Width           =   1515
            End
            Begin VB.Label Label31 
               Caption         =   "Numero Nota Fiscal"
               Height          =   240
               Left            =   240
               TabIndex        =   189
               Top             =   2820
               Width           =   1800
            End
            Begin VB.Label Label30 
               Caption         =   "Serie"
               Height          =   240
               Left            =   255
               TabIndex        =   187
               Top             =   2475
               Width           =   1800
            End
            Begin VB.Label Label29 
               Caption         =   "Modelo"
               Height          =   240
               Left            =   255
               TabIndex        =   184
               Top             =   2130
               Width           =   1800
            End
            Begin VB.Label Label28 
               Caption         =   "Natureza de Operação"
               Height          =   240
               Left            =   255
               TabIndex        =   182
               Top             =   1710
               Width           =   1800
            End
            Begin VB.Label Label27 
               Caption         =   "Municipo Fato Gerador"
               Height          =   240
               Left            =   255
               TabIndex        =   181
               Top             =   1245
               Width           =   1800
            End
            Begin VB.Label Label26 
               Caption         =   "UF Fato Gerador"
               Height          =   240
               Left            =   255
               TabIndex        =   179
               Top             =   840
               Width           =   1515
            End
            Begin VB.Label Label25 
               Caption         =   "Tipo de Ambiente"
               Height          =   240
               Left            =   255
               TabIndex        =   176
               Top             =   420
               Width           =   1515
            End
         End
         Begin VB.CommandButton cmdGerarArquivoFilial 
            Caption         =   "Gerar Arq. Filial"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   870
            Left            =   -71625
            TabIndex        =   162
            Top             =   2955
            Width           =   1995
         End
         Begin VB.TextBox txtFields 
            DataField       =   "tamanhocodigocliente"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   20
            Left            =   1875
            TabIndex        =   113
            Top             =   1050
            Width           =   645
         End
         Begin VB.Frame Frame9 
            Caption         =   "Configuração do Pontuação"
            Height          =   3375
            Left            =   -74910
            TabIndex        =   154
            Top             =   450
            Width           =   8805
            Begin VB.TextBox txtFields 
               DataField       =   "limitebonus"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   19
               Left            =   5160
               TabIndex        =   157
               Top             =   375
               Width           =   645
            End
            Begin VB.TextBox txtFields 
               DataField       =   "percentualbonus"
               DataSource      =   "dtgrupo"
               Height          =   285
               Index           =   18
               Left            =   2265
               TabIndex        =   156
               Top             =   375
               Width           =   645
            End
            Begin VB.Label Label23 
               Caption         =   "Limite para acúmulo do bonus"
               Height          =   300
               Left            =   2970
               TabIndex        =   158
               Top             =   420
               Width           =   2205
            End
            Begin VB.Label Label22 
               Caption         =   "Percentual Para Acumular"
               Height          =   300
               Left            =   285
               TabIndex        =   155
               Top             =   420
               Width           =   2205
            End
         End
         Begin VB.Frame Frame8 
            Caption         =   "Configuração Balança"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2190
            Left            =   -74805
            TabIndex        =   150
            Top             =   1500
            Width           =   3555
            Begin VB.ComboBox Combo1 
               DataField       =   "Balanca_posicaozeros"
               DataSource      =   "dtgrupo"
               Height          =   315
               ItemData        =   "CadLojas.frx":1F7F
               Left            =   2265
               List            =   "CadLojas.frx":1F89
               TabIndex        =   95
               Top             =   1665
               Width           =   1155
            End
            Begin VB.ComboBox Combo2 
               DataField       =   "Balanca_Qt_Peso"
               DataSource      =   "dtgrupo"
               Height          =   315
               ItemData        =   "CadLojas.frx":1FA0
               Left            =   2280
               List            =   "CadLojas.frx":1FAA
               TabIndex        =   94
               Top             =   1140
               Width           =   1155
            End
            Begin VB.TextBox Text1 
               DataField       =   "Balanca_qtdigitoscodigo"
               DataSource      =   "dtgrupo"
               Height          =   300
               Left            =   2715
               TabIndex        =   93
               Top             =   465
               Width           =   690
            End
            Begin VB.Label Label20 
               Caption         =   "Posição do Código"
               Height          =   255
               Left            =   90
               TabIndex        =   153
               Top             =   1695
               Width           =   2145
            End
            Begin VB.Label Label21 
               Caption         =   "Imprimir no Codigo de Barra"
               Height          =   255
               Left            =   105
               TabIndex        =   152
               Top             =   1170
               Width           =   2010
            End
            Begin VB.Label Label19 
               Caption         =   "Tam Código Produto - EAN13(1-6)"
               Height          =   255
               Left            =   90
               TabIndex        =   151
               Top             =   525
               Width           =   2550
            End
         End
         Begin VB.TextBox txtFields 
            DataField       =   "TipoResetSequencialVenda"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   17
            Left            =   2550
            TabIndex        =   118
            Top             =   2205
            Width           =   330
         End
         Begin VB.ComboBox cbUltimoCamposGrid 
            DataField       =   "UltimoCampoGridCotOrcVenda"
            DataSource      =   "dtgrupo"
            Height          =   315
            ItemData        =   "CadLojas.frx":1FBB
            Left            =   2550
            List            =   "CadLojas.frx":1FCE
            Style           =   2  'Dropdown List
            TabIndex        =   117
            Top             =   1740
            Width           =   2370
         End
         Begin VB.TextBox txtFields 
            DataField       =   "arredondamento_desc"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   16
            Left            =   4545
            TabIndex        =   116
            Top             =   1395
            Width           =   375
         End
         Begin VB.TextBox txtFields 
            DataField       =   "NumeroMaximoItensOrcamento"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   14
            Left            =   1875
            TabIndex        =   115
            Top             =   1365
            Width           =   645
         End
         Begin VB.CommandButton cmdProcuraComprovanteVda 
            Caption         =   "..."
            Height          =   285
            Left            =   8430
            TabIndex        =   138
            Top             =   3180
            Width           =   420
         End
         Begin VB.CommandButton cmdProcurarArquivoOrc 
            Caption         =   "..."
            Height          =   285
            Left            =   5295
            TabIndex        =   137
            Top             =   3180
            Width           =   420
         End
         Begin VB.CommandButton cmdProcurarArquivoCotacao 
            Caption         =   "..."
            Height          =   285
            Left            =   2310
            TabIndex        =   136
            Top             =   3180
            Width           =   420
         End
         Begin VB.TextBox txtComprovanteVda 
            DataField       =   "ArquivoComprovanteVenda"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   5745
            TabIndex        =   124
            Top             =   3180
            Width           =   2700
         End
         Begin VB.TextBox txtComprovanteOrc 
            DataField       =   "ArquivoComprovanteOrcamento"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   2760
            TabIndex        =   123
            Top             =   3180
            Width           =   2505
         End
         Begin VB.TextBox txtComprovanteCotacao 
            DataField       =   "ArquivoComprovanteCotacao"
            DataSource      =   "dtgrupo"
            Height          =   285
            Left            =   90
            TabIndex        =   122
            Top             =   3180
            Width           =   2220
         End
         Begin VB.TextBox txtFields 
            DataField       =   "descontomaximo"
            DataSource      =   "dtgrupo"
            Height          =   285
            Index           =   15
            Left            =   4170
            TabIndex        =   114
            Top             =   1035
            Width           =   645
         End
         Begin VB.Frame Frame5 
            Caption         =   "Cadastro de Locais de Estoque"
            Height          =   1890
            Left            =   -74325
            TabIndex        =   106
            Top             =   990
            Width           =   7230
            Begin VB.CommandButton Command2 
               Caption         =   "&Remover Local"
               Height          =   330
               Left            =   5865
               TabIndex        =   109
               Top             =   1050
               Width           =   1260
            End
            Begin VB.CommandButton cmdNovaFilial 
               Caption         =   "N&ova Local"
               Height          =   330
               Left            =   5865
               TabIndex        =   108
               Top             =   555
               Width           =   1260
            End
            Begin MSDataGridLib.DataGrid dbgFiliais 
               Bindings        =   "CadLojas.frx":1FFE
               Height          =   1410
               Left            =   285
               TabIndex        =   107
               Top             =   285
               Width           =   5535
               _ExtentX        =   9763
               _ExtentY        =   2487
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
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   "CodigoFilial"
                  Caption         =   "Cód. Local Est."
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
                  DataField       =   "NomeFilial"
                  Caption         =   "Nome Loc. Estoque"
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
                     ColumnWidth     =   3314,835
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Preço Utilizado no Registro de Compra"
            Height          =   975
            Left            =   -72780
            TabIndex        =   100
            Top             =   750
            Width           =   3855
            Begin VB.OptionButton Opt2 
               Caption         =   "Venda"
               Height          =   195
               Index           =   2
               Left            =   2670
               TabIndex        =   105
               Top             =   435
               Width           =   1035
            End
            Begin VB.OptionButton Opt2 
               Caption         =   "Custo"
               Height          =   195
               Index           =   1
               Left            =   1395
               TabIndex        =   104
               Top             =   435
               Width           =   1035
            End
            Begin VB.OptionButton Opt2 
               Caption         =   "Compra"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   102
               Top             =   435
               Width           =   1035
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Iniciar as telas de Vendas em:"
            Height          =   975
            Left            =   -70140
            TabIndex        =   97
            Top             =   3030
            Width           =   3855
            Begin VB.OptionButton Opt 
               Caption         =   "Código Vendedor"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   99
               Top             =   300
               Width           =   1695
            End
            Begin VB.OptionButton Opt 
               Caption         =   "Grade de produtos"
               Height          =   195
               Index           =   2
               Left            =   1920
               TabIndex        =   101
               Top             =   300
               Width           =   1695
            End
            Begin VB.OptionButton Opt 
               Caption         =   "Consuta de cotações"
               Height          =   195
               Index           =   3
               Left            =   120
               TabIndex        =   103
               Top             =   600
               Width           =   2055
            End
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Bindings        =   "CadLojas.frx":2017
            Height          =   315
            Left            =   -74880
            TabIndex        =   91
            Top             =   3540
            Width           =   4395
            _ExtentX        =   7752
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "nome"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcTabelaPrecoPadrao 
            Bindings        =   "CadLojas.frx":202E
            Height          =   315
            Left            =   -71940
            TabIndex        =   92
            Top             =   1125
            Width           =   3885
            _ExtentX        =   6853
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "descricao"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin VB.Frame Frame6 
            Caption         =   "Reserva "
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
            TabIndex        =   110
            Top             =   345
            Width           =   4725
            Begin VB.CheckBox chkReservarAutomaticamente 
               DataField       =   "ReservaDeCotacaoAutomatica"
               DataSource      =   "dtgrupo"
               Height          =   360
               Left            =   4395
               TabIndex        =   112
               Top             =   225
               Width           =   285
            End
            Begin MSMask.MaskEdBox mskHorasEmReserva 
               DataField       =   "HorasEmReserva"
               DataSource      =   "dtgrupo"
               Height          =   315
               Left            =   2175
               TabIndex        =   111
               Top             =   240
               Width           =   375
               _ExtentX        =   661
               _ExtentY        =   556
               _Version        =   393216
               Format          =   "0"
               PromptChar      =   "_"
            End
            Begin ComCtl2.UpDown UpDown1 
               Height          =   330
               Left            =   2550
               TabIndex        =   127
               Top             =   225
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   582
               _Version        =   327681
               Enabled         =   -1  'True
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Reservar Cot. Auto."
               Height          =   195
               Index           =   16
               Left            =   2910
               TabIndex        =   128
               Top             =   285
               Width           =   1395
            End
            Begin VB.Label lblLabels 
               AutoSize        =   -1  'True
               Caption         =   "Horas em Reserva(Cotação)"
               Height          =   195
               Index           =   15
               Left            =   120
               TabIndex        =   126
               Top             =   285
               Width           =   2130
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Sequência de Busca do Produto"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1560
            Left            =   4935
            TabIndex        =   129
            Top             =   465
            Width           =   4020
            Begin VB.ListBox lstSequenciaBusca 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1260
               ItemData        =   "CadLojas.frx":2047
               Left            =   60
               List            =   "CadLojas.frx":205A
               TabIndex        =   130
               Top             =   180
               Width           =   3615
            End
            Begin ComCtl2.UpDown UDSequencia 
               Height          =   1065
               Left            =   3705
               TabIndex        =   132
               Top             =   285
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   1879
               _Version        =   327681
               Enabled         =   -1  'True
            End
         End
         Begin MSDataListLib.DataCombo dcTipoReset 
            DataField       =   "TipoResetSequencialVenda"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   5370
            TabIndex        =   119
            Top             =   2100
            Width           =   3585
            _ExtentX        =   6324
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            BoundColumn     =   "Codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcFilialPadrao 
            DataField       =   "FilialPadrao"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   -69165
            TabIndex        =   146
            Top             =   420
            Width           =   2790
            _ExtentX        =   4921
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            BoundColumn     =   "Codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcLojaFilial 
            DataField       =   "codigolojamatriz"
            DataSource      =   "dtgrupo"
            Height          =   315
            Left            =   -73725
            TabIndex        =   159
            Top             =   420
            Width           =   2790
            _ExtentX        =   4921
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            BoundColumn     =   ""
            Text            =   ""
         End
         Begin VB.Label Label39 
            Caption         =   "TEF - PASTA RESP"
            Height          =   375
            Left            =   -70770
            TabIndex        =   211
            Top             =   1095
            Width           =   1590
         End
         Begin VB.Label Label38 
            Caption         =   "TEF - PASTA REQ"
            Height          =   375
            Left            =   -74670
            TabIndex        =   207
            Top             =   1050
            Width           =   1590
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "TEF - (1) Discado (2) Dedicado"
            Height          =   195
            Index           =   48
            Left            =   -74625
            TabIndex        =   205
            Top             =   645
            Width           =   2205
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Qtd Maxima Venda:"
            Height          =   195
            Index           =   51
            Left            =   60
            TabIndex        =   203
            Top             =   2655
            Width           =   1395
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Vendas Arredto/Truncto."
            Height          =   195
            Index           =   50
            Left            =   2970
            TabIndex        =   195
            Top             =   2595
            Width           =   1770
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Tam. Cod. Cliente(4-8)"
            Height          =   195
            Index           =   37
            Left            =   105
            TabIndex        =   161
            Top             =   1080
            Width           =   1575
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Loja é Filial de:"
            Height          =   195
            Index           =   36
            Left            =   -74880
            TabIndex        =   160
            Top             =   465
            Width           =   1050
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Local Estoquel Padrão"
            Height          =   195
            Index           =   34
            Left            =   -70830
            TabIndex        =   147
            Top             =   465
            Width           =   1605
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Reiniciar Sequencias de Venda"
            Height          =   195
            Index           =   33
            Left            =   2970
            TabIndex        =   145
            Top             =   2235
            Width           =   2235
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Reinic.Seq(1-Data/2-Manual)"
            Height          =   195
            Index           =   30
            Left            =   75
            TabIndex        =   142
            Top             =   2235
            Width           =   2085
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Ult. campo no grid Orc/Cot/Vda"
            Height          =   195
            Index           =   25
            Left            =   105
            TabIndex        =   141
            Top             =   1785
            Width           =   2265
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Decimais Desc. (0-Trunca)"
            Height          =   195
            Index           =   22
            Left            =   2565
            TabIndex        =   140
            Top             =   1425
            Width           =   1890
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Máximo de Itens Comp."
            Height          =   195
            Index           =   17
            Left            =   105
            TabIndex        =   139
            Top             =   1425
            Width           =   1650
         End
         Begin VB.Label Label17 
            Caption         =   "Comprovante Venda(Bobina)"
            Height          =   210
            Left            =   5730
            TabIndex        =   135
            Top             =   2955
            Width           =   2625
         End
         Begin VB.Label Label16 
            Caption         =   "Comprovante Orçamento(Bobina)"
            Height          =   210
            Left            =   2790
            TabIndex        =   134
            Top             =   2955
            Width           =   3810
         End
         Begin VB.Label Label15 
            Caption         =   "Comprovante Cotação(Bobina)"
            Height          =   195
            Left            =   105
            TabIndex        =   133
            Top             =   2955
            Width           =   2805
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "(%) Desconto Máximo"
            Height          =   165
            Index           =   21
            Left            =   2580
            TabIndex        =   131
            Top             =   1095
            Width           =   1530
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Tabela de Preço P/ Cliente Check-Out"
            Height          =   195
            Index           =   14
            Left            =   -74820
            TabIndex        =   98
            Top             =   1170
            Width           =   3660
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cliente Padrão"
            Height          =   195
            Index           =   24
            Left            =   -74865
            TabIndex        =   96
            Top             =   3315
            Width           =   1035
         End
      End
      Begin MSDataListLib.DataCombo dcTipoIdVendedor 
         DataField       =   "TipoIdentificacaoVendedor"
         DataSource      =   "dtgrupo"
         Height          =   315
         Left            =   -72615
         TabIndex        =   28
         Top             =   1710
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BoundColumn     =   "Codigo"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Aliq IBS Munc"
         Height          =   195
         Index           =   38
         Left            =   5595
         TabIndex        =   222
         Top             =   4200
         Width           =   1005
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Aliquota CBS"
         Height          =   195
         Index           =   35
         Left            =   7545
         TabIndex        =   220
         Top             =   4215
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Aliq IBS UF"
         Height          =   195
         Index           =   29
         Left            =   3885
         TabIndex        =   218
         Top             =   4185
         Width           =   810
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Aliq COFINS"
         Height          =   195
         Index           =   27
         Left            =   2145
         TabIndex        =   215
         Top             =   4185
         Width           =   885
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Aliquota PIS"
         Height          =   195
         Index           =   26
         Left            =   135
         TabIndex        =   214
         Top             =   4140
         Width           =   870
      End
      Begin VB.Image imgLogo 
         BorderStyle     =   1  'Fixed Single
         DataField       =   "logo"
         DataSource      =   "dtgrupo"
         Height          =   1305
         Left            =   -67845
         Stretch         =   -1  'True
         Top             =   420
         Width           =   2115
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "I.Municipal"
         Height          =   195
         Index           =   47
         Left            =   120
         TabIndex        =   174
         Top             =   3600
         Width           =   765
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "I.E."
         Height          =   195
         Index           =   10
         Left            =   3570
         TabIndex        =   173
         Top             =   3135
         Width           =   240
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Regime Trib"
         Height          =   195
         Index           =   46
         Left            =   5790
         TabIndex        =   172
         Top             =   3660
         Width           =   855
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "CNAE"
         Height          =   195
         Index           =   45
         Left            =   3525
         TabIndex        =   171
         Top             =   3630
         Width           =   435
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "I.E.Subs Tributaria"
         Height          =   195
         Index           =   44
         Left            =   5775
         TabIndex        =   170
         Top             =   3120
         Width           =   1305
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Fantasia"
         Height          =   195
         Index           =   43
         Left            =   5820
         TabIndex        =   169
         Top             =   795
         Width           =   600
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cep"
         Height          =   195
         Index           =   42
         Left            =   7110
         TabIndex        =   168
         Top             =   2250
         Width           =   285
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Compl"
         Height          =   195
         Index           =   41
         Left            =   5700
         TabIndex        =   167
         Top             =   1755
         Width           =   435
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Num"
         Height          =   195
         Index           =   40
         Left            =   4395
         TabIndex        =   166
         Top             =   1740
         Width           =   330
      End
      Begin VB.Label Label24 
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
         Height          =   255
         Left            =   -74520
         TabIndex        =   164
         Top             =   3840
         Width           =   855
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo Comprovante( Na Estação) "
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
         Left            =   -74535
         TabIndex        =   149
         Top             =   3900
         Width           =   3720
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Identif. do Vendedor"
         Height          =   195
         Index           =   32
         Left            =   -74760
         TabIndex        =   144
         Top             =   1755
         Width           =   2025
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Identif. do Usuário"
         Height          =   195
         Index           =   31
         Left            =   -74745
         TabIndex        =   143
         Top             =   1365
         Width           =   1875
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackColor       =   &H00DDEEF2&
         BackStyle       =   0  'Transparent
         Caption         =   "O parâmetro 'Loja Ativa' define em qual das lojas cadastrada o DinnamuS inicia o seu trabalho."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   -70290
         TabIndex        =   82
         Top             =   1680
         Width           =   4035
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackColor       =   &H00D1E0E2&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Loja ativa atual:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -70320
         TabIndex        =   78
         Top             =   1035
         Width           =   4095
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Selecione a loja a ser Ativada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -74520
         TabIndex        =   77
         Top             =   555
         Width           =   3855
      End
      Begin VB.Label Label9 
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Impressora:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -72240
         TabIndex        =   75
         Top             =   480
         Width           =   2370
      End
      Begin VB.Label Label8 
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Porta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -69600
         TabIndex        =   74
         Top             =   480
         Width           =   2250
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Módulos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -74640
         TabIndex        =   68
         Top             =   480
         Width           =   2145
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cotação:"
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
         Left            =   -74520
         TabIndex        =   67
         Top             =   1125
         Width           =   945
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento:"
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
         Left            =   -74520
         TabIndex        =   66
         Top             =   1710
         Width           =   1200
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Carnê:"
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
         Left            =   -74520
         TabIndex        =   65
         Top             =   2310
         Width           =   690
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Comprovantes:"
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
         Left            =   -74520
         TabIndex        =   64
         Top             =   2895
         Width           =   1575
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   "Relatórios de Caixa:"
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
         Left            =   -74520
         TabIndex        =   63
         Top             =   3480
         Width           =   2130
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Juros de Atraso"
         Height          =   195
         Index           =   11
         Left            =   -74775
         TabIndex        =   57
         Top             =   390
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Tipo (  1-Valor  2-Percentual )"
         Height          =   195
         Index           =   12
         Left            =   -73560
         TabIndex        =   56
         Top             =   390
         Width           =   2070
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Incidencia (  1-Dia  2-Mês )"
         Height          =   195
         Index           =   13
         Left            =   -71310
         TabIndex        =   55
         Top             =   390
         Width           =   1905
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Caminho Logo"
         Height          =   195
         Index           =   19
         Left            =   -74760
         TabIndex        =   54
         Top             =   1020
         Width           =   1020
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Código da Loja:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   53
         Top             =   690
         Width           =   1110
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Razão Social"
         Height          =   195
         Index           =   1
         Left            =   1980
         TabIndex        =   52
         Top             =   750
         Width           =   945
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Data"
         Height          =   195
         Index           =   2
         Left            =   7320
         TabIndex        =   51
         Top             =   1215
         Width           =   345
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Administrador"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   50
         Top             =   1215
         Width           =   945
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cidade"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   49
         Top             =   2205
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Bairro"
         Height          =   195
         Index           =   6
         Left            =   4935
         TabIndex        =   48
         Top             =   2235
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Endereço"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   47
         Top             =   1680
         Width           =   690
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Estado"
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   46
         Top             =   2670
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Fone"
         Height          =   195
         Index           =   8
         Left            =   4875
         TabIndex        =   45
         Top             =   2715
         Width           =   360
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "CNPJ"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   44
         Top             =   3120
         Width           =   405
      End
      Begin VB.Label Label12 
         BackColor       =   &H00D1E0E2&
         BorderStyle     =   1  'Fixed Single
         Height          =   615
         Left            =   -70380
         TabIndex        =   79
         Top             =   3645
         Width           =   4215
      End
      Begin VB.Label Label14 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3375
         Left            =   -74640
         TabIndex        =   83
         Top             =   840
         Width           =   8685
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadLojas.frx":20A6
      Height          =   1665
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   9315
      _ExtentX        =   16431
      _ExtentY        =   2937
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   15400445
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
         DataField       =   "codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yy"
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
         DataField       =   "adm"
         Caption         =   "Administrador"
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
         DataField       =   "atual"
         Caption         =   "Loja de Operação"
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
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4289,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2115,213
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   1470,047
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtgrupo 
      Height          =   360
      Left            =   615
      Top             =   270
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   635
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   1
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
      RecordSource    =   "select * from lojas"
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
   Begin MSAdodcLib.Adodc lojaAtual 
      Height          =   330
      Left            =   1350
      Top             =   825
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
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   42
      Top             =   6480
      Width           =   9375
      Begin VB.CommandButton btImpressora 
         Caption         =   "&Impressoras"
         Height          =   765
         Left            =   5925
         Picture         =   "CadLojas.frx":20BC
         Style           =   1  'Graphical
         TabIndex        =   62
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   2310
         Picture         =   "CadLojas.frx":30DB
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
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
         Left            =   7740
         Picture         =   "CadLojas.frx":3B4F
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton btLojaAtual 
         Caption         =   "&Ativar Loja"
         Height          =   765
         Left            =   4110
         Picture         =   "CadLojas.frx":4751
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Appearance      =   0  'Flat
         Caption         =   "&Novo - F2"
         Height          =   765
         Left            =   480
         MaskColor       =   &H00000000&
         Picture         =   "CadLojas.frx":5377
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   43
         Top             =   105
         Width           =   9300
      End
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   330
      Left            =   150
      Top             =   405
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
      RecordSource    =   "select codigo,nome  from clientes where codigo is null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   825
      Top             =   510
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
      LockType        =   1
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
      RecordSource    =   "select *, cast(Codigo as varchar(2)) + ' - ' + Nome  as Loja from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc AdoFiliais 
      Height          =   330
      Left            =   1245
      Top             =   945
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
      RecordSource    =   "select *  from filial where codigofilial is null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   24
      ImageHeight     =   24
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CadLojas.frx":5F36
            Key             =   "SIM"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CadLojas.frx":6648
            Key             =   "NAO"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CadLojas.frx":6D5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CadLojas.frx":746C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Aliquota COFINS"
      Height          =   195
      Index           =   28
      Left            =   3465
      TabIndex        =   217
      Top             =   3420
      Width           =   2055
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   495
      Left            =   4170
      TabIndex        =   206
      Top             =   3540
      Width           =   1215
   End
End
Attribute VB_Name = "cadlojas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDaoCadLojas As New DAO_DinnamuS.conexao
Public bIgnoraActiveForm As Boolean
Public prn As Printer
Public vAtivaLoja As Boolean
Public vSetImpressoras As Boolean


Private Sub cbMunicipioFatoGerador_GotFocus()
On Error GoTo skdjskj

If dtgrupo.Recordset.AbsolutePosition > 0 Then
   Dim nCodigoUF As Integer
   Dim nCodigoMunicipio As Long
   nCodigoUF = IIf(Not IsNumeric(cbUFFG.BoundText), 15, cbUFFG.BoundText)
   nCodigoMunicipio = IIf(Not IsNumeric(cbMunicipioFatoGerador.BoundText), 1501402, cbMunicipioFatoGerador.BoundText)
   'If IIf(IsNull(dtgrupo.Recordset.Fields("nfe_uf").Value), 15, dtgrupo.Recordset.Fields("nfe_uf").Value) <> nCodigoUF Then
   '     If nCodigoUF > 0 Then
           Inicializa_UI_Cb_MunicipioFatoGerador nCodigoUF
           If nCodigoMunicipio > 0 Then
              cbMunicipioFatoGerador.BoundText = nCodigoMunicipio
           End If
   '     End If
   'End If
End If


Exit Sub
skdjskj:
MsgBox Err.Description


End Sub


Private Sub Check27_LostFocus()
tabPrincipal.Tab = 2
End Sub

Private Sub cmdAlterarSeq_Click()
On Error GoTo skdjskdj

If VerificaAcesso("ALTSEQNFE", , , "ALTERAR SEQUENCIA NOTA FISCAL ELETRÔNICA") = 1 Then
    Dim cSeq As String
    cSeq = InputBox("Informe a nova sequencia", "Alterar Sequencia NFE", txtFields(32))
    If IsNumeric(cSeq) Then
        
        Dim nSeq As Long
        nSeq = CDbl(cSeq)
        If nSeq > 0 And nSeq <= 999999 Then
            If dDaoCadLojas.GerarResultSet("SELECT  1 From NFE_IDE group by numeronotafiscal having max(isnull(numeronotafiscal,0))>=" & nSeq).RecordCount > 0 Then
                MsgBox "Foi identificado uma nota fiscal com a sequencia superior a sequencia informada", vbExclamation, "Operação Não Realizada"
            Else
            
                dtgrupo.Recordset.Fields("nfe_numeronota").Value = nSeq
                dtgrupo.Recordset.UpdateBatch adAffectAllChapters
                dtgrupo.Recordset.MoveLast
            End If
        Else
            MsgBox "Informe uma sequencia válida [1-999999]", vbExclamation
        End If
    End If
    
    
Else
    MsgBox cMensagemNaoAutorizado, vbExclamation
End If






Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdConfigurarGrid_Click()
bIgnoraActiveForm = True
ConfiguradorLayOut.Show 1
End Sub

Private Sub cmdGerarArquivoFilial_Click()
On Error GoTo ksajdkasjk
With dtgrupo.Recordset
    If Not IsNull(!codigolojamatriz) Then
        If .AbsolutePosition > 0 Then
            frmGerarBaseFilial.nCodigoLoja = .Fields("codigolojamatriz").Value
            frmGerarBaseFilial.nCodigoFilial = .Fields("codigo").Value
            Set frmGerarBaseFilial.dDaoMulti = dDaoCadLojas
            frmGerarBaseFilial.Show 1
        End If
    Else
        MsgBox "A loja não é uma filial", vbExclamation
    End If
End With

Exit Sub
ksajdkasjk:
MsgBox Err.Description
End Sub

Private Sub cmdLimparLogo_Click()
On Error GoTo dsjdksj


 

'imgLogo.

'Dim tmp(1 To 1) As Byte

'dtgrupo.Recordset.Fields("logo").AppendChunk tmp
'dDaoCadLojas.IniciarTransaction
dDaoCadLojas.ExecutaSQL "update lojas set logo=null where codigo=" & dtgrupo.Recordset.Fields("codigo").Value
'dDaoCadLojas.GravarTransacao
'FileToBlob

dtgrupo.Recordset.Fields("caminhologo").Value = ""

cmdUpdate_Click

imgLogo.Picture = LoadPicture()
Exit Sub
dsjdksj:
MsgBox Err.Description
End Sub

Private Sub cmdLogo_Click()
On Error GoTo skdjskdjsk

Dim cCaminhoAtual As String
Dim cArquivo As String
cCaminhoAtual = CurDir

cArquivo = BuscaArquivo(Me, "*.jpg;*.gif", CurDir, "Logo", "*.jpg")
cArquivo = Replace(cArquivo, Chr(0), "")
If Len(Trim(Dir(cArquivo))) <> "" And Len(Trim(cArquivo)) > 0 Then

    Dim cNomeArquivo As String
    
    cNomeArquivo = Dir(cArquivo)
    If UCase(cArquivo) <> UCase(CurDir & "\" & cNomeArquivo) Then
        FileCopy cArquivo, CurDir & "\" & cNomeArquivo
    End If
    
    FileToBlob dtgrupo.Recordset.Fields("logo"), cArquivo
    
    dtgrupo.Recordset.Fields("caminhologo").Value = Dir(cArquivo)
    imgLogo.Picture = LoadPicture(cArquivo)
End If

CurDir cArquivo

Exit Sub
skdjskdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdNovaFilial_Click()
On Error GoTo dkjsdkjsk
bIgnoraActiveForm = True
CadastroFilial.Show 1

AdoFiliais.Refresh


Exit Sub
dkjsdkjsk:
MsgBox Err.Description

End Sub

Private Sub cmdPasta_Click()
On Error GoTo asjakjsk


txtPastaReq = BuscaDiretorioCPU(Me.hWnd, "Localizar Pasta TEF REQ")

Exit Sub
asjakjsk:
MsgBox Err.Description
End Sub

Private Sub cmdProcuraComprovanteVda_Click()
txtComprovanteVda = ProcurarArquivo
End Sub

Private Sub cmdProcurarArquivoCotacao_Click()
txtComprovanteCotacao = ProcurarArquivo
End Sub
Function ProcurarArquivo() As String
On Error GoTo skdjsk

Dim cNomeArquivo As String
cNomeArquivo = BuscaArquivo(Me, "*.rpt", CurDir, "Selecionar Arquivo", "*.rpt")

If Len(Trim(cNomeArquivo)) > 0 Then
   cNomeArquivo = Dir(cNomeArquivo)
End If

ProcurarArquivo = cNomeArquivo

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub cmdProcurarArquivoOrc_Click()
txtComprovanteOrc = ProcurarArquivo
End Sub

Sub AtualizaADODC()
On Error GoTo SKDSJKDSJ
Clientes.RecordSource = "select * from clientes where LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
Clientes.Refresh
AdoTabelas.RecordSource = "select codigo,descricao from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!Codigo
AdoTabelas.Refresh
If dtgrupo.Recordset.AbsolutePosition > 0 Then
    If Not IsNull(dtgrupo.Recordset!TabelaPrecoPadraoClienteCheckOut) Then
    dcTabelaPrecoPadrao.BoundText = dtgrupo.Recordset!TabelaPrecoPadraoClienteCheckOut
    End If
    If Not IsNull(dtgrupo.Recordset!ClientePadrao) Then
        If dtgrupo.Recordset!ClientePadrao > 0 Then
           DataCombo1.BoundText = dtgrupo.Recordset!ClientePadrao
        End If
    End If
End If

Exit Sub
SKDSJKDSJ:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()
txtPastaResp = BuscaDiretorioCPU(Me.hWnd, "Localizar Pasta TEF RESP")
End Sub

Private Sub Command2_Click()
On Error GoTo skjdskjdk
Dim bRetornoFuncao As Boolean
If AdoFiliais.Recordset.AbsolutePosition > 0 Then
   If MsgBox("Confirma a Exclusão da Filial <<" & AdoFiliais.Recordset!NomeFilial & ">> ?" & Repli(vbCrLf, 2) & "ATENÇÃO. Este Procedimento não poderá ser desfeito", vbYesNo + vbInformation, "Exclusão de Filial") = vbYes Then
      Dim flFilial As New Filial
      flFilial.CodigoFilial = AdoFiliais.Recordset!CodigoFilial
      flFilial.CODIGOLOJA = dtgrupo.Recordset!Codigo
      AbrirConexaoUniversal
      bRetornoFuncao = CadastroFilial_ExcluirFilial_ConsultarMovimentoFilial_SQL(flFilial)
      If Not bRetornoFuncao Then
         MsgBox "Foi verificado que existe(m) movimento(s) para esta filial" & Repli(vbCrLf, 2) & "Este Procedimento não poderá ser realizado", vbInformation
      Else
         bRetornoFuncao = CadastroFilial_ExluirFilial_Acao(flFilial)
         If bRetornoFuncao Then
            MsgBox "Filial excluida com sucesso !!!!", vbInformation, "Exclusão OK"
            
         Else
            MsgBox "Não foi possível excluir a FILIAL" & Repli(vbCrLf, 2) & cMensagemContateOSuporte, vbInformation, "Exclusão não realizada"
         End If
      End If
      FechaConexaoUniversal bRetornoFuncao
      If bRetornoFuncao Then AdoFiliais.Refresh
      
      
   End If
End If

Exit Sub
skjdskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox4_Change()

End Sub

Private Sub dcLojaFilial_GotFocus()
On Error GoTo KSJDESKJDK

If dtgrupo.Recordset.AbsolutePosition > 0 Then
   Inicializa_UI_ComboLojaEFilial dtgrupo.Recordset!Codigo
End If


Exit Sub
KSJDESKJDK:
MsgBox Err.Description
End Sub

Private Sub lsLoas_Click()
lsLoas_LostFocus
End Sub

Private Sub lsLoas_LostFocus()
On Error GoTo ksjdskjk

If IsNumeric(lsLoas.BoundText) Then
    Set dcFilial.RowSource = dDaoCadLojas.GerarResultSet("select CodigoFilial,NomeFilial from filial where CodigoLoja=" & lsLoas.BoundText)
    dcFilial.ListField = "NomeFilial"
    dcFilial.BoundColumn = "CodigoFilial"
    
Else
    Set dcFilial.RowSource = Nothing
End If


Exit Sub
ksjdskjk:
MsgBox Err.Description
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo sdjskj
If SSTab1.TabCaption(SSTab1.Tab) = "NFE" Then
    Dim nCodigoUF As Integer
    Dim nCodigoMunicipio As Long
    nCodigoUF = IIf(IsNull(dtgrupo.Recordset.Fields("nfe_uf").Value), 15, dtgrupo.Recordset.Fields("nfe_uf").Value)
    nCodigoMunicipio = IIf(IsNull(dtgrupo.Recordset.Fields("nfe_municipio_fg").Value), 1501402, dtgrupo.Recordset.Fields("nfe_municipio_fg").Value)
    If nCodigoUF > 0 And nCodigoMunicipio > 0 Then
       Inicializa_UI_Cb_MunicipioFatoGerador nCodigoUF
       cbMunicipioFatoGerador.BoundText = nCodigoMunicipio
    End If
End If
Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub tabPrincipal_Click(PreviousTab As Integer)
lsLoas_LostFocus
End Sub

Function AtualizarTree() As Boolean
On Error GoTo skdjskjd

If TreeOpcoes1.Nodes.Count > 0 Then
   Dim NoAtual As Node
   Set NoAtual = TreeOpcoes1.SelectedItem
   If Not IsEmpty(NoAtual.Image) Then
    If NoAtual.Image = 1 Then
       NoAtual.Image = 2
    Else
       NoAtual.Image = 1
    End If
   End If
End If



AtualizarTree = True

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Private Sub TreeOpcoes1_DblClick()
AtualizarTree
End Sub

Private Sub TreeOpcoes1_KeyPress(KeyAscii As Integer)
If KeyAscii = 32 Then
AtualizarTree
End If
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo SDJSKSJDSK

If Index = 0 Then
   If Len(Trim(txtFields(0))) > 0 Then
        If Not IsNull(dtgrupo.Recordset!FOCOINICIAL) Then
           If Len(Trim(dtgrupo.Recordset!FOCOINICIAL)) > 0 Then
             Opt(dtgrupo.Recordset!FOCOINICIAL).Value = True
           Else
              Opt(1).Value = False
           End If
        Else
           Opt(1).Value = False
           Opt(2).Value = False
           Opt(3).Value = False
        End If
        
        If Not IsNull(dtgrupo.Recordset!PrecoRegistrarCompra) Then
           Opt2(dtgrupo.Recordset!PrecoRegistrarCompra).Value = True
        Else
           Opt2(0).Value = False
           Opt2(1).Value = False
           Opt2(2).Value = False
        End If
        PreparaParaExibicaoSequenciaBusca (IIf(IsNull(dtgrupo.Recordset!SequenciaBusca), "", dtgrupo.Recordset!SequenciaBusca))
        AdoFiliais.RecordSource = "SELECT * FROM FILIAL WHERE CODIGOLOJA=" & txtFields(0) & " ORDER BY CODIGOFILIAL"
        AdoFiliais.Refresh
        Inicializa_UI_ComboTipoFilial
        Inicializa_UI_ComboLojaEFilial dtgrupo.Recordset!Codigo
        
        IniciarTree_Opcoes1
        
         
        
   End If
End If

Exit Sub
SDJSKSJDSK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo sdjdfjk
If bIgnoraActiveForm Then
   bIgnoraActiveForm = False
   Exit Sub
End If
If Form1.lojaAtual.Recordset.RecordCount > 0 Then
    
    Dim CodigoLojaAtual As Integer
    Dim bLojaMatriz As Boolean
    CodigoLojaAtual = MultiFilial_VerSeLojaEFilial2()
    If Not IsNumeric(CodigoLojaAtual) Then
        MsgBox "Não foi possível obter os dados da loja ativa", vbInformation
        Unload Me
    End If
    If CodigoLojaAtual <= 0 Then
        MsgBox "Não foi existe uma loja ativa", vbInformation
        Unload Me
    End If
    
    If dDaoCadLojas.GerarResultSet("select 1 from lojas where codigolojamatriz =" & CodigoLojaAtual).RecordCount > 0 Then
       bLojaMatriz = True
    End If
    

    If Not bLojaMatriz Then
        If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("codigolojamatriz").Value), 0, Form1.lojaAtual.Recordset.Fields("codigolojamatriz").Value) > 0 Then
           Dim clDadosLoja As Collection
           dtgrupo.RecordSource = "select * from lojas where codigo=" & CodigoLojaAtual
           dtgrupo.Refresh
        End If
    End If
    
    If vAtivaLoja = False And vSetImpressoras = False Then
        nRet = VerificaAcesso(Me.name)
        If nRet = 0 Then
            MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
            Unload Me
            Exit Sub
        End If
    End If
    tabPrincipal.TabVisible(3) = False
    tabPrincipal.TabVisible(4) = False
    tabPrincipal.TabsPerRow = 3
    tabPrincipal.Tab = 0
    If Printers.Count > 0 Then
        For Each prn In Printers
           cbCotacao.AddItem prn.DeviceName
           cbOrcamento.AddItem prn.DeviceName
           cbCarne.AddItem prn.DeviceName
           cbComprovante.AddItem prn.DeviceName
           cbRelatorios.AddItem prn.DeviceName
        Next prn
    End If
   
    cbCotacao.AddItem " "
    cbOrcamento.AddItem " "
    cbCarne.AddItem " "
    cbComprovante.AddItem " "
    cbRelatorios.AddItem " "
    
    If vAtivaLoja = True Then
        btLojaAtual_Click
    End If
    
    If vSetImpressoras = True Then
        btImpressora_Click
    End If
    
    If Not dDaoCadLojas.AbrirConexaoUniversal(True) Then
       MsgBox "Não foi possivel iniciar a conexão com o servidor", vbInformation
       Exit Sub
    End If
    
    If Not Inicializa_UI_Cb_RegimeTributario() Then
        MsgBox "Não foi possível iniciar regime tributario", vbExclamation
        Exit Sub
    End If
    
    If Not Inicializa_UI_Cb_VersaoLayOut() Then
        MsgBox "Não foi possível Versao do Layout", vbExclamation
        Exit Sub
    End If
    
    If Not Inicializa_UI_Cb_Ambiente() Then
        MsgBox "Não foi possível iniciar regime tributario", vbExclamation
        Exit Sub
    End If
    
    If Not Inicializa_UI_Cb_UFFatoGerador() Then
        MsgBox "Não foi possível iniciar UF Fato Gerador", vbExclamation
        Exit Sub
    End If
    
    If Not Inicializa_UI_ComboTipoId() Then
       MsgBox "Ocorreu um problema com UI", vbInformation
       Exit Sub
    End If
    If Not Inicializa_UI_ComboTipoResetSequencial() Then
       MsgBox "Ocorreu um problema com UI de sequenciamento", vbInformation
       Exit Sub
    End If
    If Not Inicializa_UI_ComboTipoFilial() Then
       MsgBox "Ocorreu um problema com UI de Filial padrão", vbInformation
       Exit Sub
    End If
    
    If Not Inicializa_UI_ComboLojaEFilial(dtgrupo.Recordset!Codigo) Then
       MsgBox "Não foi possível iniciar Loja Filial", vbInformation
       Exit Sub
    End If
    
    If Not IniciarTree_Opcoes1 Then Exit Sub
    
    DataGrid1_RowColChange 0, 0
End If
If vAtivaLoja = False And vSetImpressoras = False Then
    cmdAdd.SetFocus
End If
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btImpressora_Click()
On Error GoTo dodfofdkj

    If tabPrincipal.TabVisible(3) = False Then
        cmdUpdate.Enabled = False
        cmdAdd.Enabled = False
        btLojaAtual.Enabled = False
        cmdClose.Enabled = False
        DataGrid1.Enabled = False
        tabPrincipal.TabVisible(0) = False
        tabPrincipal.TabVisible(1) = False
        tabPrincipal.TabVisible(2) = False
        tabPrincipal.TabVisible(3) = True
        tabPrincipal.TabVisible(4) = False
        tabPrincipal.Tab = 3
        tabPrincipal.TabsPerRow = 1
        cbCotacao.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCotacao")
        txPortaCotacao.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao")
        cbCotacao.SelLength = 0
        cbOrcamento.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impOrcamento")
        txPortaOrc.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento")
        cbOrcamento.SelLength = 0
        cbCarne.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCarne")
        txPortacarne.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCarne")
        cbCarne.SelLength = 0
        cbComprovante.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impComprovante")
        txPortaComprov.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portComprovante")
        cbComprovante.SelLength = 0
        cbRelatorios.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impRelatorio")
        txPortaRelatorios.Text = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portRelatorio")
        cbRelatorios.SelLength = 0
        cbCotacao.SetFocus
    Else
        cmdUpdate.Enabled = True
        cmdAdd.Enabled = True
        btLojaAtual.Enabled = True
        cmdClose.Enabled = True
        DataGrid1.Enabled = True
        tabPrincipal.TabVisible(3) = False
        tabPrincipal.TabVisible(4) = False
        tabPrincipal.TabVisible(0) = True
        tabPrincipal.TabVisible(1) = True
        tabPrincipal.TabVisible(2) = True
        tabPrincipal.Tab = 1
        tabPrincipal.TabsPerRow = 3
    End If

Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btLojaAtual_Click()
On Error GoTo dodfofdkj

    If tabPrincipal.TabVisible(4) = False Then
        cmdUpdate.Enabled = False
        cmdAdd.Enabled = False
        btImpressora.Enabled = False
        cmdClose.Enabled = False
        DataGrid1.Enabled = False
        tabPrincipal.TabVisible(0) = False
        tabPrincipal.TabVisible(1) = False
        tabPrincipal.TabVisible(2) = False
        tabPrincipal.TabVisible(3) = False
        tabPrincipal.TabVisible(4) = True
        tabPrincipal.Tab = 4
        tabPrincipal.TabsPerRow = 1
        AdoConsulta.Refresh
        AdoConsulta.Recordset.MoveFirst
        'lsLoas.Clear
        'While Not AdoConsulta.Recordset.EOF
        '    lsLoas.AddItem AdoConsulta.Recordset!codigo & " - " & IIf(IsNull(AdoConsulta.Recordset!Nome), " ", Trim(AdoConsulta.Recordset!Nome))
        '    AdoConsulta.Recordset.MoveNext
        'Wend
        
        Set lsLoas.RowSource = AdoConsulta.Recordset
        lsLoas.ListField = "Loja"
        lsLoas.BoundColumn = "Codigo"
        
        AdoConsulta.Refresh
        AdoConsulta.Recordset.MoveFirst
        If Len(Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva"))) > 0 Then
            AdoConsulta.Recordset.Find "codigo=" & GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva")
            If AdoConsulta.Recordset.EOF Then
               AdoConsulta.Recordset.MoveFirst
            End If
            txLojaAtivaAtual.Text = AdoConsulta.Recordset!Codigo & " - " & IIf(IsNull(AdoConsulta.Recordset!Nome), " ", Trim(AdoConsulta.Recordset!Nome))
            
        Else
            txLojaAtivaAtual.Text = ""
        End If
        txLojaAtivaAtual.Text = AdoConsulta.Recordset!Codigo & " - " & IIf(IsNull(AdoConsulta.Recordset!Nome), " ", Trim(AdoConsulta.Recordset!Nome))
        lsLoas.SetFocus
    Else
        cmdUpdate.Enabled = True
        cmdAdd.Enabled = True
        btImpressora.Enabled = True
        cmdClose.Enabled = True
        DataGrid1.Enabled = True
        tabPrincipal.TabVisible(3) = False
        tabPrincipal.TabVisible(4) = False
        tabPrincipal.TabVisible(0) = True
        tabPrincipal.TabVisible(1) = True
        tabPrincipal.TabVisible(2) = True
        tabPrincipal.Tab = 1
        tabPrincipal.TabsPerRow = 3
    End If

Exit Sub
dodfofdkj:
MsgBox Err.Description
Resume Next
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

Private Sub Data1_Reposition()
            DATA1.Caption = "Registro " & DATA1.Recordset.AbsolutePosition + 1
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    With dtsubgrupo.Recordset
         !CODGRUPO = txtFields(0)
    End With
    If DataGrid2.Col = 1 Then
        SendKeys "{DOWN}" + "{LEFT}"
    End If
End If
End Sub

Private Sub datPrimaryRS_Error(DataErr As Integer, Response As Integer)
MsgBox "Data error event hit err:" & Description
End Sub

 

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub DBGrid1_OnAddNew()
 DATA1.Recordset!CODGRUPO = txtFields(0)
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub cbUltimoCamposGrid11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Combo2.SetFocus
End If
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(12).SetFocus
End If
End Sub

Private Sub dtsubgrupo_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
            With dtsubgrupo.Recordset
                 dtsubgrupo.Caption = "Registro " & .AbsolutePosition
            End With
            
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo dkfjdkjk
If dtgrupo.Recordset.AbsolutePosition > 0 Then
  If Clientes.Recordset Is Nothing Then Exit Sub
  With Clientes.Recordset
        If .RecordCount > 0 Then
       .MoveFirst
       .Find ("NOME='" & DataCombo1 & "'")
       If Not .EOF Then
          dtgrupo.Recordset!ClientePadrao = !Codigo
          dtgrupo.Recordset.Update
       Else
          MsgBox "Cliente não localizado", vbExclamation
          DataCombo1 = ""
       End If
       End If
  End With
  
  
End If
Exit Sub
dkfjdkjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo DKFJDKFJK
     DoEvents
     If dtgrupo.Recordset.RecordCount > 0 And dtgrupo.Recordset.AbsolutePosition > 0 Then
         If Len(Trim(dtgrupo.Recordset!Codigo)) > 0 Then
            Clientes.RecordSource = "SELECT CODIGO,NOME FROM CLIENTES WHERE  LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            Clientes.Refresh
         End If
     End If
Exit Sub
DKFJDKFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo DKFJDKFJK
    With dtgrupo.Recordset
        If !FOCOINICIAL = "1" Then
            Opt(1).Value = True
            Opt(2).Value = False
            Opt(3).Value = False
        ElseIf !FOCOINICIAL = "2" Then
            Opt(1).Value = False
            Opt(2).Value = True
            Opt(3).Value = False
        ElseIf !FOCOINICIAL = "3" Then
            Opt(1).Value = False
            Opt(2).Value = False
            Opt(3).Value = True
        Else
            Opt(1).Value = False
            Opt(2).Value = False
            Opt(3).Value = False
        End If
    
        If IsNull(!ClientePadrao) = False And !ClientePadrao > 0 Then
            DoEvents
            Clientes.RecordSource = "SELECT CODIGO, NOME FROM CLIENTES WHERE CODIGO=" & !ClientePadrao & " AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            Clientes.Refresh
            If Clientes.Recordset.RecordCount > 0 Then
                DataCombo1.Text = IIf(IsNull(Clientes.Recordset!Nome), "", Clientes.Recordset!Nome)
            End If
        Else
            DataCombo1.Text = ""
        End If
    End With


If dtgrupo.Recordset.RecordCount > 0 And dtgrupo.Recordset.AbsolutePosition > 0 Then
   If Len(Trim(dtgrupo.Recordset!Codigo)) > 0 Then
      Clientes.RecordSource = "SELECT CODIGO,NOME FROM CLIENTES WHERE LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
      Clientes.Refresh
   End If
End If


Exit Sub
DKFJDKFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Form_Load()
On Error GoTo sandnsjadh

    LiberaCadastroLoja = "N"
    
    dDaoCadLojas.AbrirConexaoUniversal True, True
    
    
    
Exit Sub
sandnsjadh:
    MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
  Form1.lojaAtual.Refresh
  If Form1.lojaAtual.Recordset.RecordCount = 0 Then
    MsgBox "Para iniciar o trabalho é necessário o cadastro de uma loja", vbInformation, "Cadastro de Lojas"
    End
  Else
      With Form1.lojaAtual.Recordset
           .MoveFirst
           .Find ("atual='S'")
           If .EOF Then
              .MoveFirst
              !atual = "S"
              .Update
           End If
      End With
  End If
  
  dDaoCadLojas.FechaConexaoUniversal , True
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
tabPrincipal.TabVisible(0) = True
With dtgrupo.Recordset
    If .RecordCount > 0 Then
        .MoveLast
    End If
    .AddNew
    !codigolojamatriz = 0
    !nfe_uf = 15
    !nfe_municipio_fg = 1501402
    .Update
    txtFields(1).SetFocus
    tabPrincipal.Tab = 0
End With
Exit Sub
AddErr:
MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
tabPrincipal.TabVisible(0) = True
With dtgrupo.Recordset
    nTotal = .RecordCount
    nRegistroatual = .AbsolutePosition
    If Opt(1).Value = True Then
        !FOCOINICIAL = "1"
    ElseIf Opt(2).Value = True Then
        !FOCOINICIAL = "2"
    ElseIf Opt(3).Value = True Then
        !FOCOINICIAL = "3"
    End If
    
    If Opt2(0).Value = True Then
        !PrecoRegistrarCompra = 0
    ElseIf Opt2(1).Value = True Then
        !PrecoRegistrarCompra = 1
    ElseIf Opt2(2).Value = True Then
        !PrecoRegistrarCompra = 2
    End If
    
    If Len(Trim(DataCombo1)) <= 0 Then
        !ClientePadrao = 0
    End If
    !SequenciaBusca = PreparaGravacaoSequenciaBusca()
     AtualizarCampos_TreeOpcoes1
    .Update
    .Requery
    If nTotal = nRegistroatual Then
        .MoveLast
    Else
        .Move nRegistroatual - 1, 1
    End If
    
End With
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub
Private Function PreparaGravacaoSequenciaBusca() As String
On Error GoTo dkjskjk


Dim cString As String

For i = 0 To lstSequenciaBusca.ListCount - 1
    cString = cString & lstSequenciaBusca.List(i) & IIf(i < lstSequenciaBusca.ListCount - 1, ";", "")
Next

PreparaGravacaoSequenciaBusca = cString

Exit Function
dkjskjk:
MsgBox Err.Description
End Function
Function PreparaParaExibicaoSequenciaBusca(cTexto As String) As Boolean
On Error GoTo kjksdjks


Dim vrLista As Variant
vrLista = Split(cTexto, ";")
If UBound(vrLista) > 0 Then
    lstSequenciaBusca.Clear
    For i = 0 To UBound(vrLista)
        lstSequenciaBusca.AddItem vrLista(i)
    Next
End If


Exit Function
kjksdjks:
MsgBox Err.Description
End Function
Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub MaskEdBox1_GotFocus()
        MaskEdBox1.Mask = "99/99/99"
        MaskEdBox1.SelStart = 0
        MaskEdBox1.SelLength = Len(MaskEdBox1)
        
End Sub

Private Sub MaskEdBox1_LostFocus()

MaskEdBox1.Mask = ""
If Not IsDate(MaskEdBox1) Then
    MaskEdBox1 = date
    
End If
End Sub

Private Sub cbCarne_Change()
On Error GoTo sdjdfjk

If Len(Trim(cbCarne.Text)) > 0 Then
    For Each prn In Printers
       If cbCarne.Text = prn.DeviceName Then txPortacarne.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCarne_Click()
On Error GoTo sdjdfjk

If Len(Trim(cbCarne.Text)) > 0 Then
    For Each prn In Printers
       If cbCarne.Text = prn.DeviceName Then txPortacarne.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbComprovante_Change()
On Error GoTo sdjdfjk

If Len(Trim(cbComprovante.Text)) > 0 Then
    For Each prn In Printers
       If cbComprovante.Text = prn.DeviceName Then txPortaComprov.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbComprovante_Click()
On Error GoTo sdjdfjk

If Len(Trim(cbComprovante.Text)) > 0 Then
    For Each prn In Printers
       If cbComprovante.Text = prn.DeviceName Then txPortaComprov.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCotacao_Change()
On Error GoTo sdjdfjk

If Len(Trim(cbCotacao.Text)) > 0 Then
    For Each prn In Printers
       If cbCotacao.Text = prn.DeviceName Then txPortaCotacao.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCotacao_Click()
On Error GoTo sdjdfjk

If Len(Trim(cbCotacao.Text)) > 0 Then
    For Each prn In Printers
       If cbCotacao.Text = prn.DeviceName Then txPortaCotacao.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbOrcamento_Change()
On Error GoTo sdjdfjk

If Len(Trim(cbOrcamento.Text)) > 0 Then
    For Each prn In Printers
       If cbOrcamento.Text = prn.DeviceName Then txPortaOrc.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbOrcamento_Click()
On Error GoTo sdjdfjk

If Len(Trim(cbOrcamento.Text)) > 0 Then
    For Each prn In Printers
       If cbOrcamento.Text = prn.DeviceName Then txPortaOrc.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbRelatorios_Change()
On Error GoTo sdjdfjk

If Len(Trim(cbRelatorios.Text)) > 0 Then
    For Each prn In Printers
       If cbRelatorios.Text = prn.DeviceName Then txPortaRelatorios.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbRelatorios_Click()
On Error GoTo sdjdfjk

If Len(Trim(cbRelatorios.Text)) > 0 Then
    For Each prn In Printers
       If cbRelatorios.Text = prn.DeviceName Then txPortaRelatorios.Text = prn.port
    Next prn
End If

Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCarne_KeyPress(KeyAscii As Integer)
On Error GoTo sdjdfjk

    If KeyAscii = 13 Then
'        btCaptura(2).SetFocus
    End If
    KeyAscii = 0
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbComprovante_KeyPress(KeyAscii As Integer)
On Error GoTo sdjdfjk

    If KeyAscii = 13 Then
        'btCaptura(3).SetFocus
    End If
    KeyAscii = 0
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbCotacao_KeyPress(KeyAscii As Integer)
On Error GoTo sdjdfjk

    If KeyAscii = 13 Then
        'btCaptura(0).SetFocus
    End If
    KeyAscii = 0
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbOrcamento_KeyPress(KeyAscii As Integer)
On Error GoTo sdjdfjk

    If KeyAscii = 13 Then
       ' btCaptura(1).SetFocus
    End If
    KeyAscii = 0
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbRelatorios_KeyPress(KeyAscii As Integer)
On Error GoTo sdjdfjk

    If KeyAscii = 13 Then
        'btCaptura(4).SetFocus
    End If
    KeyAscii = 0
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btCaptura_Click()
On Error GoTo sdjdfjk

    If Len(Trim(cbCotacao.Text)) > 0 And Len(Trim(txPortaCotacao.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCotacao", IIf(Len(Trim(cbCotacao.Text)) <= 0, " ", Trim(cbCotacao.Text))
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao", IIf(Len(Trim(txPortaCotacao.Text)) <= 0, " ", Trim(txPortaCotacao.Text))
        
    End If
    
    If Len(Trim(cbOrcamento.Text)) > 0 And Len(Trim(txPortaOrc.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impOrcamento", IIf(Len(Trim(cbOrcamento.Text)) <= 0, " ", Trim(cbOrcamento.Text))
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento", IIf(Len(Trim(txPortaOrc.Text)) <= 0, " ", Trim(txPortaOrc.Text))
        
    End If
    
    If Len(Trim(cbCarne.Text)) > 0 And Len(Trim(txPortacarne.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCarne", IIf(Len(Trim(cbCarne.Text)) <= 0, " ", Trim(cbCarne.Text))
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCarne", IIf(Len(Trim(txPortacarne.Text)) <= 0, " ", Trim(txPortacarne.Text))
        
    End If

    If Len(Trim(cbComprovante.Text)) > 0 And Len(Trim(txPortaComprov.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impComprovante", IIf(Len(Trim(cbComprovante.Text)) <= 0, " ", Trim(cbComprovante.Text))
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portComprovante", IIf(Len(Trim(txPortaComprov.Text)) <= 0, " ", Trim(txPortaComprov.Text))
        MsgBox "Parâmetros gravados.", vbInformation, "Automação DinnamuS"
    End If

    If Len(Trim(cbRelatorios.Text)) > 0 And Len(Trim(txPortaRelatorios.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impRelatorio", IIf(Len(Trim(cbRelatorios.Text)) <= 0, " ", Trim(cbRelatorios.Text))
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portRelatorio", IIf(Len(Trim(txPortaRelatorios.Text)) <= 0, " ", Trim(txPortaRelatorios.Text))
        
    End If
    
    If Len(Trim(cbModeloComprovante.Text)) > 0 Then
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "TipoComprovante", IIf(Len(Trim(cbModeloComprovante.Text)) <= 0, " ", Trim(cbModeloComprovante.Text))
    End If
    MsgBox "Configurações atualizadas", vbInformation
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btAtivaLoja_Click()
On Error GoTo sdjdfjk
    Dim vCodigoLoja As Variant
    If Len(Trim(lsLoas.Text)) <= 0 Then
        MsgBox "É necessário selecionar uma loja.", vbInformation, "Automação DinnamuS"
        lsLoas.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(dcFilial.BoundText) Then
        MsgBox "É necessário selecionar uma Filial.", vbInformation, "Automação DinnamuS"
        Exit Sub
    End If
        
        
        Dim nCodigoFilial As Integer
        
        vCodigoLoja = Split(lsLoas.Text, " - ")
        
        If AtivarFilialPadrao(CInt(vCodigoLoja(0)), CInt(dcFilial.BoundText)) Then
            SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva", Trim(CStr(vCodigoLoja(0)))
            SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "FilialAtiva", Trim(CStr(dcFilial.BoundText))
            DoEvents
            AdoConsulta.Refresh
            AdoConsulta.Recordset.MoveFirst
            AdoConsulta.Recordset.Find "codigo=" & GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva")
            txLojaAtivaAtual.Text = AdoConsulta.Recordset!Codigo & " - " & IIf(IsNull(AdoConsulta.Recordset!Nome), " ", Trim(AdoConsulta.Recordset!Nome))
            MsgBox "Loja atual definida com sucesso!!!", vbInformation
        End If
  
    
Exit Sub
sdjdfjk:
MsgBox Err.Description
Resume Next
End Sub
Function AtivarFilialPadrao(nCodigoLoja As Integer, nCodigoFilial As Integer) As Boolean
On Error GoTo djsadkjas

Dim clDadosFilialAtual
Dim cStringDados As String
Dim rstTmp As New ADODB.Recordset


Set rstTmp = dDaoCadLojas.GerarResultSet("select DadosDaFilial from Sincronismo_DadosFilial")
With rstTmp
     If .RecordCount > 0 Then
        If Len(Trim(.Fields("DadosDaFilial").Value)) > 0 Then
            Set clDadosFilialAtual = MultiFilial_TratarCodigoFilial(.Fields("DadosDaFilial").Value)
            If nCodigoFilial <> clDadosFilialAtual("CodigoFilial") Or nCodigoLoja <> clDadosFilialAtual("CodigoLoja") Then
               MsgBox "Esse banco esta definido para trabalhar com a Loja : " & clDadosFilialAtual("CodigoLoja") & " , Filial : " & clDadosFilialAtual("CodigoFilial"), vbExclamation
               Exit Function
            End If
        Else
          cStringDados = MultiFilial_GerarInfoFilial(nCodigoFilial, nCodigoLoja)
          AtivarFilialPadrao = dDaoCadLojas.ExecutaSQL("update Sincronismo_DadosFilial set dadosdafilial ='" & cStringDados & "'")
          If AtivarFilialPadrao Then
             dDaoCadLojas.GravarTransacao
          Else
             dDaoCadLojas.DefazerTransacao
          End If
        End If
     Else
          
          cStringDados = MultiFilial_GerarInfoFilial(nCodigoFilial, nCodigoLoja)
          AtivarFilialPadrao = dDaoCadLojas.ExecutaSQL("insert into Sincronismo_DadosFilial (dadosdafilial) values ('" & cStringDados & "')")
          If AtivarFilialPadrao Then
             dDaoCadLojas.GravarTransacao
          Else
             dDaoCadLojas.DefazerTransacao
          End If
     End If
End With

AtivarFilialPadrao = True

Exit Function
djsadkjas:
MsgBox Err.Description

End Function

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo djsadkjas


If Index = 24 And KeyAscii = 13 Then
   If Len(Trim(txtFields(24))) > 0 Then
      Dim clRetorno As Collection
      Set clRetorno = CEP_Consultar(DeixarSomenteNumero(txtFields(24)))
      With clRetorno
           If .Count > 0 Then
              If MsgBox("Deseja atualizar o endereço com os dados do CEP ?", vbQuestion + vbYesNo) = vbYes Then
                 txtFields(3) = clRetorno("logradouro")
                 txtFields(23) = clRetorno("codmunicipio")
                 txtFields(5) = clRetorno("municipio")
                 txtFields(4) = clRetorno("bairro")
                 txtFields(6) = clRetorno("uf")
              End If
           Else
               MsgBox "O cep não foi localizado", vbExclamation
           End If
      End With
      SendKeys "{TAB}"
   End If
ElseIf Index = 37 And KeyAscii = 13 Then
    tabPrincipal.Tab = 1
End If

Exit Sub
djsadkjas:
MsgBox Err.Description

End Sub

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo asdjsadka

If Index = 9 Then

ElseIf Index = 20 Then
        If IsNumeric(txtFields(20)) Then
           If CInt(txtFields(20)) < 4 Or CInt(txtFields(20)) > 8 Then
              MsgBox "A Valor precisa esta entre 4-8", vbExclamation
              txtFields(20) = "4"
              txtFields(20).SetFocus
           End If
        Else
            MsgBox "Informe uma valor válido", vbExclamation
            txtFields(20) = "4"
            txtFields(20).SetFocus
        End If
End If

Exit Sub
asdjsadka:
MsgBox Err.Description
End Sub

Private Sub UDSequencia_DownClick()
On Error GoTo skdjksj

Dim nIndice As Integer
Dim cTexto As String
nIndice = lstSequenciaBusca.ListIndex
If nIndice < lstSequenciaBusca.ListCount - 1 Then
  cTexto = lstSequenciaBusca
  
  lstSequenciaBusca.RemoveItem (nIndice)
  lstSequenciaBusca.AddItem cTexto, nIndice + 1
  lstSequenciaBusca.ListIndex = nIndice + 1
  
End If
Exit Sub
skdjksj:
MsgBox Err.Description
End Sub

Private Sub UDSequencia_UpClick()
On Error GoTo skdjksj

Dim nIndice As Integer
Dim cTexto As String
nIndice = lstSequenciaBusca.ListIndex
If nIndice > 0 Then
  cTexto = lstSequenciaBusca
  
  lstSequenciaBusca.RemoveItem (nIndice)
  lstSequenciaBusca.AddItem cTexto, nIndice - 1
  lstSequenciaBusca.ListIndex = nIndice - 1
  
End If
Exit Sub
skdjksj:
MsgBox Err.Description

End Sub

Private Sub UpDown1_DownClick()
On Error Resume Next
If Len(Trim(mskHorasEmReserva)) > 0 Then
  If IsNumeric(mskHorasEmReserva) Then
     If mskHorasEmReserva > 0 Then
        mskHorasEmReserva = Val(mskHorasEmReserva) - 1
     End If
  End If
Else
   mskHorasEmReserva = 0
End If

End Sub

Private Sub UpDown1_UpClick()
On Error Resume Next
If Len(Trim(mskHorasEmReserva)) > 0 Then
  If IsNumeric(mskHorasEmReserva) Then
        mskHorasEmReserva = Val(mskHorasEmReserva) + 1
  End If
Else
    mskHorasEmReserva = 0
End If

End Sub
Private Function Inicializa_UI_ComboTipoId() As Boolean
On Error GoTo skdjsk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoCadLojas.GerarResultSet("select 0 CODIGO,'USUÁRIO' DESCRICAO " & _
"UNION select 1 CODIGO,'BIOMETRIA' DESCRICAO " & _
"UNION select 2 CODIGO,'USUÁRIO + BIOMETRIA' DESCRICAO ")
With dcTipoIdUsuario
    Set .RowSource = rstTmp
    .ListField = "DESCRICAO"
    .BoundColumn = "CODIGO"
End With


With dcTipoIdVendedor
    Set .RowSource = rstTmp
    .ListField = "DESCRICAO"
    .BoundColumn = "CODIGO"
End With

Inicializa_UI_ComboTipoId = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Private Function Inicializa_UI_Cb_RegimeTributario() As Boolean
On Error GoTo ahaskj

CarregarDataCombo dcRegimeTributario, dDaoCadLojas.GerarResultSet("select * from NFE_RegimeTributario"), "Nome", "Codigo", "", False

Inicializa_UI_Cb_RegimeTributario = True

Exit Function
ahaskj:
MsgBox Err.Description
End Function
Private Function Inicializa_UI_Cb_VersaoLayOut() As Boolean
On Error GoTo ahaskj

CarregarDataCombo cbVersaoLayOut, dDaoCadLojas.GerarResultSet("SELECT IdLayOut, NomeLayOut FROM NFE_schemas_xml where ativo=1"), "NomeLayOut", "IdLayOut", "1", False

Inicializa_UI_Cb_VersaoLayOut = True

Exit Function
ahaskj:
MsgBox Err.Description
End Function

Private Function Inicializa_UI_Cb_Ambiente() As Boolean
On Error GoTo ahaskj

CarregarDataCombo cbAmbiente, dDaoCadLojas.GerarResultSet("select * from NFE_TipoAmbiente"), "Nome", "Codigo", "", False

Inicializa_UI_Cb_Ambiente = True

Exit Function
ahaskj:
MsgBox Err.Description
End Function

Private Function Inicializa_UI_Cb_UFFatoGerador() As Boolean
On Error GoTo ahaskj

CarregarDataCombo cbUFFG, dDaoCadLojas.GerarResultSet("select * from cep_uf order by nome"), "Nome", "Codigo", "15", True

Inicializa_UI_Cb_UFFatoGerador = True

Exit Function
ahaskj:
MsgBox Err.Description
End Function
Private Function Inicializa_UI_Cb_MunicipioFatoGerador(nUF As Integer) As Boolean
On Error GoTo ahaskj

CarregarDataCombo cbMunicipioFatoGerador, dDaoCadLojas.GerarResultSet("SELECT DISTINCT CEP_MUNICIPIO.CODIGO,CEP_MUNICIPIO.MUNICIPIO " & _
"FROM         CEP INNER JOIN " & _
                      "CEP_MUNICIPIO ON CEP.CODMUNICIPIO = CEP_MUNICIPIO.CODIGO INNER JOIN " & _
                      "CEP_UF ON CEP.UF = CEP_UF.NOME " & _
"WHERE     CEP_UF.CODIGO = " & nUF), "MUNICIPIO", "Codigo", "15", True

Inicializa_UI_Cb_MunicipioFatoGerador = True

Exit Function
ahaskj:
MsgBox Err.Description
End Function


Private Function Inicializa_UI_ComboTipoFilial() As Boolean
On Error GoTo skdjsk

 
With dcFilialPadrao
    Set .RowSource = AdoFiliais.Recordset
    .ListField = "NomeFilial"
    .BoundColumn = "CodigoFilial"
End With

Inicializa_UI_ComboTipoFilial = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Private Function Inicializa_UI_ComboLojaEFilial(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjsk

If dDaoCadLojas.GetObjetoConexao.State <> adStateClosed Then
    dcLojaFilial.ListField = "NOME"
    dcLojaFilial.BoundColumn = "CODIGO"
    
    With dcLojaFilial
        Set .RowSource = dDaoCadLojas.GerarResultSet("select codigo,nome from lojas where codigo <>" & nCodigoLoja & " UNION SELECT 0,'<< ESCOLHA A MATRIZ >>' ")
    End With
    
End If
Inicializa_UI_ComboLojaEFilial = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function



Private Function Inicializa_UI_ComboTipoResetSequencial() As Boolean
On Error GoTo skdjsk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dDaoCadLojas.GerarResultSet("select " & _
"2 CODIGO,'MANUALMENTE' DESCRICAO " & _
"UNION select 1 CODIGO,'POR DATA' DESCRICAO ")
With dcTipoReset
    Set .RowSource = rstTmp
    .ListField = "DESCRICAO"
    .BoundColumn = "CODIGO"
End With

Inicializa_UI_ComboTipoResetSequencial = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function




Function IniciarTree_Opcoes1() As Boolean
On Error GoTo sdkskj

Dim cStringTransf As String
Dim cStringVenda As String


cStringTransf = _
"TRANSFERENCIA-(1) TRANSFERENCIA" & _
"{" & _
"BloqueiaProdutoZeradoTransferencia-01.01 = Zerar produto na transferencia[" & IIf(IsNull(dtgrupo.Recordset.Fields("BloqueiaProdutoZeradoTransferencia").Value), False, dtgrupo.Recordset.Fields("BloqueiaProdutoZeradoTransferencia").Value) & "];" & _
"ZeraEstoqueNegativo-01.02 = Ao receber produtos por transferência, zerar estoque negativo[" & IIf(IsNull(dtgrupo.Recordset.Fields("ZeraEstoqueNegativo").Value), False, dtgrupo.Recordset.Fields("ZeraEstoqueNegativo").Value) & "];" & _
"ConsultarTodasLojas-01.03 = Possibiltar que no Módulo de Unificação se trabalhe com todas as lojas cadastradas[" & IIf(IsNull(dtgrupo.Recordset.Fields("ConsultarTodasLojas").Value), False, dtgrupo.Recordset.Fields("ConsultarTodasLojas").Value) & "];" & _
"multifilial_local-01.04 = MultiFilial Banco Local[" & IIf(IsNull(dtgrupo.Recordset.Fields("multifilial_local").Value), False, dtgrupo.Recordset.Fields("multifilial_local").Value) & "]" & _
"}" & _
";"

cStringVenda = "VENDA-(2) VENDA" & _
"{" & _
"imprimirdadosdalojanota-02.01 = Imprimir Dados da Loja na Nota[" & IIf(IsNull(dtgrupo.Recordset.Fields("imprimirdadosdalojanota").Value), False, dtgrupo.Recordset.Fields("imprimirdadosdalojanota").Value) & "];" & _
"possibilitaalteracaocotacao-02.02 = Possibilitar Alteração da Cotação[" & IIf(IsNull(dtgrupo.Recordset.Fields("possibilitaalteracaocotacao").Value), False, dtgrupo.Recordset.Fields("possibilitaalteracaocotacao").Value) & "];" & _
"imprimirnotaordemalfa-02.03 = Imprimir Nota em Ordem Alfabetica[" & IIf(IsNull(dtgrupo.Recordset.Fields("imprimirnotaordemalfa").Value), False, dtgrupo.Recordset.Fields("imprimirnotaordemalfa").Value) & "];" & _
"exibirclientescotacao-02.04 = Exibir Clientes na Tela de Cotação[" & IIf(IsNull(dtgrupo.Recordset.Fields("exibirclientescotacao").Value), False, dtgrupo.Recordset.Fields("exibirclientescotacao").Value) & "];" & _
"ConsultaVendasCotacao-02.05 = Possibilitar que o Vendedor Consulte suas Vendas na Tela de Cotação[" & IIf(IsNull(dtgrupo.Recordset.Fields("ConsultaVendasCotacao").Value), False, dtgrupo.Recordset.Fields("ConsultaVendasCotacao").Value) & "];" & _
"NFC_Ativar-02.06 = Ativar Nota Fiscal Cidadã[" & IIf(IsNull(dtgrupo.Recordset.Fields("NFC_Ativar").Value), False, dtgrupo.Recordset.Fields("NFC_Ativar").Value) & "];" & _
"PermitirVendaAbaixoCusto-02.07 = Permitir Venda abaixo do preço de Custo[" & IIf(IsNull(dtgrupo.Recordset.Fields("PermitirVendaAbaixoCusto").Value), False, dtgrupo.Recordset.Fields("PermitirVendaAbaixoCusto").Value) & "];" & _
"estilocotacao-02.08 = Cotação Estilo CheckOut[" & IIf(IsNull(dtgrupo.Recordset.Fields("estilocotacao").Value), False, dtgrupo.Recordset.Fields("estilocotacao").Value) & "];" & _
"BloqueiaProdutoZerado-02.09 = Bloqueia a venda de produtos com estoque igual a zero.[" & IIf(IsNull(dtgrupo.Recordset.Fields("BloqueiaProdutoZerado").Value), False, dtgrupo.Recordset.Fields("BloqueiaProdutoZerado").Value) & "];" & _
"formadepagamentocotacao-02.10 = Possibiltar Forma de Pagto na Cotação[" & IIf(IsNull(dtgrupo.Recordset.Fields("formadepagamentocotacao").Value), False, dtgrupo.Recordset.Fields("formadepagamentocotacao").Value) & "];" & _
"ControleLimiteCredito-02.11 = Utilizar Controle de Limite no Crediario[" & IIf(IsNull(dtgrupo.Recordset.Fields("ControleLimiteCredito").Value), False, dtgrupo.Recordset.Fields("ControleLimiteCredito").Value) & "];" & _
"PermitirVendaCrediarioEmAtraso-02.12 = Permitir Venda Crediario em Atraso[" & IIf(IsNull(dtgrupo.Recordset.Fields("PermitirVendaCrediarioEmAtraso").Value), False, dtgrupo.Recordset.Fields("PermitirVendaCrediarioEmAtraso").Value) & "];" & _
"ExibirDadosComplCF-02.13 = Exibir Dado Compl.(Nota/Vendedor) Cupom Fiscal[" & IIf(IsNull(dtgrupo.Recordset.Fields("ExibirDadosComplCF").Value), False, dtgrupo.Recordset.Fields("ExibirDadosComplCF").Value) & "];" & _
"solicitarnumerocomanda-02.14 = Soliticar Numero Comanda[" & IIf(IsNull(dtgrupo.Recordset.Fields("solicitarnumerocomanda").Value), False, dtgrupo.Recordset.Fields("solicitarnumerocomanda").Value) & "];" & _
"ativarlimpezadesconto-02.15 = Limpar Desc. Itens[" & IIf(IsNull(dtgrupo.Recordset.Fields("ativarlimpezadesconto").Value), False, dtgrupo.Recordset.Fields("ativarlimpezadesconto").Value) & "];" & _
"GuardarInformacoesNotasExtornadas-02.16 = Gravar Info. Notas Canceladas[" & IIf(IsNull(dtgrupo.Recordset.Fields("GuardarInformacoesNotasExtornadas").Value), False, dtgrupo.Recordset.Fields("GuardarInformacoesNotasExtornadas").Value) & "];" & _
"ValidarHostGerencial-02.17 = Habilitar Verificação de Host Gerencial[" & IIf(IsNull(dtgrupo.Recordset.Fields("ValidarHostGerencial").Value), False, dtgrupo.Recordset.Fields("ValidarHostGerencial").Value) & "];" & _
"SolicitarSenhaVendedor_Telas_Vendas-02.18 = Solicitar Ident. do Vendedor no Atend[" & IIf(IsNull(dtgrupo.Recordset.Fields("SolicitarSenhaVendedor_Telas_Vendas").Value), False, dtgrupo.Recordset.Fields("SolicitarSenhaVendedor_Telas_Vendas").Value) & "];" & _
"LocalizarVendaPeloCodigo-02.19 = Consultar Venda Pelo Codigo[" & IIf(IsNull(dtgrupo.Recordset.Fields("LocalizarVendaPeloCodigo").Value), False, dtgrupo.Recordset.Fields("LocalizarVendaPeloCodigo").Value) & "];" & _
"USARFRACAO-02.20 = Remover fração da Nota[" & IIf(IsNull(dtgrupo.Recordset.Fields("USARFRACAO").Value), False, dtgrupo.Recordset.Fields("USARFRACAO").Value) & "];" & _
"entregar_pos_conferir-02.21 = Entregar somente apos Conferir[" & IIf(IsNull(dtgrupo.Recordset.Fields("entregar_pos_conferir").Value), False, dtgrupo.Recordset.Fields("entregar_pos_conferir").Value) & "];" & _
""

cStringVenda = cStringVenda & _
"descatacado-02.22 = Ativar desconto atacado orçamento[" & IIf(IsNull(dtgrupo.Recordset.Fields("descatacado").Value), False, dtgrupo.Recordset.Fields("descatacado").Value) & "];" & _
"desc_atacado_cor-02.23 = Ativar desconto atacado por Cor[" & IIf(IsNull(dtgrupo.Recordset.Fields("desc_atacado_cor").Value), False, dtgrupo.Recordset.Fields("desc_atacado_cor").Value) & "]" & _
"}"

GerarNos cStringTransf & cStringVenda, TreeOpcoes1

Exit Function
sdkskj:
MsgBox Err.Description

End Function
Function AtualizarCampos_TreeOpcoes1() As Boolean
On Error GoTo sdkskj
Dim Campo As String
Dim ValorAtual As String
Dim NoAtual As Node
For i = 1 To TreeOpcoes1.Nodes.Count
     Set NoAtual = TreeOpcoes1.Nodes(i)
     If Not IsEmpty(NoAtual.Image) Then
        Campo = NoAtual.Key
        ValorAtual = NoAtual.Image
        dtgrupo.Recordset.Fields(Campo).Value = IIf(ValorAtual = 1, True, False)
     End If
Next

'dtgrupo.Recordset.UpdateBatch adAffectCurrent

Exit Function
sdkskj:
MsgBox Err.Description


End Function

