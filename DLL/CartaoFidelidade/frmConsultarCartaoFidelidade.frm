VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmConsultarPontuacao 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9690
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   9690
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cbOpcaoBusca 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "frmConsultarCartaoFidelidade.frx":0000
      Left            =   75
      List            =   "frmConsultarCartaoFidelidade.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1185
      Width           =   2595
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4410
      Left            =   75
      TabIndex        =   4
      Top             =   1680
      Width           =   9465
      _ExtentX        =   16695
      _ExtentY        =   7779
      _Version        =   393216
      TabOrientation  =   1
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
      TabCaption(0)   =   "&1 - Pontuação"
      TabPicture(0)   =   "frmConsultarCartaoFidelidade.frx":002D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&2 - Resgate"
      TabPicture(1)   =   "frmConsultarCartaoFidelidade.frx":0049
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame5"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "&3 - Cadastro"
      TabPicture(2)   =   "frmConsultarCartaoFidelidade.frx":0065
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "&4 - Alterar Pontuação"
      TabPicture(3)   =   "frmConsultarCartaoFidelidade.frx":0081
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame4"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "&5 - Dependentes"
      TabPicture(4)   =   "frmConsultarCartaoFidelidade.frx":009D
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Dependentes"
      Tab(4).Control(1)=   "Frame8"
      Tab(4).Control(2)=   "cbDependentes"
      Tab(4).ControlCount=   3
      Begin VB.ComboBox cbDependentes 
         Height          =   315
         Left            =   -73290
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   240
         Width           =   7440
      End
      Begin VB.Frame Frame8 
         Caption         =   "Dependentes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3180
         Left            =   -74835
         TabIndex        =   49
         Top             =   690
         Width           =   9060
         Begin VB.TextBox DEP_Senha 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            IMEMode         =   3  'DISABLE
            Left            =   5520
            MaxLength       =   20
            PasswordChar    =   "#"
            TabIndex        =   62
            Top             =   1950
            Width           =   1770
         End
         Begin VB.TextBox DEP_Endereco 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            MaxLength       =   200
            TabIndex        =   55
            Top             =   1305
            Width           =   5400
         End
         Begin VB.CommandButton cmdDEPCancelarCartao 
            Caption         =   "&Cancelar Cartão"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   7410
            TabIndex        =   64
            Top             =   2550
            Width           =   1545
         End
         Begin VB.CommandButton cmdGravarDep 
            Caption         =   "&Gravar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   135
            TabIndex        =   63
            Top             =   2550
            Width           =   1545
         End
         Begin VB.Frame Frame9 
            Height          =   90
            Left            =   0
            TabIndex        =   65
            Top             =   2355
            Width           =   9030
         End
         Begin VB.TextBox DEP_txtCartao 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            MaxLength       =   20
            TabIndex        =   51
            Top             =   645
            Width           =   1260
         End
         Begin VB.TextBox DEP_Nome 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1410
            MaxLength       =   200
            TabIndex        =   52
            Top             =   645
            Width           =   4110
         End
         Begin MSMask.MaskEdBox DEP_CPF 
            Height          =   285
            Left            =   5535
            TabIndex        =   53
            Top             =   645
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_RG 
            Height          =   285
            Left            =   7275
            TabIndex        =   54
            Top             =   645
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   60
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Bairro 
            Height          =   285
            Left            =   5550
            TabIndex        =   56
            Top             =   1305
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Cidade 
            Height          =   285
            Left            =   7290
            TabIndex        =   57
            Top             =   1305
            Width           =   1710
            _ExtentX        =   3016
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Cep 
            Height          =   285
            Left            =   165
            TabIndex        =   58
            Top             =   1950
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Fone 
            Height          =   285
            Left            =   1470
            TabIndex        =   59
            Top             =   1950
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Celular 
            Height          =   285
            Left            =   2760
            TabIndex        =   60
            Top             =   1950
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox DEP_Aniver 
            Height          =   285
            Left            =   4050
            TabIndex        =   61
            Top             =   1950
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin VB.Label Label27 
            Caption         =   "Senha"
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
            Left            =   5520
            TabIndex        =   78
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label25 
            Caption         =   "Data Aniversário"
            Height          =   255
            Left            =   4050
            TabIndex        =   76
            Top             =   1725
            Width           =   1350
         End
         Begin VB.Label Label24 
            Caption         =   "Celular"
            Height          =   255
            Left            =   2760
            TabIndex        =   75
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label23 
            Caption         =   "Fone"
            Height          =   255
            Left            =   1470
            TabIndex        =   74
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label22 
            Caption         =   "CEP"
            Height          =   255
            Left            =   165
            TabIndex        =   73
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label21 
            Caption         =   "Cidade"
            Height          =   255
            Left            =   7290
            TabIndex        =   72
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label20 
            Caption         =   "Bairro"
            Height          =   255
            Left            =   5550
            TabIndex        =   71
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label19 
            Caption         =   "Endereço"
            Height          =   255
            Left            =   150
            TabIndex        =   70
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label18 
            Caption         =   "RG"
            Height          =   255
            Left            =   7275
            TabIndex        =   69
            Top             =   420
            Width           =   705
         End
         Begin VB.Label Label17 
            Caption         =   "CPF"
            Height          =   255
            Left            =   5535
            TabIndex        =   68
            Top             =   420
            Width           =   705
         End
         Begin VB.Label Label16 
            Caption         =   "Nro. Cartão"
            Height          =   255
            Left            =   135
            TabIndex        =   67
            Top             =   405
            Width           =   1110
         End
         Begin VB.Label Label15 
            Caption         =   "Nome"
            Height          =   255
            Left            =   1410
            TabIndex        =   66
            Top             =   405
            Width           =   705
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Resgate de Pontuação"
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
         Left            =   -74925
         TabIndex        =   40
         Top             =   105
         Width           =   9285
         Begin VB.CommandButton cmdResgatar 
            Caption         =   "Solicitar Resgate"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5790
            TabIndex        =   48
            Top             =   450
            Width           =   1680
         End
         Begin VB.TextBox txtValorResgate 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   3975
            TabIndex        =   47
            Top             =   480
            Width           =   1800
         End
         Begin VB.TextBox txtSaldoDisponivel 
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   1155
            Locked          =   -1  'True
            TabIndex        =   45
            Top             =   495
            Width           =   1800
         End
         Begin VB.Frame Frame7 
            Height          =   135
            Left            =   15
            TabIndex        =   43
            Top             =   1230
            Width           =   9240
         End
         Begin VB.Frame Frame6 
            Caption         =   "Resgate Anteriores"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2265
            Left            =   165
            TabIndex        =   41
            Top             =   1500
            Width           =   8970
            Begin MSDataGridLib.DataGrid dbgResgates 
               Height          =   1665
               Left            =   180
               TabIndex        =   42
               Top             =   360
               Width           =   8490
               _ExtentX        =   14975
               _ExtentY        =   2937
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
               ColumnCount     =   4
               BeginProperty Column00 
                  DataField       =   "Data"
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
                  DataField       =   "Valor"
                  Caption         =   "Valor"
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
               BeginProperty Column02 
                  DataField       =   "Caixa"
                  Caption         =   "Caixa"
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
                  DataField       =   "Autorizado"
                  Caption         =   "Autorizado"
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
                     ColumnWidth     =   1260,284
                  EndProperty
                  BeginProperty Column01 
                     Alignment       =   1
                     ColumnWidth     =   1260,284
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   2775,118
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   2610,142
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Label Label14 
            Caption         =   "Valor do Resgate"
            Height          =   390
            Left            =   3030
            TabIndex        =   46
            Top             =   495
            Width           =   1005
         End
         Begin VB.Label Label13 
            Caption         =   "Saldo Disponível"
            Height          =   390
            Left            =   210
            TabIndex        =   44
            Top             =   510
            Width           =   1005
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Pontuação Atual"
         Height          =   3060
         Left            =   -74685
         TabIndex        =   35
         Top             =   480
         Width           =   8895
         Begin VB.TextBox txtPontuacao 
            Appearance      =   0  'Flat
            Height          =   330
            Left            =   3870
            TabIndex        =   36
            Top             =   1170
            Width           =   1365
         End
         Begin VB.CommandButton cmdAlterarPontuacao 
            Caption         =   "Alterar Pontuação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   5355
            TabIndex        =   38
            Top             =   1125
            Width           =   1830
         End
         Begin VB.Label Label12 
            Caption         =   "Informe a nova pontuação"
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
            Left            =   1470
            TabIndex        =   37
            Top             =   1215
            Width           =   2955
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dados do Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3180
         Left            =   -74790
         TabIndex        =   7
         Top             =   360
         Width           =   9060
         Begin VB.TextBox txtSenha 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            IMEMode         =   3  'DISABLE
            Left            =   5520
            MaxLength       =   20
            PasswordChar    =   "#"
            TabIndex        =   21
            Top             =   1950
            Width           =   1770
         End
         Begin VB.TextBox txtNome 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1410
            MaxLength       =   200
            TabIndex        =   10
            Top             =   645
            Width           =   4110
         End
         Begin VB.TextBox txtCartaoFidelidade 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            MaxLength       =   20
            TabIndex        =   9
            Top             =   645
            Width           =   1260
         End
         Begin VB.Frame Frame2 
            Height          =   90
            Left            =   0
            TabIndex        =   8
            Top             =   2355
            Width           =   9030
         End
         Begin VB.CommandButton cmdGravar 
            Caption         =   "&Gravar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   135
            TabIndex        =   22
            Top             =   2550
            Width           =   1545
         End
         Begin VB.CommandButton cmdCancelarCartao 
            Caption         =   "&Cancelar Cartão"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   7410
            TabIndex        =   24
            Top             =   2550
            Width           =   1545
         End
         Begin VB.CommandButton cmdLimpar 
            Caption         =   "&Limpar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1695
            TabIndex        =   23
            Top             =   2550
            Width           =   1545
         End
         Begin VB.TextBox txtEndereco 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            MaxLength       =   200
            TabIndex        =   13
            Top             =   1305
            Width           =   5400
         End
         Begin MSMask.MaskEdBox mskCPF 
            Height          =   285
            Left            =   5535
            TabIndex        =   11
            Top             =   645
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskRG 
            Height          =   285
            Left            =   7275
            TabIndex        =   12
            Top             =   645
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   60
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtBairro 
            Height          =   285
            Left            =   5550
            TabIndex        =   14
            Top             =   1305
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtCidade 
            Height          =   285
            Left            =   7290
            TabIndex        =   15
            Top             =   1305
            Width           =   1710
            _ExtentX        =   3016
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskCEP 
            Height          =   285
            Left            =   165
            TabIndex        =   16
            Top             =   1935
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtFone 
            Height          =   285
            Left            =   1470
            TabIndex        =   17
            Top             =   1950
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtCelular 
            Height          =   285
            Left            =   2760
            TabIndex        =   19
            Top             =   1950
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDataNasc 
            Height          =   285
            Left            =   4050
            TabIndex        =   20
            Top             =   1950
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin VB.Label Label26 
            Caption         =   "Senha"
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
            Left            =   5520
            TabIndex        =   77
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label1 
            Caption         =   "Nome"
            Height          =   255
            Left            =   1410
            TabIndex        =   34
            Top             =   405
            Width           =   705
         End
         Begin VB.Label Label2 
            Caption         =   "Nro. Cartão"
            Height          =   255
            Left            =   135
            TabIndex        =   33
            Top             =   405
            Width           =   1110
         End
         Begin VB.Label Label3 
            Caption         =   "CPF"
            Height          =   255
            Left            =   5535
            TabIndex        =   32
            Top             =   420
            Width           =   705
         End
         Begin VB.Label Label4 
            Caption         =   "RG"
            Height          =   255
            Left            =   7275
            TabIndex        =   31
            Top             =   420
            Width           =   705
         End
         Begin VB.Label Label5 
            Caption         =   "Endereço"
            Height          =   255
            Left            =   150
            TabIndex        =   30
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label6 
            Caption         =   "Bairro"
            Height          =   255
            Left            =   5550
            TabIndex        =   29
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label7 
            Caption         =   "Cidade"
            Height          =   255
            Left            =   7290
            TabIndex        =   28
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label Label8 
            Caption         =   "CEP"
            Height          =   255
            Left            =   165
            TabIndex        =   27
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label9 
            Caption         =   "Fone"
            Height          =   255
            Left            =   1470
            TabIndex        =   26
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label10 
            Caption         =   "Celular"
            Height          =   255
            Left            =   2760
            TabIndex        =   25
            Top             =   1725
            Width           =   705
         End
         Begin VB.Label Label11 
            Caption         =   "Data Aniversário"
            Height          =   255
            Left            =   4050
            TabIndex        =   18
            Top             =   1725
            Width           =   1350
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Pontuação Acumulada"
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
         Left            =   180
         TabIndex        =   2
         Top             =   60
         Width           =   9015
         Begin VB.Frame fraSenha 
            Caption         =   "Identificação do Cartão"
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
            Left            =   4185
            TabIndex        =   80
            Top             =   2910
            Visible         =   0   'False
            Width           =   2910
            Begin VB.TextBox txtSenhaCartao 
               BackColor       =   &H00FFFFFF&
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   795
               PasswordChar    =   "#"
               TabIndex        =   81
               Top             =   390
               Width           =   1905
            End
            Begin VB.Label Label28 
               Caption         =   "Senha"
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
               Left            =   150
               TabIndex        =   82
               Top             =   405
               Width           =   1095
            End
         End
         Begin VB.CommandButton cmdEscolherCartao 
            Caption         =   "Escolher Cartão"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   600
            Left            =   7155
            TabIndex        =   39
            Top             =   3120
            Visible         =   0   'False
            Width           =   1770
         End
         Begin VB.Label lblPontuacao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   72
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2430
            Left            =   150
            TabIndex        =   6
            Top             =   720
            Width           =   8685
         End
      End
      Begin VB.Label Dependentes 
         Caption         =   "Dependentes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   -74790
         TabIndex        =   79
         Top             =   240
         Width           =   1440
      End
   End
   Begin VB.TextBox txtCliente 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   2670
      TabIndex        =   1
      Top             =   1185
      Width           =   6885
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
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
      Left            =   8190
      TabIndex        =   5
      Top             =   6270
      Width           =   1410
   End
   Begin VB.Label lblNomeCartao 
      BackStyle       =   0  'Transparent
      Caption         =   "CARTÃO FIDELIDADE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   630
      Left            =   60
      TabIndex        =   3
      Top             =   270
      Width           =   9495
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   7260
      Left            =   -60
      Picture         =   "frmConsultarCartaoFidelidade.frx":00B9
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9765
   End
End
Attribute VB_Name = "frmConsultarPontuacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cDependente As New Cliente
Private cCliente As New Cliente
Private bIgnorarExcFormActive As Boolean
Function PrepararParaConsultar(cCartao As String)
On Error GoTo skdjsk
    Set cCliente = New Cliente
    cbOpcaoBusca.ListIndex = 0
    txtCliente = cCartao
    SSTab1.Tab = 0
    txtCliente.SetFocus
    txtCliente_LostFocus
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub cbDependentes_Click()
On Error GoTo kasjdkajdka

Dim cNomeDep As String
Dim cCartaoDep As String
cNomeDep = cbDependentes.List(cbDependentes.ListIndex)

cCartaoDep = Mid(cNomeDep, 3, InStr(cNomeDep, ")") - 4)

Set cDependente = ConsultarDependente("Número Cartão", cCartaoDep)
If cDependente.Codigo > 0 Then
   AtualizarDadosDependente cDependente
End If



Exit Sub
kasjdkajdka:
MsgBox Err.Description
End Sub

Private Sub cmdAlterarPontuacao_Click()
On Error GoTo kasjdkajdka

If IsNumeric(txtPontuacao) Then
    If Val(txtPontuacao) >= 0 Then
       If VerificaAcesso("Fid.AltPont") = 1 Then
            Dim cCartao As String
            cCartao = cCliente.cartaofidelidade
            If AlterarPontuacaoCartao(cCliente.Codigo, nLoja, cCliente.cartaofidelidade, CCur(txtPontuacao)) Then
               MsgBox "Pontuação alterada com sucesso", vbInformation, cNomeFormCartao
               PrepararParaConsultar cCartao
            End If
        Else
            MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
        End If
    Else
        MsgBox "O valor precisa ser maior que ou igua a ZERO", vbExclamation, cNomeFormCartao
    End If
Else
    MsgBox "Informe uma valor válido", vbExclamation, cNomeFormCartao
End If



Exit Sub
kasjdkajdka:
MsgBox Err.Description
End Sub

Private Sub cmdCancelarCartao_Click()
On Error GoTo skjdkasjk
Dim cMotivo As String


If cCliente.Codigo > 0 Then
    If VerificaAcesso("Fid.Cancelar") = 1 Then
        cMotivo = InputBox("Digite o motivo do cancelamento", "Cancelamento do Cartao")
        If Len(Trim(cMotivo)) > 0 Then
            If MsgBox("Confirma o cancelamento do CARTÃO ?", vbQuestion + vbYesNo, cNomeFormCartao) = vbYes Then
                
               If CancelarCartao(cCliente.Codigo, nLoja, cCliente.cartaofidelidade, cMotivo, "") Then
                  MsgBox "Cartão cancelado com sucesso", vbInformation, cNomeFormCartao
                  txtCliente_KeyPress 27
               Else
                  MsgBox "Não foi possivel cancelar o cartão", vbInformation, cNomeFormCartao
               End If
            End If
        End If
    Else
        MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
    End If
Else
    MsgBox "Selecione um cliente", vbExclamation, cNomeFormCartao
End If


Exit Sub
skjdkasjk:
MsgBox Err.Description
End Sub

Private Sub cmdDEPCancelarCartao_Click()
On Error GoTo skjdkasjk
Dim cMotivo As String


If cDependente.Codigo > 0 Then
    If VerificaAcesso("Fid.Cancelar") = 1 Then
        cMotivo = InputBox("Digite o motivo do cancelamento", "Cancelamento do Cartao")
        If Len(Trim(cMotivo)) > 0 Then
            If MsgBox("Confirma o cancelamento do CARTÃO ?", vbQuestion + vbYesNo, cNomeFormCartao) = vbYes Then
                
               If CancelarCartao(cDependente.Codigo, nLoja, cDependente.cartaofidelidade, cMotivo, "") Then
                  MsgBox "Cartão cancelado com sucesso", vbInformation, cNomeFormCartao
                  txtCliente_KeyPress 27
               Else
                  MsgBox "Não foi possivel cancelar o cartão", vbInformation, cNomeFormCartao
               End If
            End If
        End If
    Else
        MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
    End If
Else
    MsgBox "Selecione um dependente", vbExclamation, cNomeFormCartao
End If


Exit Sub
skjdkasjk:
MsgBox Err.Description

End Sub

Private Sub cmdEscolherCartao_Click()
On Error GoTo fkdsjkj

If cCliente.Codigo > 0 Then
    Dim rstTmp As New ADODB.Recordset
    Dim nLimiteBonus As Currency
    Set rstTmp = DadosLojas(nLoja)
    
    With rstTmp
        If .AbsolutePosition > 0 Then
           nLimiteBonus = IIf(IsNull(.Fields("limitebonus").Value), 0, .Fields("limitebonus").Value)
        End If
    End With
    If cCliente.Pontuacao >= nLimiteBonus Then
        MsgBox "Você atingiu e/ou ultrapassou o limite máximo [ " & nLimiteBonus & " ] para acúmulo do bonus" & vbCrLf & vbCrLf & "REALIZE O RESGATE !!!!", vbExclamation, cNomeFormCartao
        If VerificaAcesso("Fid.VdaAcimaLmt", , , "Venda Acima do Limite") <> 1 Then
            MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
           Exit Sub
        End If
    End If
    If VerificaAcesso("Fid.EscCartao", , , "Escolher Cartão Fidelidade") = 1 Then
        
        Set clRetornoCartaoFidelidade = New Collection
        
        
        'clRetornoCartaoFidelidade.Add "Venda", "Tipo"
        'clRetornoCartaoFidelidade.Add cCliente.Codigo, "Codigo"
        'clRetornoCartaoFidelidade.Add cCliente.Nome, "Nome"
        'clRetornoCartaoFidelidade.Add cCliente.Pontuacao, "SaldoAtual"
        'clRetornoCartaoFidelidade.Add cCliente.cartaofidelidade, " "
        'clRetornoCartaoFidelidade.Add cCliente.ChaveUnica, "Idunico"
        Set clRetornoCartaoFidelidade = SetarColecaoRetornoBusca(clRetornoCartaoFidelidade, cCliente)
        
        Unload Me
    Else
        MsgBox "Função não autorizada", vbInformation, cNomeFormCartao
    End If

End If



Exit Sub
fkdsjkj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
On Error GoTo dkfjdk

    Set clRetornoCartaoFidelidade = New Collection
    Unload Me

Exit Sub
dkfjdk:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdGravar_Click()
On Error GoTo kjdkfjdk

If MsgBox("Confirma os dados informados?", vbQuestion + vbYesNo, cNomeFormCartao) = vbNo Then Exit Sub


If Not ValidarDadosCliente(cCliente.Codigo) Then Exit Sub

Dim cClienteCadastro As New Cliente

Set cClienteCadastro = SetarValores()

If cCliente.Codigo = 0 Then
   If VerificaAcesso("Fid.Cadastro") = 1 Then
        If GravarCliente(cClienteCadastro, nLoja) Then
           MsgBox "Cliente cadastrado com sucesso!!!", vbInformation, cNomeFormCartao
           PrepararParaConsultar txtCartaoFidelidade
        Else
           MsgBox "Não foi possível cadastrar o Cliente !!!", vbExclamation, cNomeFormCartao
        End If
   Else
      MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
   End If
Else
    If VerificaAcesso("Fid.Alterar") = 1 Then
        If EditarCliente(cClienteCadastro, nLoja, cCliente.Codigo) Then
            MsgBox "Cliente alterado com sucesso!!!", vbInformation, cNomeFormCartao
            PrepararParaConsultar txtCartaoFidelidade
        Else
            MsgBox "Não foi possível alterar o Cliente !!!", vbExclamation, cNomeFormCartao
        End If
    Else
      MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
    End If
End If
Exit Sub
kjdkfjdk:
MsgBox Err.Description
End Sub
Function SetarValores() As Cliente
On Error GoTo skjskj

Dim cClienteCadastrar As New Cliente

With cClienteCadastrar
     .cartaofidelidade = txtCartaoFidelidade
     .Nome = txtNome
     .CPF = mskCPF
     .RG = mskRG
     .Endereco = txtEndereco
     .Bairro = txtBairro
     .Cidade = txtCidade
     .Cep = mskCEP
     .Fone = txtFone
     .Celular = txtCelular
     .DataAniversario = IIf(Not IsDate(mskDataNasc), CDate("01/01/01"), mskDataNasc)
     .Senha = txtSenha
End With

Set SetarValores = cClienteCadastrar

Exit Function
skjskj:
MsgBox Err.Description
End Function
Function DEP_SetarValores() As Cliente
On Error GoTo skjskj

Dim cClienteCadastrar As New Cliente

With cClienteCadastrar
     .Codigo = cDependente.Codigo
     .ChaveUnica = cDependente.ChaveUnica
     .cartaofidelidade = DEP_txtCartao
     .Nome = DEP_Nome
     .CPF = DEP_CPF
     .RG = DEP_RG
     .Endereco = DEP_Endereco
     .Bairro = DEP_Bairro
     .Cidade = DEP_Cidade
     .Cep = DEP_Cep
     .Fone = DEP_Fone
     .Celular = DEP_Celular
     .DataAniversario = IIf(Not IsDate(DEP_Aniver), CDate("01/01/01"), DEP_Aniver)
     .Senha = DEP_Senha
End With

Set DEP_SetarValores = cClienteCadastrar

Exit Function
skjskj:
MsgBox Err.Description
End Function

Function ValidarDadosCliente(Optional nCodigoCliente As Double) As Boolean
On Error GoTo kdfjdkj


If Len(Trim(txtCartaoFidelidade)) = 0 Then
   MsgBox "Informe o cartão fidelidade", vbExclamation, cNomeFormCartao
   txtCartaoFidelidade.SetFocus
   Exit Function
End If

If Len(Trim(txtNome)) = 0 Then
   MsgBox "Informe o nome do cliente", vbExclamation, cNomeFormCartao
   txtNome.SetFocus
   Exit Function
End If

If Len(Trim(mskCPF)) = 0 Then
   MsgBox "Informe o CPF do cliente", vbExclamation, cNomeFormCartao
   mskCPF.SetFocus
   Exit Function
End If
Dim cClienteBusca As Cliente
Set cClienteBusca = ConsultarCliente("Número Cartão", txtCartaoFidelidade, nCodigoCliente)
If cClienteBusca.Codigo > 0 Then
   MsgBox "Cartão já utilizado com o cliente :" & cClienteBusca.Nome & " - CPF: " & cClienteBusca.CPF, vbExclamation, cNomeFormCartao
   Exit Function
End If

Set cClienteBusca = ConsultarCliente("CPF", mskCPF, nCodigoCliente)

If cClienteBusca.Codigo > 0 Then
   MsgBox "O CPF já utilizado com o cliente :" & cClienteBusca.Nome & " - Cartão : " & cClienteBusca.cartaofidelidade, vbExclamation, cNomeFormCartao
   Exit Function
End If

ValidarDadosCliente = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function
Function ValidarDados_Dependente(Optional nCodigoCliente As Double) As Boolean
On Error GoTo kdfjdkj


If Len(Trim(DEP_txtCartao)) = 0 Then
   MsgBox "Informe o cartão fidelidade", vbExclamation, cNomeFormCartao
   DEP_txtCartao.SetFocus
   Exit Function
End If

If Len(Trim(DEP_Nome)) = 0 Then
   MsgBox "Informe o nome do dependente", vbExclamation, cNomeFormCartao
   DEP_Nome.SetFocus
   Exit Function
End If

If Len(Trim(DEP_CPF)) = 0 Then
   MsgBox "Informe o CPF do dependente", vbExclamation, cNomeFormCartao
   DEP_CPF.SetFocus
   Exit Function
End If

Dim cClienteBusca As Cliente
Set cClienteBusca = ConsultarDependente("Número Cartão", DEP_txtCartao, nCodigoCliente)
If cClienteBusca.Codigo > 0 Then
   MsgBox "Cartão já utilizado com o dependente :" & cClienteBusca.Nome & " - CPF: " & cClienteBusca.CPF, vbExclamation, cNomeFormCartao
   Exit Function
End If

Set cClienteBusca = ConsultarCliente("CPF", DEP_CPF, nCodigoCliente)

If cClienteBusca.Codigo > 0 Then
   MsgBox "O CPF já utilizado com o dependente :" & cClienteBusca.Nome & " - Cartão : " & cClienteBusca.cartaofidelidade, vbExclamation, cNomeFormCartao
   Exit Function
End If

ValidarDados_Dependente = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Private Sub Command3_Click()

End Sub

Private Sub cmdGravarDep_Click()
On Error GoTo kjdkfjdk

If MsgBox("Confirma os dados informados?", vbQuestion + vbYesNo, cNomeFormCartao) = vbNo Then Exit Sub


If Not ValidarDados_Dependente(cDependente.Codigo) Then Exit Sub

'Dim cClienteCadastro As New Cliente

Set cDependente = DEP_SetarValores()

If cDependente.Codigo = 0 Then
   If VerificaAcesso("Fid.Cadastro") = 1 Then
        If GravarCliente(cDependente, nLoja, cCliente.ChaveUnica) Then
           MsgBox "Dependente cadastrado com sucesso!!!", vbInformation, cNomeFormCartao
           InicializarDep_UI
           PrepararParaConsultar txtCartaoFidelidade
        Else
           MsgBox "Não foi possível cadastrar o dependente !!!", vbExclamation, cNomeFormCartao
        End If
   Else
      MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
   End If
Else
    If VerificaAcesso("Fid.Alterar") = 1 Then
        If EditarCliente(cDependente, nLoja, cDependente.ChaveUnica) Then
            MsgBox "Dependente alterado com sucesso!!!", vbInformation, cNomeFormCartao
            InicializarDep_UI
            PrepararParaConsultar txtCartaoFidelidade
        Else
            MsgBox "Não foi possível alterar o Dependente !!!", vbExclamation, cNomeFormCartao
        End If
    Else
      MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
    End If
End If
Exit Sub
kjdkfjdk:
MsgBox Err.Description

End Sub

Private Sub cmdLimpar_Click()
On Error GoTo dfjdkjk

txtCartaoFidelidade = ""
txtNome = ""
mskCPF = ""
mskRG = ""
txtEndereco = ""
txtCidade = ""
txtBairro = ""
mskCEP = ""
txtFone = ""
txtCelular = ""
mskDataNasc = ""
txtSenha = ""
Exit Sub
dfjdkjk:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()

End Sub

Private Sub cmdResgatar_Click()
On Error GoTo sdjskj

If IsNumeric(txtValorResgate) Then
   If CCur(txtValorResgate) > 0 Then
        If CCur(txtValorResgate) <= cCliente.Pontuacao Then
            If VerificaAcesso("Fid.Resgate") = 1 Then
                If MsgBox("Confirma o resgate do valor informado?", vbQuestion + vbYesNo, cNomeFormCartao) = vbYes Then
                    Set clRetornoCartaoFidelidade = New Collection
                    clRetornoCartaoFidelidade.Add "Resgate", "Tipo"
                    clRetornoCartaoFidelidade.Add cCliente.Codigo, "Codigo"
                    clRetornoCartaoFidelidade.Add cCliente.Nome, "Nome"
                    clRetornoCartaoFidelidade.Add cCliente.Pontuacao, "SaldoAtual"
                    clRetornoCartaoFidelidade.Add cCliente.cartaofidelidade, "CartaoFidelidade"
                    clRetornoCartaoFidelidade.Add CCur(txtValorResgate), "ValorResgate"
                    clRetornoCartaoFidelidade.Add CodUsuario, "Caixa"
                    clRetornoCartaoFidelidade.Add nUsuarioAutorizador, "Autorizado"
                    clRetornoCartaoFidelidade.Add cCliente.ChaveUnica, "Idunico"
                    
                    Unload Me
                End If
            Else
                MsgBox "Função não autorizada", vbExclamation, cNomeFormCartao
            End If
        Else
            MsgBox "O valor não pode ser maior que o saldo disponível", vbExclamation, cNomeFormCartao
            txtValorResgate = cCliente.Pontuacao
            txtValorResgate.SetFocus
        End If
   Else
      MsgBox "O valor precisa ser maior que Zero", vbExclamation, cNomeFormCartao
      txtValorResgate.SetFocus
   End If
Else
    MsgBox "Informe um valor válido", vbExclamation, cNomeFormCartao
    txtValorResgate = cCliente.Pontuacao
    txtValorResgate.SetFocus
End If

Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub DEP_Aniver_GotFocus()
DEP_Aniver.Mask = "99/99/99"
End Sub

Private Sub DEP_Aniver_LostFocus()
DEP_Aniver.Mask = ""
End Sub

Private Sub DEP_Cep_GotFocus()
DEP_Cep.Mask = "99.999-999"
End Sub

Private Sub DEP_Cep_LostFocus()
DEP_Cep.Mask = ""
End Sub

Private Sub DEP_CPF_GotFocus()
DEP_CPF.Mask = "999.999.999-99"
End Sub

Private Sub DEP_CPF_LostFocus()
DEP_CPF.Mask = ""
End Sub

Private Sub Form_Activate()
On Error GoTo kfjdk

If Not bIgnorarExcFormActive Then
  cbOpcaoBusca.ListIndex = 0
  lblNomeCartao = cNomeFormCartao
  bIgnorarExcFormActive = True
  SSTab1.Tab = 0
  If Len(Trim(cCodigoCartaoFidelidadeConsultar)) > 0 Then
     txtCliente = cCodigoCartaoFidelidadeConsultar
     txtCliente_LostFocus
     cmdEscolherCartao.SetFocus
  Else
     txtCliente.SetFocus
  End If
  
End If

Exit Sub
kfjdk:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(Keyascii As Integer)
If Keyascii = 13 Then
   SendKeys "{tab}"
Else
    ProcessarTeclas Keyascii
End If
End Sub

Private Sub Form_Load()
getDAO.AbrirConexaoUniversal True
bIgnorarExcFormActive = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo kfjdkjk

    Set cCliente = New Cliente
    bIgnorarExcFormActive = True
    getDAO.FechaConexaoUniversal , True
    cCodigoCartaoFidelidadeConsultar = ""
    
Exit Sub
kfjdkjk:
MsgBox Err.Description
End Sub

Private Sub mskCEP_GotFocus()
mskCEP.Mask = "99.999-999"
End Sub

Private Sub mskCEP_LostFocus()
mskCEP.Mask = ""
End Sub

Private Sub mskCPF_GotFocus()
mskCPF.Mask = "999.999.999-99"
End Sub

Private Sub mskCPF_LostFocus()
mskCPF.Mask = ""
End Sub

Private Sub mskDataNasc_GotFocus()
mskDataNasc.Mask = "99/99/99"
End Sub

Private Sub mskDataNasc_LostFocus()
mskDataNasc.Mask = ""
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo sfkjdjk

    If SSTab1.Tab = 1 Or SSTab1.Tab = 3 Then
       If cCliente.Codigo = 0 Then
          MsgBox "Selecione um cliente", vbInformation, cNomeFormCartao
          SSTab1.Tab = 0
          txtCliente = ""
          cmdEscolherCartao.Visible = False
          txtCliente.SetFocus
       Else
          If SSTab1.Tab = 3 Then
              txtPontuacao = cCliente.Pontuacao
              txtPontuacao.SetFocus
          ElseIf SSTab1.Tab = 1 Then
                 If cCliente.CodigoClienteResp > 0 Then
                    MsgBox "Somente o titular pode efetuar o resgate", vbExclamation, cNomeFormCartao
                    If cmdEscolherCartao.Value Then
                       cmdEscolherCartao.SetFocus
                    Else
                        If fraSenha.Visible Then
                           txtSenhaCartao.SetFocus
                        Else
                            ProcessarTeclas 27
                        End If
                    End If
                    SSTab1.Tab = 0
                 Else
                    txtSaldoDisponivel = cCliente.Pontuacao
                    txtValorResgate = cCliente.Pontuacao
                    AtualizaGridResgates
                    txtValorResgate.SetFocus
                 End If
                 
          End If
       End If
    ElseIf SSTab1.Tab = 2 Then
        AtualizarDadosCliente cCliente
        txtCartaoFidelidade.SetFocus
    ElseIf SSTab1.Tab = 4 Then
           If cCliente.Codigo = 0 Then
              MsgBox "Informe o cliente primeiro", vbInformation, cNomeFormCartao
              txtCliente.SetFocus
              SSTab1.Tab = 0
           Else
              If cCliente.CodigoClienteResp > 0 Then
                 MsgBox "Este cartão ja pertence a um dependente", vbExclamation, cNomeFormCartao
                 'cmdEscolherCartao.SetFocus
                 If cmdEscolherCartao.Value Then
                       cmdEscolherCartao.SetFocus
                    Else
                        If fraSenha.Visible Then
                           txtSenhaCartao.SetFocus
                        Else
                            ProcessarTeclas 27
                        End If
                 End If
                 SSTab1.Tab = 0
              Else
                 InicializarDep_UI
                 DEP_txtCartao.SetFocus
              End If
           End If
           
           
    End If

Exit Sub
sfkjdjk:
MsgBox Err.Description
 
End Sub
Function InicializarDep_UI() As Boolean
On Error GoTo sfkjdjk

Dim rstTmpDep As ADODB.Recordset
Set rstTmpDep = ConsultarDependentes(cCliente.ChaveUnica)
With rstTmpDep
     If .RecordCount > 0 Then
        cbDependentes.Clear
        While Not .EOF
        
                    cbDependentes.AddItem "( " & .Fields("cartaofidelidade").Value & " ) - " & .Fields("Nome").Value
                    
                   .MoveNext
        Wend
        
        If cbDependentes.ListCount > 0 Then
           cbDependentes.ListIndex = 0
        End If
        
     End If
End With




Exit Function
sfkjdjk:
MsgBox Err.Description
End Function

Private Sub txtCliente_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub txtCliente_KeyPress(Keyascii As Integer)
On Error GoTo dkfjdkfj
    
    If Keyascii = 13 Then
      If Len(Trim(txtCliente)) > 0 Then SendKeys "{tab}"
    Else
        ProcessarTeclas Keyascii
    End If
    
Exit Sub
dkfjdkfj:
MsgBox Err.Description
End Sub

Private Sub txtCliente_LostFocus()
On Error GoTo asdkajsd

Me.KeyPreview = True

If cCliente.Codigo = 0 Then
    If Len(Trim(txtCliente)) > 0 Then
        Set cCliente = ConsultarCliente(cbOpcaoBusca, txtCliente)
        If cCliente.Codigo > 0 Then
           If cCliente.StatusCartao = 1 Then
               MsgBox "CARTÃO CANCELADO " & IIf(Len(Trim(cCliente.ObsStatusCartao)) > 0, vbCrLf & vbCrLf & "NOME: " & cCliente.Nome & vbCrLf & "MOTIVO: " & cCliente.ObsStatusCartao, ""), vbInformation, cNomeFormCartao
               txtCliente_KeyPress 27
           Else
              txtCliente = cCliente.cartaofidelidade & " - " & cCliente.Nome
              lblPontuacao = Format(cCliente.Pontuacao, "##,##0.00")
              'If Len(Trim(cCliente.Senha)) > 0 Then
              '   fraSenha.Visible = True
              '   txtSenhaCartao.SetFocus
              '   cmdEscolherCartao.Visible = False
              'Else
                 fraSenha.Visible = False
                 cmdEscolherCartao.Visible = True
                 cmdEscolherCartao.SetFocus
              'End If
           End If
        Else
            MsgBox "Cliente não Localizado", vbExclamation, cNomeFormCartao
            SSTab1.Tab = 0
            txtCliente = ""
            txtCliente.SetFocus
            cmdEscolherCartao.Visible = False
        End If
    End If
End If

Exit Sub
asdkajsd:
MsgBox Err.Description
End Sub


Function ProcessarTeclas(Keyascii As Integer)
On Error GoTo fkdjfkjd

If Keyascii = 27 Then
   If Len(Trim(txtCliente)) > 0 Then
      txtCliente = ""
      lblPontuacao = ""
      Set cCliente = New Cliente
      AtualizarDadosCliente cCliente
      SSTab1.Tab = 0
      txtCliente.SetFocus
      cmdEscolherCartao.Visible = False
      Keyascii = 0
   Else
      
      Unload Me
   End If
End If
      
Exit Function
fkdjfkjd:
MsgBox Err.Description

End Function


Function AtualizarDadosCliente(cClienteSelecionado As Cliente) As Boolean
On Error GoTo kdjskdjsk

With cClienteSelecionado
     txtCartaoFidelidade = .cartaofidelidade
     txtNome = .Nome
     mskCPF.Mask = ""
     mskCPF = .CPF
     mskRG = .RG
     txtEndereco = .Endereco
     txtBairro = .Bairro
     txtCidade = .Cidade
     mskCEP.Mask = ""
     mskCEP = .Cep
     txtFone = .Fone
     txtCelular = .Celular
     mskDataNasc.Mask = ""
     mskDataNasc = .DataAniversario
     txtSenha = .Senha
End With



AtualizarDadosCliente = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function AtualizarDadosDependente(cClienteSelecionado As Cliente) As Boolean
On Error GoTo kdjskdjsk

With cClienteSelecionado
     
     DEP_txtCartao = .cartaofidelidade
     DEP_Nome = .Nome
     DEP_CPF.Mask = ""
     DEP_CPF = .CPF
     DEP_RG = .RG
     DEP_Endereco = .Endereco
     DEP_Bairro = .Bairro
     DEP_Cidade = .Cidade
     DEP_Cep.Mask = ""
     DEP_Cep = .Cep
     DEP_Fone = .Fone
     DEP_Celular = .Celular
     DEP_Aniver.Mask = ""
     DEP_Aniver = .DataAniversario
     DEP_Senha = .Senha
End With


AtualizarDadosDependente = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function


Function GravarCliente(cClienteCadastrar As Cliente, nCodigoLojaCliente As Integer, Optional nCodigoClientePrincipal As Double) As Boolean
On Error GoTo dfjkdjk
Dim bRetorno As Boolean

getDAO.IniciarTransaction

bRetorno = GravarCliente_Acao(cClienteCadastrar, nCodigoLojaCliente, nCodigoClientePrincipal)

If bRetorno Then
    getDAO.GravarTransacao
Else
    getDAO.DefazerTransacao
End If

GravarCliente = bRetorno

Exit Function
dfjkdjk:
MsgBox Err.Description
End Function

Function GravarCliente_Acao(cClienteCadastrar As Cliente, nCodigoLojaCliente As Integer, Optional nCodigoClientePrincipal As Double) As Boolean
On Error GoTo dfjkdjk
Dim bRetorno As Boolean
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String
Dim nCodigoCliente As Double



'cStringSQL = "select isnull(max(codigo),0)+1 ProximoCliente  from  clientes (updlock) where loja=" & nCodigoLojaCliente

'Set rstTmp = getDAO.GerarResultSet(cStringSQL)

nCodigoCliente = GerarNovoCodigoCLiente_Acao(nCodigoLojaCliente)

With cClienteCadastrar
    cStringSQL = "insert into clientes (IDUNICO,codigo,cartaofidelidade,loja,nome,cpf,rg,endereco,bairro,cidade,cep,fone1,celular,nasc,senha " & IIf(nCodigoClientePrincipal > 0, ",codigoclienteresp", "") & " ) values " & _
    "(" & nCodigoCliente & "," & nCodigoCliente & ",'" & .cartaofidelidade & "'," & nLoja & ",'" & .Nome & "','" & .CPF & "','" & .RG & "','" & .Endereco & "','" & .Bairro & "','" & .Cidade & "','" & .Cep & "','" & .Fone & "','" & .Celular & "','" & Format(.DataAniversario, "mm/dd/yy") & "','" & .Senha & "' " & IIf(nCodigoClientePrincipal > 0, "," & nCodigoClientePrincipal, "") & " ) "
End With

bRetorno = getDAO.ExecutaSQL(cStringSQL)

GravarCliente_Acao = bRetorno

Exit Function
dfjkdjk:
MsgBox Err.Description
End Function



Function EditarCliente(cClienteCadastrar As Cliente, nLoja As Integer, nChaveUnica As Double) As Boolean
On Error GoTo dfjkdjk

Dim cStringSQL As String

With cClienteCadastrar
    cStringSQL = "update clientes set " & _
    "senha='" & .Senha & "',cartaofidelidade='" & .cartaofidelidade & "',loja=" & nLoja & ",nome='" & .Nome & "',cpf='" & .CPF & "',rg='" & .RG & "',endereco='" & .Endereco & "',bairro='" & .Bairro & "',cidade='" & .Cidade & "',cep='" & .Cep & "',fone1='" & .Fone & "',celular='" & .Celular & "',nasc='" & Format(.DataAniversario, "mm/dd/yy") & "' where idunico=" & nChaveUnica
End With

EditarCliente = getDAO.ExecutaSQL(cStringSQL)

Exit Function
dfjkdjk:
MsgBox Err.Description
End Function
Function CancelarCartao(nCodigoCliente As Double, nLojaClienteCancelar As Integer, cCodigoCartao As String, cMotivo As String, cSenha As String) As Boolean
On Error GoTo DKFJDKJ

Dim cStringSQL As String

cStringSQL = "update clientes set  statuscartao=1,obsstatuscartao='" & cMotivo & "' where cartaofidelidade='" & cCodigoCartao & "' and codigo=" & nCodigoCliente & " and loja=" & nLojaClienteCancelar

If getDAO.ExecutaSQL(cStringSQL) Then
   CancelarCartao = True
End If

Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function
Function AlterarPontuacaoCartao(nCodigoCliente As Double, nLojaClienteCancelar As Integer, cCodigoCartao As String, nPontuacao As Currency) As Boolean
On Error GoTo DKFJDKJ

Dim cStringSQL As String

cStringSQL = "update clientes set pontuacao=" & Replace(nPontuacao, ",", ".") & " where cartaofidelidade='" & cCodigoCartao & "' and codigo=" & nCodigoCliente & " and loja=" & nLojaClienteCancelar

If getDAO.ExecutaSQL(cStringSQL) Then
   AlterarPontuacaoCartao = True
End If

Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function


Private Sub txtPontuacao_GotFocus()
txtPontuacao.SelStart = 0
txtPontuacao.SelLength = Len(txtPontuacao)

End Sub

Private Sub txtSenhaCartao_GotFocus()
txtSenhaCartao.BackColor = &HC0FFFF
txtSenhaCartao = ""
End Sub

Private Sub txtSenhaCartao_LostFocus()
On Error GoTo kjksjkjsd

txtSenhaCartao.BackColor = &HFFFFFF
If Len(Trim(txtSenhaCartao)) > 0 Then
    If UCase(LTrim(RTrim(txtSenhaCartao))) = UCase(LTrim(RTrim(cCliente.Senha))) Then
       cmdEscolherCartao.Visible = True
       cmdEscolherCartao.SetFocus
       fraSenha.Visible = False
    Else
       MsgBox "SENHA INVÁLIDA", vbExclamation, cNomeFormCartao
       txtSenhaCartao = ""
       txtSenhaCartao.SetFocus
    End If
Else
    fraSenha.Visible = False
    'ProcessarTeclas 27
End If
Exit Sub
kjksjkjsd:
MsgBox Err.Description

End Sub

Private Sub txtValorResgate_GotFocus()
txtValorResgate.SelStart = 0
txtValorResgate.SelLength = Len(txtValorResgate)
End Sub

Function AtualizaGridResgates() As Boolean
On Error GoTo kjksjkjsd

Dim cStringSQL As String

cStringSQL = "select data,valor, " & _
    "(select nome from usuario where codigo=ccr.caixa) caixa, " & _
    "(select nome from usuario where codigo=ccr.autorizado) autorizado " & _
    "from clientes_cartao_resgate ccr where ccr.cliente =" & cCliente.ChaveUnica


Set dbgResgates.DataSource = dDao.GerarResultSet(cStringSQL)

AtualizaGridResgates = True

Exit Function
kjksjkjsd:
MsgBox Err.Description
End Function

Function GerarNovoCodigoCLiente_Acao(nCodigoLoja As Integer) As Double
On Error GoTo asdahsdjsah
Dim nCodigoNovoCLiente As Double
Dim nTamanhoCodigoLoja As Integer
Dim cnCommand As New ADODB.Command

nTamanhoCodigoLoja = getDAO.GerarResultSet("select isnull(tamanhocodigocliente,0) tamanhocodigocliente from lojas where codigo=" & nCodigoLoja).Fields("tamanhocodigocliente").Value

nCodigoNovoCLiente = GerarNovoCodigoTabela(getDAO.GetObjetoConexao.ConnectionString, "clientes", True)

If nCodigoNovoCLiente > 0 Then
   nCodigoNovoCLiente = CStr(nCodigoLoja) & String(IIf(nTamanhoCodigoLoja = 0, 7, nTamanhoCodigoLoja) - Len(CStr(nCodigoNovoCLiente)), "0") & nCodigoNovoCLiente
   'dDaoDinnamuSCliente.ExecutaSQL ("insert into clientes(idunico,codigo,loja) values (" & nCodigoNovoCLiente & "," & nCodigoNovoCLiente & "," & nCodigoLoja & ")")
End If

GerarNovoCodigoCLiente_Acao = nCodigoNovoCLiente

Exit Function
asdahsdjsah:
MsgBox Err.Description
Resume Next

End Function




