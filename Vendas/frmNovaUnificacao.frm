VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmNovaUnificacao 
   Caption         =   "Vendas Unificadas"
   ClientHeight    =   8475
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8475
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1605
      Left            =   0
      TabIndex        =   22
      Top             =   6825
      Width           =   6540
      Begin MSMask.MaskEdBox mskDescOp 
         Height          =   330
         Left            =   4290
         TabIndex        =   23
         Top             =   495
         Visible         =   0   'False
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame6 
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   1380
         Left            =   60
         TabIndex        =   24
         Top             =   180
         Width           =   6435
         Begin MSAdodcLib.Adodc data1 
            Height          =   390
            Left            =   3000
            Top             =   930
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
         Begin MSMask.MaskEdBox mskTotalBruto 
            Height          =   330
            Left            =   45
            TabIndex        =   25
            Top             =   285
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskTotDescConcedidos 
            Height          =   330
            Left            =   2190
            TabIndex        =   26
            Top             =   285
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskValorLiquido 
            Height          =   600
            Left            =   4230
            TabIndex        =   27
            Top             =   735
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   1058
            _Version        =   393216
            Appearance      =   0
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            Caption         =   "( - ) DESC UNIF ($) (F6)"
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
            Left            =   3870
            TabIndex        =   31
            Top             =   60
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Label Label6 
            Caption         =   "( = ) VALOR LIQUIDO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   135
            TabIndex        =   30
            Top             =   900
            Width           =   3855
         End
         Begin VB.Label Label4 
            Caption         =   "( - ) DESC.CONCEDIDOS"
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
            Left            =   1785
            TabIndex        =   29
            Top             =   0
            Width           =   2160
         End
         Begin VB.Label Label3 
            Caption         =   "TOTAL BRUTO"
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
            Left            =   45
            TabIndex        =   28
            Top             =   0
            Width           =   1620
         End
      End
   End
   Begin VB.Frame framOp 
      Caption         =   "Operações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1620
      Left            =   6585
      TabIndex        =   17
      Top             =   6810
      Width           =   5220
      Begin VB.CommandButton cmdPesquisar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "E&xtornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   3930
         Picture         =   "frmNovaUnificacao.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   285
         Width           =   1095
      End
      Begin VB.CommandButton cmdGravarUnificacao 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Efetivar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   2715
         Picture         =   "frmNovaUnificacao.frx":03FE
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   300
         Width           =   1095
      End
      Begin VB.CommandButton cmdLimpar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Limpar"
         Height          =   1035
         Left            =   210
         Picture         =   "frmNovaUnificacao.frx":1F40
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   315
         Width           =   1095
      End
      Begin VB.CommandButton cmdPesquisarUnificacao 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Pesquisar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   1425
         Picture         =   "frmNovaUnificacao.frx":3102
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   300
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dados da Unificação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   0
      TabIndex        =   12
      Top             =   -15
      Width           =   11820
      Begin VB.TextBox txtOperador 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   3690
         Locked          =   -1  'True
         TabIndex        =   71
         Top             =   540
         Width           =   1515
      End
      Begin VB.TextBox txtCaixa 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   3690
         Locked          =   -1  'True
         TabIndex        =   69
         Top             =   180
         Width           =   1515
      End
      Begin MSComCtl2.DTPicker txtDataOp 
         Height          =   330
         Left            =   1800
         TabIndex        =   33
         Top             =   525
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   582
         _Version        =   393216
         Format          =   92995585
         CurrentDate     =   40997
      End
      Begin VB.CommandButton cmdLocalizarCliente 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Cliente"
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
         Left            =   5280
         Picture         =   "frmNovaUnificacao.frx":492C
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   105
         Width           =   990
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Left            =   6300
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   1  'Horizontal
         TabIndex        =   2
         Top             =   120
         Width           =   5400
      End
      Begin VB.TextBox txtCodigoOperacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   210
         Width           =   1140
      End
      Begin VB.Label Label20 
         Caption         =   "OP.:"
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
         Left            =   2985
         TabIndex        =   72
         Top             =   570
         Width           =   1635
      End
      Begin VB.Label Label19 
         Caption         =   "CAIXA"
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
         Left            =   2985
         TabIndex        =   70
         Top             =   210
         Width           =   1635
      End
      Begin VB.Label Label1 
         Caption         =   "COD. OPERAÇÃO"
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
         TabIndex        =   14
         Top             =   255
         Width           =   1635
      End
      Begin VB.Label Label2 
         Caption         =   "DATA OPERAÇÃO"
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
         TabIndex        =   13
         Top             =   585
         Width           =   1830
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5865
      Left            =   0
      TabIndex        =   10
      Top             =   915
      Width           =   11835
      _ExtentX        =   20876
      _ExtentY        =   10345
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&1 - Documentos Envolvidos"
      TabPicture(0)   =   "frmNovaUnificacao.frx":5A0E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame5"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "&2 - Forma de Pagamento"
      TabPicture(1)   =   "frmNovaUnificacao.frx":5A2A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "SSTab2"
      Tab(1).ControlCount=   1
      Begin TabDlg.SSTab SSTab2 
         Height          =   5280
         Left            =   -74910
         TabIndex        =   35
         Top             =   435
         Width           =   11610
         _ExtentX        =   20479
         _ExtentY        =   9313
         _Version        =   393216
         Style           =   1
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   " Recebimento"
         TabPicture(0)   =   "frmNovaUnificacao.frx":5A46
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame9"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Frame8"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Frame7"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).ControlCount=   3
         TabCaption(1)   =   " Cheque"
         TabPicture(1)   =   "frmNovaUnificacao.frx":5CBC
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "fraCheques"
         Tab(1).Control(1)=   "frameCheques"
         Tab(1).ControlCount=   2
         Begin VB.Frame fraCheques 
            Caption         =   "Detalhes do Cheque"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4320
            Left            =   -68040
            TabIndex        =   59
            Top             =   480
            Width           =   4365
            Begin VB.CommandButton cmdAutorizados 
               Caption         =   "..."
               Height          =   300
               Left            =   3735
               TabIndex        =   74
               Top             =   2040
               Width           =   420
            End
            Begin VB.CommandButton cmdCancelarCheque 
               Caption         =   "Cancelar"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   570
               Left            =   2400
               TabIndex        =   73
               Top             =   3390
               Width           =   1815
            End
            Begin MSMask.MaskEdBox mskDataVencimento 
               DataField       =   "Vencimento"
               Height          =   300
               Left            =   930
               TabIndex        =   50
               Top             =   525
               Width           =   1200
               _ExtentX        =   2117
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   16777215
               Format          =   "dd-mm-yyyy"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdConfirmarCheque 
               Caption         =   "Confirmar"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   570
               Left            =   180
               TabIndex        =   58
               Top             =   3420
               Width           =   1815
            End
            Begin VB.Frame Frame12 
               Height          =   165
               Left            =   45
               TabIndex        =   68
               Top             =   3000
               Width           =   4275
            End
            Begin VB.TextBox txtCPF 
               BackColor       =   &H00E0E0E0&
               DataField       =   "CPFTitular"
               Enabled         =   0   'False
               Height          =   285
               Left            =   960
               TabIndex        =   56
               Top             =   2070
               Width           =   2790
            End
            Begin VB.TextBox txtTitular 
               BackColor       =   &H00E0E0E0&
               DataField       =   "Titular"
               DataSource      =   "titular"
               Enabled         =   0   'False
               Height          =   315
               Left            =   960
               TabIndex        =   57
               Top             =   2550
               Width           =   3180
            End
            Begin VB.TextBox txtConta 
               DataField       =   "conta"
               Height          =   315
               Left            =   2955
               TabIndex        =   55
               Top             =   1545
               Width           =   1185
            End
            Begin VB.TextBox txtAgencia 
               DataField       =   "agencia"
               Height          =   315
               Left            =   960
               TabIndex        =   54
               Top             =   1575
               Width           =   1185
            End
            Begin VB.TextBox txtBanco 
               DataField       =   "banco"
               Height          =   315
               Left            =   2970
               TabIndex        =   53
               Top             =   1050
               Width           =   1185
            End
            Begin VB.TextBox txtNumero 
               DataField       =   "numero"
               Height          =   315
               Left            =   960
               TabIndex        =   52
               Top             =   1050
               Width           =   1185
            End
            Begin MSMask.MaskEdBox mskValor 
               DataField       =   "valor"
               Height          =   300
               Left            =   2970
               TabIndex        =   51
               Top             =   495
               Width           =   1200
               _ExtentX        =   2117
               _ExtentY        =   529
               _Version        =   393216
               PromptChar      =   "_"
            End
            Begin VB.Label Label18 
               Caption         =   "Titular"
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
               Left            =   105
               TabIndex        =   67
               Top             =   2595
               Width           =   810
            End
            Begin VB.Label Label17 
               Caption         =   "Identif. Titular"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   435
               Left            =   105
               TabIndex        =   66
               Top             =   2010
               Width           =   885
            End
            Begin VB.Label Label16 
               Caption         =   "Conta"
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
               Left            =   2250
               TabIndex        =   65
               Top             =   1590
               Width           =   810
            End
            Begin VB.Label Label15 
               Caption         =   "Agencia"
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
               Left            =   105
               TabIndex        =   64
               Top             =   1650
               Width           =   810
            End
            Begin VB.Label Label14 
               Caption         =   "Banco"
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
               Left            =   2250
               TabIndex        =   63
               Top             =   1095
               Width           =   810
            End
            Begin VB.Label Label13 
               Caption         =   "Numero"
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
               Left            =   105
               TabIndex        =   62
               Top             =   1125
               Width           =   810
            End
            Begin VB.Label Label8 
               Caption         =   "Valor"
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
               Left            =   2250
               TabIndex        =   61
               Top             =   540
               Width           =   1065
            End
            Begin VB.Label Label7 
               Caption         =   "Vencto"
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
               Left            =   105
               TabIndex        =   60
               Top             =   555
               Width           =   630
            End
         End
         Begin VB.Frame frameCheques 
            Caption         =   "Lista de Cheques"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4335
            Left            =   -74865
            TabIndex        =   48
            Top             =   525
            Width           =   6750
            Begin MSDataGridLib.DataGrid dbgCheques 
               Height          =   3750
               Left            =   105
               TabIndex        =   49
               Top             =   330
               Width           =   6465
               _ExtentX        =   11404
               _ExtentY        =   6615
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
               ColumnCount     =   5
               BeginProperty Column00 
                  DataField       =   "parcela"
                  Caption         =   "Seq"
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
                  DataField       =   "Banco"
                  Caption         =   "Banco"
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
                  DataField       =   "numero"
                  Caption         =   "Numero"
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
                  DataField       =   "vencimento"
                  Caption         =   "Vencimento"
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
                  DataField       =   "Valor"
                  Caption         =   "Valor"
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
                     ColumnWidth     =   480,189
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   1709,858
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1425,26
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   1094,74
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   1184,882
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Recebimento da Unificação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4725
            Left            =   120
            TabIndex        =   43
            Top             =   405
            Width           =   6300
            Begin VB.CommandButton cmdRemoverForma 
               Caption         =   "Remover &Forma"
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
               Left            =   4215
               TabIndex        =   45
               Top             =   2130
               Width           =   1755
            End
            Begin VB.CommandButton cmdEditarValorForma 
               Caption         =   "&Editar Valor Forma"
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
               Left            =   120
               TabIndex        =   44
               Top             =   2145
               Width           =   1755
            End
            Begin MSDataGridLib.DataGrid dbgPagtoorc 
               Height          =   1785
               Left            =   120
               TabIndex        =   46
               Top             =   315
               Width           =   5835
               _ExtentX        =   10292
               _ExtentY        =   3149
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
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   3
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
                  DataField       =   "valor"
                  Caption         =   "Valor"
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
                     ColumnWidth     =   929,764
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2789,858
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1454,74
                  EndProperty
               EndProperty
            End
            Begin MSDataGridLib.DataGrid dbgParcorc 
               Height          =   1905
               Left            =   135
               TabIndex        =   47
               Top             =   2655
               Width           =   5835
               _ExtentX        =   10292
               _ExtentY        =   3360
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
                  Weight          =   700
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
                  DataField       =   "data"
                  Caption         =   "Vencimento"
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
                     ColumnWidth     =   1080
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2310,236
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1695,118
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame8 
            Caption         =   "Opções de Recebimento <F7>"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3540
            Left            =   6555
            TabIndex        =   41
            Top             =   420
            Width           =   4980
            Begin MSDataGridLib.DataGrid dbgTiposDePagamento 
               Height          =   3120
               Left            =   105
               TabIndex        =   42
               Top             =   210
               Width           =   4740
               _ExtentX        =   8361
               _ExtentY        =   5503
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
               SplitCount      =   1
               BeginProperty Split0 
                  BeginProperty Column00 
                     ColumnWidth     =   810,142
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   3225,26
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame9 
            Caption         =   "Valores Informados"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1170
            Left            =   6540
            TabIndex        =   36
            Top             =   3990
            Width           =   4980
            Begin MSMask.MaskEdBox mskValorRecebido 
               Height          =   330
               Left            =   3300
               TabIndex        =   37
               Top             =   345
               Width           =   1560
               _ExtentX        =   2752
               _ExtentY        =   582
               _Version        =   393216
               Appearance      =   0
               BackColor       =   12632256
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskValorPendente 
               Height          =   330
               Left            =   3300
               TabIndex        =   38
               Top             =   750
               Width           =   1560
               _ExtentX        =   2752
               _ExtentY        =   582
               _Version        =   393216
               Appearance      =   0
               BackColor       =   12632256
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin VB.Label Label11 
               Caption         =   " VALOR RECEBIDO"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   210
               TabIndex        =   40
               Top             =   420
               Width           =   2295
            End
            Begin VB.Label Label12 
               Caption         =   " VALOR PENDENTE"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   225
               TabIndex        =   39
               Top             =   840
               Width           =   2295
            End
         End
      End
      Begin VB.Frame Frame5 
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
         Left            =   105
         TabIndex        =   16
         Top             =   360
         Width           =   11580
         Begin VB.CommandButton cmdLocalizarNota 
            Caption         =   "..."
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
            Left            =   3270
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   195
            Width           =   405
         End
         Begin VB.CommandButton cmdRemoverNota 
            Caption         =   "&Remover Nota"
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
            Left            =   6690
            TabIndex        =   7
            Top             =   165
            Width           =   1665
         End
         Begin VB.TextBox txtSequenciaIndice 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   6180
            TabIndex        =   6
            Top             =   165
            Width           =   480
         End
         Begin VB.TextBox txtSequencia 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   4875
            TabIndex        =   5
            Top             =   165
            Width           =   1245
         End
         Begin VB.TextBox txtCodigoNota 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1530
            TabIndex        =   3
            Top             =   180
            Width           =   1650
         End
         Begin VB.Label Label10 
            Caption         =   "Sequencia"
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
            Left            =   3825
            TabIndex        =   21
            Top             =   225
            Width           =   1635
         End
         Begin VB.Label Label9 
            Caption         =   "Incluir Nota Cod."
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
            Left            =   90
            TabIndex        =   20
            Top             =   240
            Width           =   1635
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Itens do Documentos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2460
         Left            =   90
         TabIndex        =   15
         Top             =   3315
         Width           =   11640
         Begin MSDataGridLib.DataGrid dbgItensDoc 
            Height          =   2040
            Left            =   75
            TabIndex        =   9
            Top             =   285
            Width           =   11415
            _ExtentX        =   20135
            _ExtentY        =   3598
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
            ColumnCount     =   6
            BeginProperty Column00 
               DataField       =   "Seq"
               Caption         =   "Seq"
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
            BeginProperty Column02 
               DataField       =   "Preco"
               Caption         =   "Preco"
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
            BeginProperty Column03 
               DataField       =   "quantidade"
               Caption         =   "Quantidade"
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
            BeginProperty Column04 
               DataField       =   "descv"
               Caption         =   "Desconto"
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
            BeginProperty Column05 
               DataField       =   "Total"
               Caption         =   "Total"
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
                  ColumnWidth     =   689,953
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   6224,882
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   929,764
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   959,811
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   810,142
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   1170,142
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Dados dos Documentos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2280
         Left            =   90
         TabIndex        =   11
         Top             =   990
         Width           =   11610
         Begin MSDataGridLib.DataGrid dbgDadosDoc 
            Height          =   1785
            Left            =   105
            TabIndex        =   8
            Top             =   300
            Width           =   11355
            _ExtentX        =   20029
            _ExtentY        =   3149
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
            ColumnCount     =   7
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
               DataField       =   "codigocotacao"
               Caption         =   "Sequencia"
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
               DataField       =   "codigoorcamento"
               Caption         =   "Id"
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
               DataField       =   "cliente"
               Caption         =   "Cliente"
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
               DataField       =   "Vendedor"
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
            BeginProperty Column05 
               DataField       =   "totalbruto"
               Caption         =   "Valor Venda"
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
            BeginProperty Column06 
               DataField       =   "descatacado"
               Caption         =   "Desc. Atacado"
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
                  ColumnWidth     =   1305,071
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1275,024
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   599,811
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   3330,142
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   2264,882
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column06 
               EndProperty
            EndProperty
         End
      End
   End
End
Attribute VB_Name = "frmNovaUnificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Clientes_CodigoTitular As Double
Public Clientes_CPFTitular As String
Public Clientes_NomeTitular As String

Public nValorDinheiro As Currency
Public nValorTroco As Currency
Public nConsultaUnificacaoExtorno As Double
Private bLocalizarPeloCodigo  As Boolean
Private nFilialVenda  As Integer
Private cControleCX As String
Private nObjetoCaixaUnif As Integer
Private nCodCaixaUnif As Integer
Private cNomeCaixa As String
Private ccControleConcorrencia As New FUNCOES_EXTRAS.Ctrl_Concorrencia
Public dPrimeiroVencimento As Date
Public nParcelasAReceber As Integer
Private rstCheques As New ADODB.Recordset
Private rstPagtoOrc As New ADODB.Recordset
Private rstParcOrc As New ADODB.Recordset
Public nIndiceSequenciamento As Integer
Public nCodigoOrcamentoConsulta As Double
Private bActiveForm As Boolean
Private dDaoUnif As New DAO_DinnamuS.conexao
Private clNotasUnificadas As New Collection
Private funcoescliente As New FUNCOES_EXTRAS.LocalizarClientes
Private cClienteUnificacao As New FUNCOES_EXTRAS.cliente
Public bPodeLiberarVendaCredAtraso As Boolean
Public bPodeLiberarVendaAcimaDoLimite As Boolean


Private Sub cmdAdicionar_Click()
On Error GoTo sdjsk



Exit Sub
sdjsk:
MsgBox Err.Description

End Sub
Function EditarValorForma(nCodForma As Integer, nValor As Currency, ByRef rstPagtoorcAtual As ADODB.Recordset, rstTmpParcorc As ADODB.Recordset) As Boolean
On Error GoTo sdjskjdk

Set dbgParcorc.DataSource = RemoverParcelas(nCodForma, rstTmpParcorc)

rstPagtoorcAtual.Fields("valor").Value = nValor

rstPagtoorcAtual.Update

Unificacao_2_GerarParcelas nCodForma, nValor, rstPagtoorcAtual.Fields("parcelas").Value, rstPagtoorcAtual.Fields("primeirovencimento").Value

EditarValorForma = True

Exit Function
sdjskjdk:
MsgBox Err.Description
End Function

Private Sub cmdAutorizados_Click()
On Error GoTo skdjskj


Clientes_CodigoTitular = 0
Clientes_CPFTitular = ""
Clientes_NomeTitular = ""
Set frmAutorizados.dDaoAutorizados = dDaoUnif
frmAutorizados.nCodigoCliente = cClienteUnificacao.Codigo
frmAutorizados.vForm = "Unificacao"
frmAutorizados.Show 1
If Clientes_CodigoTitular > 0 Then
        
            Dim bTitularParaTodos As Boolean
        
            If MsgBox("Deseja definir esse titular para todos os cheques?", vbQuestion + vbYesNo) = vbYes Then
                bTitularParaTodos = True
            End If
            
            
            
            With Rst_Cheques
                 If .AbsolutePosition > 0 Then
                    If bTitularParaTodos Then
                        .MoveFirst
                    End If
                    While Not .EOF
                            .Fields("codtitular").Value = Clientes_CodigoTitular
                            .Fields("cpftitular").Value = Clientes_CPFTitular
                            .Fields("titular").Value = Clientes_NomeTitular
                            If Not bTitularParaTodos Then
                                .MoveLast
                            End If
                            .MoveNext
                    Wend
                    .MoveFirst
                 End If
            End With
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdCancelarCheque_Click()
On Error GoTo sdkjskdskj

'Dim rstTmp As New ADODB.Recordset

'Set rstTmp = dbgCheques.DataSource

'Rst_Cheques.CancelUpdate

Set dbgCheques.DataSource = Rst_Cheques
dbgCheques_RowColChange 0, 0
frameCheques.Enabled = True
dbgCheques.SetFocus

Exit Sub
sdkjskdskj:
MsgBox Err.Description

End Sub

Private Sub cmdConfirmarCheque_Click()
On Error GoTo sdkjsdjk

If Rst_Cheques.AbsolutePosition > 0 Then
       
   
   If AtualizaPagtoOrc(Rst_Cheques.Fields("codforma").Value, Rst_Cheques.Fields("parcela").Value, mskValor, mskDataVencimento) Then
    Rst_Cheques.MoveNext
    Unificacao_2_AtualizarTotaisRecebidos
    'SendKeys "{home} + {right}"
    'End If
    If Rst_Cheques.AbsolutePosition <= Rst_Cheques.RecordCount Then
       fraCheques.Enabled = True
       mskDataVencimento.SetFocus
    End If
   Else
        MsgBox "Não foi possivel atualizar a parcela da forma de pagto", vbExclamation
   End If
End If

If Rst_Cheques.AbsolutePosition <= 0 Then

    Rst_Cheques.MoveFirst

End If
Exit Sub
sdkjsdjk:
MsgBox Err.Description
End Sub
Function AtualizaPagtoOrc(nCodForma As Double, nParcelaAtual As Integer, nValor As Currency, dDataVencimento As Date) As Boolean
On Error GoTo sdjskjdk
Dim rstPagtoorc2 As New ADODB.Recordset
Dim rstTmppagtoOrc As New ADODB.Recordset

Set rstPagtoorc2 = dbgPagtoorc.DataSource

Set rstTmppagtoOrc = dbgParcorc.DataSource

With rstTmppagtoOrc

     If .RecordCount > 0 Then
        .MoveFirst
        
        .Find "codforma=" & nCodForma
        Dim nParc As Integer
        Dim nValorForma As Currency
        While Not .EOF
            nParc = nParc + 1
            If nParc = nParcelaAtual Then
               .Fields("valor").Value = nValor
               .Fields("data").Value = dDataVencimento
               .Update
            End If
            
            If .Fields("codforma").Value = nCodForma Then
                nValorForma = nValorForma + .Fields("valor").Value
            End If
            
            .MoveNext
        Wend
        If rstPagtoorc2.RecordCount > 0 Then
            rstPagtoorc2.MoveFirst
            rstPagtoorc2.Find "codforma=" & nCodForma
            rstPagtoorc2.Fields("valor").Value = nValorForma
            rstPagtoorc2.UpdateBatch adAffectAllChapters
        End If
        
        

     End If
     
End With
If rstTmppagtoOrc.AbsolutePosition > 0 Then
    rstTmppagtoOrc.MoveNext
End If
Set rstParcOrc = rstTmppagtoOrc
Set dbgParcorc.DataSource = Rst_Parcorc

AtualizaPagtoOrc = True

Exit Function
sdjskjdk:
MsgBox Err.Description
Resume Next
End Function
Private Sub cmdEditarValorForma_Click()
On Error GoTo sdjskjdk
Dim rstTmpParcorc As New ADODB.Recordset
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgPagtoorc.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
        Dim maMetodos As New Metodos_Aux.CapturaValores
        Dim clRetorno As New Collection
        Dim nValorAtual As Currency
        nValorAtual = .Fields("valor").Value
        maMetodos.Iniciar "Digite o valor da Forma de pagto [ " & .Fields("grupoforma").Value & " ]", Me.Top + Me.Top / 2, Me.Left + Me.Left / 2
        maMetodos.AddCampo "Digite o valor :", "", "R$ ##,##0.00", .Fields("valor").Value, eValor
        Set clRetorno = maMetodos.Exibir()
        
        
        
        If clRetorno.Count > 0 Then
            'If CCur(mskValorPendente) <> 0 Then
               If clRetorno(1) > CCur(mskValorPendente) + nValorAtual Then
                  MsgBox "O valor informado é superior ao valor pendente", vbExclamation
                  Exit Sub
               End If
            'End If
            
            Set rstTmpParcorc = dbgParcorc.DataSource
            If Not EditarValorForma(.Fields("codforma").Value, clRetorno(1), rstTmp, rstTmpParcorc) Then
                MsgBox "Não foi possivel atualizar o valor da forma de pagamento", vbExclamation
            End If
            
            If .Fields("destino").Value = "Cheques Recebidos" Then
                
                If Rst_Cheques.RecordCount > 0 Then
                   Rst_Cheques.MoveFirst
                   While Not Rst_Cheques.EOF
                        Rst_Cheques.Delete
                        Rst_Cheques.MoveNext
                   Wend
                End If
                
                If Not Unificacao_2_GerarCheques(.Fields("codforma").Value, clRetorno(1), rstTmp.Fields("parcelas").Value, IIf(cClienteUnificacao.CNPJ = "", cClienteUnificacao.CPF, cClienteUnificacao.CNPJ), cClienteUnificacao.nome) Then Exit Sub
                 
            End If
            
            
        End If
    End If
End With

Set Rst_Pagtoorc.DataSource = rstTmp
Set dbgPagtoorc.DataSource = Rst_Pagtoorc
Unificacao_2_AtualizarTotaisRecebidos
If CCur(mskValorPendente) <> 0 Then
   dbgTiposDePagamento.SetFocus
   SendKeys "{home}"
End If


Exit Sub
sdjskjdk:
MsgBox Err.Description
End Sub

Private Sub cmdEditarValorForma_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF7 Then
    GridRecebimento_TiposDePagamento_UI
    dbgTiposDePagamento.SetFocus
End If
End Sub

Private Sub cmdGravarUnificacao_Click()
On Error GoTo kjdsdkj

If MsgBox("Confirma a efetivação da UNIFICAÇÃO com os dados acima ?", vbYesNo + vbQuestion) = vbYes Then

    If Not Unificacao_2_Efetivar() Then
       MsgBox "Não foi possível efetivar a unificação", vbExclamation
       Exit Sub
    End If

    Dim nDescNota  As Currency
    Dim nTotalUnificacao As Currency
    
    If IsNumeric(mskDescOp) Then
        nDescNota = CCur(mskDescOp)
    End If
    
    If IsNumeric(mskTotalBruto) Then
       nTotalUnificacao = CCur(mskTotalBruto)
    End If
    Dim nValorEmDinheiro As Currency
    
    nValorEmDinheiro = VerificarValorEmDinheiro()
    
    If nValorEmDinheiro > 0 Then
        nValorDinheiro = -1
        nValorTroco = -1
        troconota.vTipoDocumento = tipodocumento
        troconota.vFormulario = "NovaUnificacao"
        troconota.dinheiro = Abs(nValorEmDinheiro)
        troconota.nValorEmDinheiro = nValorEmDinheiro
        troconota.Show 1
        
        If nValorTroco < 0 Then
            Exit Sub
        End If
        
    End If
    
    If Not VerificaLimiteCompra() Then Exit Sub
            
    If Unificacao_2_Gravar(dDaoUnif, txtDataOp.Value, nFilialVenda, _
                             cClienteUnificacao, cControleCX, Form1.lojaAtual.Recordset!Codigo, _
                             nCodCaixaUnif, nObjetoCaixaUnif, clNotasUnificadas, _
                             Rst_Pagtoorc, _
                             Rst_Parcorc, Rst_Cheques, _
                             nDescNota, _
                             nTotalUnificacao) Then
                             
         cmdLimpar_Click
         If MsgBox("Unificação [ " & Unificacao_2_CodigoUnificacao & " ] realizada com sucesso !!!!  " & vbCrLf & vbCrLf & "Deseja imprimir o comprovante ?", vbInformation + vbYesNo) = vbYes Then
            frmNovaUnificacao.ImprimeOrcamentoModoTexto 1, Unificacao_2_CodigoUnificacao
         End If
         
     Else
        MsgBox "Não foi possível efetivar a unificação", vbExclamation
     End If

End If




Exit Sub
kjdsdkj:
MsgBox Err.Description
End Sub
Function VerificaLimiteCompra() As Boolean
On Error GoTo kdjkdjsk

Dim bControlaLimite As Boolean: Dim bControlaAtraso As Boolean
bControlaLimite = IIf(IsNull(Form1.lojaAtual.Recordset!ControleLimiteCredito), False, Form1.lojaAtual.Recordset!ControleLimiteCredito)
bControlaAtraso = IIf(IsNull(Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso), False, Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso)

If bControlaLimite Or bControlaAtraso Then
 
       Dim nValorVendaDuplicata As Currency
       Dim nValorLimite As Currency
       Dim rstDadosClientes As ADODB.Recordset
       Set rstDadosClientes = dDaoUnif.GerarResultSet("SELECT * FROM CLIENTES WHERE codigoclienteresp is null and  LOJA in (" & _
       RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " AND CODIGO=" & cClienteUnificacao.Codigo)
       
       nValorLimite = IIf(IsNull(rstDadosClientes!limite), 0, rstDadosClientes!limite)
       With Rst_Pagtoorc
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                        If !destino = "A Receber & Crediario" Then
                            nValorVendaDuplicata = IIf(IsNull(!valor), 0, !valor)
                        End If
                         .MoveNext
               Wend
            End If
       End With
       
       If Not bPodeLiberarVendaCredAtraso Then
           If nValorVendaDuplicata > 0 And bControlaAtraso And ValorEmAbertoDuplicata(cClienteUnificacao.Codigo, Form1.lojaAtual.Recordset!Codigo, True) > 0 Then
              Dim nCodigoUsuario As Integer
              MsgBox UCase("Existe(m) pelo menos uma duplicata em Atraso. " & vbCrLf & vbCrLf & "Esta venda somente poderá ser Autorizada mediante senha"), vbInformation, "Duplicatas em Atraso"
              
              nCodigoUsuario = FormularioIdentificarUsuario()
              bActiveForm = True
              If nCodigoUsuario = 0 Then
                 MsgBox "Não foi informado um usuário válido " & vbCrLf & vbCrLf & "Unificação << NÃO AUTORIZADA >>. ", vbInformation
                 Exit Function
              End If
               
              
              bPodeLiberarVendaCredAtraso = False
              If VerificaAcesso("VendaCredAtraso", CDbl(nCodigoUsuario), , "teste") > 0 Then
                 nRet = Auditar("Venda Crediario em Atraso", "Autorizacao Dado pelo usuario:" & NomeUsuario(nCodigoUsuario) & " - Unifi. No.:" & txtCodigoOperacao)
                 bPodeLiberarVendaCredAtraso = True
              Else
                 MsgBox UCase("Usuário não possui permissão para liberar esta operação" & vbCrLf & vbCrLf & "Venda << NÃO AUTORIZADA >>. "), vbInformation
              End If
              If Not bPodeLiberarVendaCredAtraso Then
                 Exit Function
              End If
           End If
       End If
       
       If nValorVendaDuplicata > 0 And bControlaLimite Then
          If nValorVendaDuplicata + ValorEmAbertoDuplicata(cClienteUnificacao.Codigo, Form1.lojaAtual.Recordset!Codigo) > nValorLimite Then
             MsgBox "O LIMITE DE COMPRA SERÁ ULTRAPASSADO" & vbCrLf & vbCrLf & "caso está venda sejá realizada. Favor Verificar o extrato do cliente", vbInformation
             
             ChamaExtratoNoFechamento cClienteUnificacao.Codigo, cClienteUnificacao.nome, IIf(IsNull(rstDadosClientes!limite), 0, rstDadosClientes!limite)
             bActiveForm = True
             If Not bPodeLiberarVendaAcimaDoLimite Then
                Exit Function
             End If
          End If
       End If
 
End If
            
VerificaLimiteCompra = True

Exit Function
kdjkdjsk:
MsgBox Err.Description

End Function
Function ChamaExtratoNoFechamento(cCodCliente As String, cNomeClienteExtrato As String, nLimiteTotal As Currency)
On Error GoTo askjakska

    ConsultaDuplicatas.txtFields(2).Text = cCodCliente
    ConsultaDuplicatas.nome = cNomeClienteExtrato
    ConsultaDuplicatas.bPodeTentarLiberar = True
    ConsultaDuplicatas.CodigoOperacao = txtCodigoOperacao
    ConsultaDuplicatas.nLimiteTotal = nLimiteTotal 'IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
    ConsultaDuplicatas.cForm = "Unificacao"
    ConsultaDuplicatas.Show 1
    
    Exit Function
askjakska:
    MsgBox Err.Description
End Function

Function VerificarValorEmDinheiro() As Currency
On Error GoTo skdjskjd
Dim nValorDinheiro As Currency
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgPagtoorc.DataSource
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            If .Fields("destino").Value = "Caixa" Then
                nValorDinheiro = nValorDinheiro + .Fields("valor").Value
            End If
            .MoveNext
        Wend
     End If
     
End With
VerificarValorEmDinheiro = nValorDinheiro

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Private Sub cmdLimpar_Click()
On Error GoTo sdjsk

Set clNotasUnificadas = New Collection
txtCliente = ""
txtCodigoNota = ""
txtSequencia = ""
txtDataOp.Value = date
txtCodigoOperacao = ""
mskTotalBruto = ""
mskValorLiquido = ""
mskDescOp = ""
mskTotDescConcedidos = ""
GridDadosNota_Inicializar
GridDadosNota_Itens_Inicializar 0
LimparRst
SSTab1.Tab = 0
Set cClienteUnificacao = New FUNCOES_EXTRAS.cliente
ccControleConcorrencia.Concorrencia_LiberarNota
'cClienteUnificacao.nome = ""
txtCodigoNota.SetFocus
bPodeLiberarVendaCredAtraso = False
bPodeLiberarVendaAcimaDoLimite = False

Exit Sub
sdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdLocalizarCliente_Click()
On Error GoTo sdjsk
    Dim cClienteEscolhido As New FUNCOES_EXTRAS.cliente
        
    Set cClienteEscolhido = funcoescliente.Localizar("", "NOME")
        
    If cClienteEscolhido.Codigo > 0 Then
    
       Set cClienteUnificacao = cClienteEscolhido
       
       txtCliente = cClienteUnificacao.Codigo & vbCrLf & cClienteUnificacao.nome
       
       GridRecebimento_TiposDePagamento_UI
       
       If SSTab1.Tab = 0 Then
            txtCodigoNota.SetFocus
       Else
            dbgTiposDePagamento.SetFocus
       End If
       
    End If
Exit Sub
sdjsk:
MsgBox Err.Description
End Sub

Private Sub Command3_Click()

End Sub

Private Sub cmdLocalizarNota_Click()
ConsultaOrc.cNotasUnificadas = MontaListaConsulta()
ConsultaOrc.opcao = "UN"
ConsultaOrc.Show 1
PesquisarNotaParaUnificacao

End Sub
Function RemoverParcelas(nCodForma As Integer, rstPagtoOrc As ADODB.Recordset) As ADODB.Recordset
On Error GoTo sdjsk

Dim rstTmpParcorc As New ADODB.Recordset

Set rstTmpParcorc = dbgParcorc.DataSource

If rstTmpParcorc.RecordCount > 0 Then
   rstTmpParcorc.MoveFirst
   While Not rstTmpParcorc.EOF
        If rstTmpParcorc.Fields("codforma").Value = nCodForma Then
          rstTmpParcorc.Delete
          rstTmpParcorc.MoveNext
        Else
            rstTmpParcorc.MoveNext
        End If
        If rstTmpParcorc.AbsolutePosition <= 0 Then
           GoTo saida
        
        End If
    Wend
End If

saida:

Set RemoverParcelas = rstTmpParcorc

Exit Function
sdjsk:
MsgBox Err.Description


End Function
Function RemoverCheques(nCodForma As Integer) As ADODB.Recordset
On Error GoTo sdjsk

Dim rstTmpCheques As New ADODB.Recordset

Set rstTmpCheques = dbgCheques.DataSource

If rstTmpCheques.State <> 0 Then
If rstTmpCheques.RecordCount > 0 Then
   rstTmpCheques.MoveFirst
   While Not rstTmpCheques.EOF
        If rstTmpCheques.Fields("codforma").Value = nCodForma Then
          rstTmpCheques.Delete
          rstTmpCheques.MoveNext
        Else
            rstTmpCheques.MoveNext
        End If
        If rstTmpCheques.AbsolutePosition <= 0 Then
           GoTo saida
        End If
    Wend
End If
End If

saida:

Set RemoverCheques = rstTmpCheques

Exit Function
sdjsk:
MsgBox Err.Description
Resume Next

End Function

Private Sub cmdPesquisar_Click()
On Error GoTo kjdskdjk


Dim nCodigo As Double

nRet = VerificaAcesso("extornar")
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Exit Sub
End If

Dim rstTmpAbrirCx As New ADODB.Recordset

Set rstTmpAbrirCx = dDaoUnif.GerarResultSet("select * from abrircaixa where controlecx='" & cControleCX & "' and tipooperacao='F'")

If rstTmpAbrirCx.RecordCount > 0 Then
    MsgBox "O caixa atual foi fechado", vbInformation, "Caixa está fechado"
            
     
    Exit Sub
End If

nCodigo = ConsultarUnificacao("Extorno de Unificação", Me.Top + (Me.Top / 2), Me.Left + (Me.Left / 2))
If nCodigo = 0 Then
    nConsultaUnificacaoExtorno = 0
    frmNovaUnificacaoPesquisar.cModoConsulta = "Extorno"
    Set frmNovaUnificacaoPesquisar.dDaoPesquisa = dDaoUnif
    frmNovaUnificacaoPesquisar.Show 1
    If nConsultaUnificacaoExtorno > 0 Then
       nCodigo = nConsultaUnificacaoExtorno
    End If
End If

If nCodigo > 0 Then



   Dim bReaproveitar As Boolean
   If MsgBox("Confirma o reaproveitamento das notas ?", vbYesNo + vbQuestion) = vbYes Then
      bReaproveitar = True
   End If
   If MsgBox("Confirma extorno da unificacao [ " & nCodigo & " ]?", vbYesNo + vbQuestion) = vbYes Then
     If Unificacao_2_Extornar(dDaoUnif, nCodigo, bReaproveitar, "CANCELADO PELO OP", Form1.lojaAtual.Recordset!Codigo, nFilialVenda) Then
        MsgBox "Unificação Extornada com sucesso", vbInformation
     Else
        MsgBox "Não foi possívesl extornar a unificação", vbExclamation
     End If
   End If
End If

txtCodigoNota.SetFocus

Exit Sub
kjdskdjk:
MsgBox Err.Description
End Sub

Private Sub cmdPesquisarUnificacao_Click()
frmNovaUnificacaoPesquisar.cModoConsulta = ""
Set frmNovaUnificacaoPesquisar.dDaoPesquisa = dDaoUnif
frmNovaUnificacaoPesquisar.Show 1
End Sub

Private Sub cmdRemoverForma_Click()
On Error GoTo sdjsk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgPagtoorc.DataSource

With rstTmp
    If .State <> 1 Then Exit Sub
     If .AbsolutePosition > 0 Then
        Dim nCodForma As Integer
        Dim rstTmpParcorc As New ADODB.Recordset
        nCodForma = .Fields("codforma").Value
        
        Set rstTmpParcorc = dbgParcorc.DataSource
              
        Set rstTmpParcorc = RemoverParcelas(nCodForma, rstTmpParcorc)
        
        With rstTmpParcorc
             If .RecordCount > 0 Then
                .MoveFirst
                Dim nParcelas As Integer
                While Not .EOF
                
                      nParcelas = nParcelas + 1
                      
                      .Fields("parcela").Value = nParcelas
                      
                      rstTmpParcorc.Update
                      
                      .MoveNext
                      
                Wend
             End If
        End With
        
        'Set rstTmpParcorc = dbgParcorc.DataSource
        
        Set dbgParcorc.DataSource = rstTmpParcorc
        
        Dim rstTmpCheques As New ADODB.Recordset
        
        Set rstTmpCheques = RemoverCheques(nCodForma)
        
        Set rstCheques = rstTmpCheques
        
        Set dbgCheques.DataSource = Rst_Cheques
        
     End If
     If rstTmp.AbsolutePosition > 0 Then
        rstTmp.Delete
     End If
     Unificacao_2_AtualizarTotaisRecebidos
'     End If
End With



Exit Sub
sdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdRemoverForma_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF7 Then
    GridRecebimento_TiposDePagamento_UI
    dbgTiposDePagamento.SetFocus
End If
End Sub

Private Sub cmdRemoverNota_Click()
On Error GoTo sdjsk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgDadosDoc.DataSource
If rstTmp.State <> 0 Then
    If rstTmp.AbsolutePosition > 0 Then
        If MsgBox("Confirma a eliminação da nota [ " & rstTmp.Fields("codigo").Value & " ] desta unificação?", vbQuestion + vbYesNo) = vbYes Then
            
            clNotasUnificadas.Remove ("Nota:" & rstTmp.Fields("codigo").Value)
            GridDadosNota_Inicializar
            GridDadosNota_Itens_Inicializar 0
            dbgDadosDoc_RowColChange 0, 0
            AtualizarTotais
            ccControleConcorrencia.Concorrencia_LiberarNota
            Set rstTmp = dbgDadosDoc.DataSource
            bloquearTodasAsNotas rstTmp
        End If
    End If
End If

Exit Sub
sdjsk:
MsgBox Err.Description

End Sub
Private Function bloquearTodasAsNotas(rstTmp As ADODB.Recordset)
On Error GoTo kjkjkdsjskj
With rstTmp
    If rstTmp.RecordCount > 0 Then
        'If rstTmp.RecordCount = 1 Then
        '   ccControleConcorrencia.Concorrencia_LiberarNota
        'End If
        For i = 1 To rstTmp.RecordCount
          If i = 1 Then
            ccControleConcorrencia.Concorrencia_BloquearNota rstTmp.Fields("codigo").Value, False
          Else
             ccControleConcorrencia.Concorrencia_BloquearNota rstTmp.Fields("codigo").Value, True
          End If
          .MoveNext
        Next
    End If
End With
 Exit Function
kjkjkdsjskj:
 MsgBox Err.Description
End Function

Private Sub Command2_Click()

End Sub

Private Sub Command1_Click()

End Sub

Private Sub dbgCheques_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    
    mskDataVencimento.SetFocus
    
End If
End Sub

Private Sub dbgCheques_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj

Dim rstmp As New ADODB.Recordset
Set rstmp = dbgCheques.DataSource
With rstmp
     If .AbsolutePosition > 0 Then
        'dtVencimentoCheque.Value = IIf(IsEmpty(rstmp.Fields("vencimento").Value), date, rstmp.Fields("vencimento").Value)
        SetarDataSourceCampos Me, rstmp, "fraCheques"
     End If
End With




Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub dbgDadosDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   txtCodigoNota.SetFocus
Else
   Form_KeyPress KeyAscii
End If
End Sub

Private Sub dbgDadosDoc_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, 0
End Sub

Private Sub dbgDadosDoc_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgDadosDoc.DataSource
With rstTmp
     If .State <> 0 Then
        If .AbsolutePosition > 0 Then
            GridDadosNota_Itens_Inicializar .Fields("codigo").Value
        End If
     End If
End With

Exit Sub
sdjsk:
MsgBox Err.Description

End Sub

Private Sub dbgItensDoc_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   txtCodigoNota.SetFocus
Else
   Form_KeyPress KeyAscii
End If
End Sub

Private Sub dbgItensDoc_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, Shift
End Sub

Private Sub dbgPagtoorc_KeyPress(KeyAscii As Integer)
On Error GoTo sdjsjdk

If KeyAscii = 13 Then
   cmdEditarValorForma_Click
Else
    Form_KeyPress KeyAscii
End If


Exit Sub
sdjsjdk:
MsgBox Err.Description
End Sub

Private Sub dbgPagtoorc_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF7 Then
    GridRecebimento_TiposDePagamento_UI
    dbgTiposDePagamento.SetFocus
End If
End Sub

Private Sub dbgParcorc_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF7 Then
    GridRecebimento_TiposDePagamento_UI
    dbgTiposDePagamento.SetFocus
End If
End Sub

Private Sub dbgTiposDePagamento_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsjdk


If KeyAscii = 13 Then
    Dim nValorLiquido As Currency
    Dim nValorRestante As Currency
    
    If IsNumeric(mskValorLiquido) Then
        nValorLiquido = CCur(mskValorLiquido)
    End If
    
    nValorRestante = nValorLiquido - Unificacao_2_PagtoorcValorInformado()
    
    If nValorRestante <= 0 Then
       MsgBox "O valor total da unificação ja foi informado nas formas de pagto.", vbExclamation
       Exit Sub
    End If
    
    Dim rstTmpTiposPagto As New ADODB.Recordset
    Dim bCheque As Boolean
    Set rstTmpTiposPagto = dbgTiposDePagamento.DataSource
    
    
    If IIf(IsNull(rstTmpTiposPagto.Fields("destino").Value), "", rstTmpTiposPagto.Fields("destino").Value) = "Cheques Recebidos" Then
       bCheque = True
    End If
        
    With rstTmpTiposPagto
         If .AbsolutePosition > 0 Then
            If Not Unificacao_2_RegistrarPagtoorc(.Fields("codigo").Value, _
                                                  .Fields("descricao").Value, nValorRestante, bCheque, _
                                                  .Fields("destino").Value, .Fields("grupoforma").Value, _
                                                  IIf(IsNull(.Fields("cartao").Value), "0", .Fields("cartao").Value), _
                                                  IIf(IsNull(.Fields("avista").Value), "N", .Fields("avista").Value)) Then
               Exit Sub
            End If
         End If
    End With
    
    Set dbgPagtoorc.DataSource = Rst_Pagtoorc
    
    Unificacao_2_AtualizarTotaisRecebidos
    If Not bCheque Then
        If Rst_Pagtoorc.RecordCount > 0 Then
           Rst_Pagtoorc.MoveLast
           frameCheques.Enabled = True
           dbgPagtoorc.SetFocus
           SendKeys "{end}"
        End If
    Else
        SSTab2.Tab = 1
        frameCheques.Enabled = True
        dbgCheques.SetFocus
        SendKeys "{end}"
    End If
    
Else
    Form_KeyPress KeyAscii
    
End If

'Dim nParcelasAReceber As Integer
'Dim rstData11 As New ADODB.Recordset
'Dim nQtParcelasAutomatica As Integer
'Dim dPrimeiroVencimento  As Date
'Set rstData11 = dbgTiposDePagamento.DataSource
'nQtParcelasAutomatica = IIf(IsNull(rstData11!juros), 1, rstData11!juros)
'dPrimeiroVencimento = CDate("01/01/01")
'nParcelasAReceber = 0
'DetalheForma.nDiasIntervalo = IIf(IsNull(rstData11!intervalo), 30, rstData11!intervalo)
'DetalheForma.vFormulario = "Orçamento"
'DetalheForma.vTipoPagamento = rstData11!destino
'DetalheForma.nQTParcelaAuto = nQtParcelasAutomatica
'DetalheForma.Show 1
'If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
'   Exit Sub
'End If'

'If nParcelasAReceber > 0 Then
    
'End If




Exit Sub
skdjsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DTPicker1_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Private Sub DTPicker1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub dtVencimentoCheque_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Activate()
On Error GoTo sdjsk

If Not bActiveForm Then



   If Not Unificacao_2_PrepararCargaUnificacao() Then
      Unload Me
   End If
   txtCodigoNota.SetFocus
   Inicializar_IndiceSequenciamento
   SSTab1.Tab = 0
   bActiveForm = True
End If

Exit Sub
sdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
      If MsgBox("Confirma fechamento da Tela de Unificação da Venda", vbQuestion + vbYesNo) = vbYes Then
         Unload Me
     End If
End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF6 Then
          'mskDescOp.SetFocus
    End If
End Sub

Private Sub Form_Load()
bActiveForm = False
dDaoUnif.AbrirConexaoUniversal True

If Not ccControleConcorrencia.Concorrencia_IniciarConexao() Then
   MsgBox "Não foi possível inicial a conexão de concorrência", vbInformation
   Unload Me
   Exit Sub
End If


End Sub


Private Sub Form_Unload(Cancel As Integer)
dDaoUnif.FechaConexaoUniversal , True
End Sub
Function GridDadosNota_Itens_Inicializar(nCodigoNota As Double) As Boolean
On Error GoTo sdjsk

Set dbgItensDoc.DataSource = dDaoUnif.GerarResultSet("select * from ITENSORC where codigo=" & nCodigoNota)

GridDadosNota_Itens_Inicializar = True
    
Exit Function
sdjsk:
MsgBox Err.Description
End Function

Function GridDadosNota_Inicializar() As Boolean
On Error GoTo sdjsk
Dim cLista As String

For i = 1 To clNotasUnificadas.Count
    cLista = cLista & clNotasUnificadas(i) & IIf(i < clNotasUnificadas.Count, ",", "")
Next

Set dbgDadosDoc.DataSource = dDaoUnif.GerarResultSet("select * from dadosorc where codigo " & IIf(Len(Trim(cLista)) = 0, "=null", "in (" & cLista & " )") & " and isnull(recebido,'N')<>'" & cLista & "'")

'" and codigo <> " & .Recordset!nota
    
Exit Function
sdjsk:
MsgBox Err.Description
End Function
Function MontaListaConsulta() As String
On Error GoTo sdjsk
Dim cLista As String
For i = 1 To clNotasUnificadas.Count
    cLista = cLista & " codigo <> " & clNotasUnificadas(i) & IIf(i < clNotasUnificadas.Count, " and ", "")
Next
MontaListaConsulta = IIf(Len(Trim(cLista)) > 0, " and " & cLista, "")

Exit Function
sdjsk:
MsgBox Err.Description
End Function

Private Sub Label7_Click()
MsgBox "teste"
End Sub

Private Sub mskDataVencimento_GotFocus()
mskDataVencimento.Mask = "99/99/99"
mskDataVencimento.BackColor = &HC0FFFF ' amarelo
mskDataVencimento.SelStart = 0
mskDataVencimento.SelLength = Len(mskDataVencimento)
frameCheques.Enabled = False
 
End Sub

Private Sub mskDataVencimento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskDataVencimento_LostFocus()
mskDataVencimento.Mask = ""
 
mskDataVencimento.BackColor = &HFFFFFF 'branco

End Sub

Private Sub mskDescOp_GotFocus()
mskDescOp.BackColor = &HC0FFFF
mskDescOp.SelStart = 0
mskDescOp.SelLength = Len(mskDescOp)
End Sub

Private Sub mskDescOp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtCodigoNota.SetFocus
Else
    Form_KeyPress KeyAscii
End If
End Sub

Private Sub mskDescOp_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, 0
End Sub

Private Sub mskDescOp_LostFocus()
On Error GoTo skdjskjk

 If IsNumeric(mskDescOp) Then
    
    
    
    Dim nValorDescontoNotas As Currency
    Dim nValorDescontoComplementar  As Currency
    Dim nValorTotalDesconto As Currency
    Dim nTotalBruto As Currency
    
    If IsNumeric(mskTotalBruto) Then
        nTotalBruto = CCur(mskTotalBruto)
    End If
    
    If IsNumeric(mskTotDescConcedidos) Then
        nValorDescontoNotas = CCur(mskTotDescConcedidos)
    End If
    
    If IsNumeric(mskDescOp) Then
        nValorDescontoComplementar = CCur(mskDescOp)
    End If
    
    nValorTotalDesconto = nValorDescontoNotas + nValorDescontoComplementar
    
    If nValorTotalDesconto < nTotalBruto Then
   
        If Not VerificarPodeLiberarDesconto(CDbl(CodUsuario), nValorTotalDesconto, nTotalBruto, dDaoUnif) Then
           mskDescOp = "0"
        End If
    Else
        MsgBox "O desconto informado é maior que o valor bruto", vbExclamation
        mskDescOp = "0"
    End If
    
    AtualizarTotais
    
 Else
    MsgBox "Valor inválido", vbExclamation
    mskDescOp = "0"
    AtualizarTotais
    mskDescOp.SetFocus
 End If
 

mskDescOp.BackColor = &H80000005

Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub mskValor_GotFocus()
mskValor.BackColor = &HC0FFFF ' amarelo
mskValor.SelStart = 0
mskValor.SelLength = Len(mskValor)
frameCheques.Enabled = False

End Sub

Private Sub mskValor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub mskValor_LostFocus()

mskValor.BackColor = &HFFFFFF 'branco

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
    If Not GridRecebimento_UI() Then
       MsgBox "Não foi possível iniciar o recebimento da unificação", vbExclamation
       SSTab1.Tab = 0
    Else
        dbgTiposDePagamento.SetFocus
        SSTab2.Tab = 0
        Unificacao_2_AtualizarTotaisRecebidos
    End If
End If
End Sub

Private Sub SSTab1_KeyPress(KeyAscii As Integer)
Form_KeyPress KeyAscii
End Sub

Private Sub SSTab1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Then
    If SSTab1.Tab = 0 Then
       txtCodigoNota.SetFocus
    Else
       dbgTiposDePagamento.SetFocus
    End If
Else
    Form_KeyUp KeyCode, Shift
End If
End Sub

Private Sub txtAgencia_GotFocus()
txtAgencia.BackColor = &HC0FFFF ' amarelo
txtAgencia.SelStart = 0
txtAgencia.SelLength = Len(txtAgencia)
frameCheques.Enabled = False
End Sub

Private Sub txtAgencia_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtAgencia_LostFocus()
txtAgencia.BackColor = &HFFFFFF 'branco
End Sub

Private Sub txtBanco_GotFocus()
txtBanco.BackColor = &HC0FFFF ' amarelo
txtBanco.SelStart = 0
txtBanco.SelLength = Len(txtBanco)
frameCheques.Enabled = False

End Sub

Private Sub txtBanco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtBanco_LostFocus()

txtBanco.BackColor = &HFFFFFF 'branco

End Sub

Private Sub txtCodigoNota_GotFocus()
txtCodigoNota.SelStart = 0
txtCodigoNota.SelLength = Len(txtCodigoNota)
txtCodigoNota.BackColor = &HC0FFFF
End Sub

Function Unificacao_2_LocalizaOrcamento(nCodigoVenda As Double, nSequencia As Double, nIndice As Integer) As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Dim cSQL As String
If nCodigoVenda > 0 Then
    cSQL = "SELECT codigo, cliente,codcliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' AND dadosorc.codigo=" & nCodigoVenda
Else
    cSQL = "SELECT codigo, cliente,codcliente, codigocotacao, valor, data, codvendedor, vendedor, totalbruto, Loja  FROM DADOSORC WHERE RECEBIDO='N' AND dadosorc.codigocotacao=" & nSequencia & " and dadosorc.codigoorcamento=" & nIndice
End If

Set rstTmp = dDaoUnif.GerarResultSet(cSQL)
If rstTmp.RecordCount > 0 Then
   Unificacao_2_LocalizaOrcamento = True
End If

'Unificacao_2_LocalizaOrcamento = True

Exit Function

skdjskj:
MsgBox Err.Description
End Function

Private Sub txtCodigoNota_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjsjk
    
If KeyAscii = 13 Then
    
    txtCodigoNota.SetFocus
    'If Len(Trim(txtCodigoNota)) <> 0 Then
        nCodigoOrcamentoConsulta = 0
        If Len(LTrim(RTrim(txtCodigoNota))) = 0 Then
            ConsultaOrc.cNotasUnificadas = MontaListaConsulta()
            ConsultaOrc.opcao = "UN"
            ConsultaOrc.Show 1
        Else
            If Not IsNumeric(txtCodigoNota) Then
               MsgBox "Código digitado inválido", vbExclamation
               txtCodigoNota = ""
               Exit Sub
            End If
        
            If Unificacao_2_LocalizaOrcamento(txtCodigoNota, 0, 0) Then
                nCodigoOrcamentoConsulta = CDbl(txtCodigoNota)
            Else
                MsgBox "Codigo não localizado", vbExclamation
                txtCodigoNota_GotFocus
            End If
        End If
        
        PesquisarNotaParaUnificacao
        
    'End If
Else
    Form_KeyPress KeyAscii
End If

Exit Sub
sdkjsjk:
MsgBox Err.Description

End Sub
Function PesquisarNotaParaUnificacao() As Boolean
On Error GoTo sdkjsjk

If nCodigoOrcamentoConsulta > 0 Then
    Dim cClienteSelecionado As New FUNCOES_EXTRAS.cliente
    Set cClienteSelecionado = Unificacao_2_DefinirClientePelaNota(nCodigoOrcamentoConsulta)
    
   ' If cClienteSelecionado.Codigo <> "0" Then
        Set cClienteUnificacao = cClienteSelecionado
        txtCliente = cClienteUnificacao.Codigo & " - " & cClienteUnificacao.nome
    'Else
     '   Exit Function
    'End If
    
    If Not Colecao_LocalizarItem(clNotasUnificadas, CStr(nCodigoOrcamentoConsulta)) Then
    
       If Not Unificacao_2_BloquearAcessoANota(nCodigoOrcamentoConsulta) Then
          Exit Function
       
       End If
       clNotasUnificadas.Add nCodigoOrcamentoConsulta, "Nota:" & nCodigoOrcamentoConsulta
    Else
         PesquisarNotaParaUnificacao = True
         Exit Function
    End If
    txtCodigoNota = nCodigoOrcamentoConsulta
    
   
    txtCodigoNota_GotFocus
    
    txtDataOp = date
    
    AtualizarTotais
    
    GridDadosNota_Inicializar
    
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dbgDadosDoc.DataSource
    
    ccControleConcorrencia.Concorrencia_BloquearNota nCodigoOrcamentoConsulta, IIf(rstTmp.RecordCount = 1, False, True)
    
Else
   GridDadosNota_Inicializar

    
End If


PesquisarNotaParaUnificacao = True

Exit Function
sdkjsjk:
MsgBox Err.Description
End Function
Private Sub txtCodigoNota_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjsjk
If KeyCode = vbKeyDown Then
   If dbgDadosDoc.Row <> -1 Then
       dbgDadosDoc.SetFocus
   End If
Else
 Form_KeyUp KeyCode, 0
End If
Exit Sub
sdkjsjk:
MsgBox Err.Description
         
End Sub

Private Sub txtCodigoNota_LostFocus()

txtCodigoNota.BackColor = &HFFFFFF
End Sub

Private Sub txtConta_GotFocus()
frameCheques.Enabled = False
End Sub

Private Sub txtConta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtCPF_GotFocus()
txtCPF.BackColor = &HC0FFFF ' amarelo
txtCPF.SelStart = 0
txtCPF.SelLength = Len(txtCPF)
frameCheques.Enabled = False
End Sub

Private Sub txtCPF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtCPF_LostFocus()

txtCPF.BackColor = &HFFFFFF 'branco

End Sub

Private Sub txtNumero_GotFocus()
txtNumero.BackColor = &HC0FFFF ' amarelo
txtNumero.SelStart = 0
txtNumero.SelLength = Len(txtNumero)
frameCheques.Enabled = False

End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtNumero_LostFocus()

txtNumero.BackColor = &HFFFFFF 'branco

End Sub

Private Sub txtSequencia_GotFocus()
txtSequencia.SelStart = 0
txtSequencia.SelLength = Len(txtSequencia)
txtSequencia.BackColor = &HC0FFFF
End Sub

Private Sub txtSequencia_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskj


If KeyAscii = 13 Then
  

    If Len(Trim(txtSequencia)) = 0 Then
        cmdLocalizarNota_Click
    Else
        'Dim nCodigoOrcamentoConsultaSequencia As double
        If Not IsNumeric(txtSequencia) Then
            MsgBox "Sequencia digitada inválida", vbExclamation
            txtSequencia = ""
            Exit Sub
        End If
        nCodigoOrcamentoConsulta = 0
        If Unificacao_2_LocalizaOrcamento(0, txtSequencia, txtSequenciaIndice) Then
           nCodigoOrcamentoConsulta = dDaoUnif.GerarResultSet("select codigo from dadosorc where codigocotacao=" & txtSequencia & " and codigoorcamento=" & txtSequenciaIndice & " and loja=" & Form1.lojaAtual.Recordset!Codigo).Fields("codigo").Value
           txtCodigoNota = nCodigoOrcamentoConsultaSequencia
           txtSequencia_GotFocus
        Else
            MsgBox "Sequencia não localizada", vbExclamation
            txtCodigoNota = "0"
            txtSequencia.SetFocus
            txtSequencia_GotFocus
            Exit Sub
        End If
        PesquisarNotaParaUnificacao
    End If
Else
    Form_KeyPress KeyAscii
End If


Exit Sub

skdjskj:
MsgBox Err.Description

End Sub


Function Inicializar_IndiceSequenciamento()
On Error GoTo skdjskj
Dim bGerarPorData As Boolean

If IIf(IsNull(Form1.lojaAtual.Recordset!TipoResetSequencialVenda), 0, Form1.lojaAtual.Recordset!TipoResetSequencialVenda) = 1 Then
   bGerarPorData = True
End If

txtSequenciaIndice = Atendimento_VerificarIndiceSequenciamento(dDaoUnif, bGerarPorData, date)

nIndiceSequenciamento = txtSequenciaIndice
Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function AtualizarTotais() As Boolean
On Error GoTo skdjskj
Dim rstTmpDadosorc As New ADODB.Recordset
Dim rstTmpItensorc As New ADODB.Recordset
Dim nTotalDescontoNotas As Currency
Dim nTotalBruto As Currency
Dim nTotalLiq As Currency
Dim nTotalDescontoOperacao As Currency
Dim nTotalDescontoAtacado As Currency

If IsNumeric(mskDescOp) Then
 nTotalDescontoOperacao = mskDescOp
End If
For i = 1 To clNotasUnificadas.Count

    Set rstTmpDadosorc = dDaoUnif.GerarResultSet("select * from dadosorc where codigo=" & clNotasUnificadas(i))
    nTotalDescontoNotas = nTotalDescontoNotas + IIf(IsNull(rstTmpDadosorc.Fields("DESCONTO").Value), 0, rstTmpDadosorc.Fields("DESCONTO").Value)
    
    nTotalDescontoAtacado = nTotalDescontoAtacado + IIf(IsNull(rstTmpDadosorc.Fields("descatacado").Value), 0, rstTmpDadosorc.Fields("descatacado").Value)
    
    'Set rstTmpItensorc = dDaoUnif.GerarResultSet("select sum(total) total from itensorc where codigo=" & clNotasUnificadas(i))
    
     Set rstTmpItensorc = dDaoUnif.GerarResultSet("select sum(total) total from itensorc where codigo=" & clNotasUnificadas(i))
    
    nTotalBruto = nTotalBruto + IIf(IsNull(rstTmpItensorc.Fields("total").Value), 0, rstTmpItensorc.Fields("total").Value)

Next
nTotalLiq = nTotalBruto - nTotalDescontoNotas - nTotalDescontoOperacao - nTotalDescontoAtacado
mskTotDescConcedidos = nTotalDescontoNotas + nTotalDescontoAtacado
mskTotalBruto = nTotalBruto
mskValorLiquido = nTotalLiq


AtualizarTotais = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub txtSequencia_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, Shift
End Sub

Private Sub txtSequencia_LostFocus()
txtSequencia.BackColor = &H80000005
End Sub

Function Unificacao_2_DefinirClientePelaNota(nCodigoNota As Double) As FUNCOES_EXTRAS.cliente
On Error GoTo sdjskj

If nCodigoNota > 0 Then
    Dim cCliente As New FUNCOES_EXTRAS.cliente
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dDaoUnif.GerarResultSet("select cliente,codcliente from dadosorc where codigo=" & nCodigoNota)
    With rstTmp
            
         If .AbsolutePosition > 0 Then
            'If .Fields("codcliente").Value = "0" Then
            '    MsgBox "Vendas para cliente consumidor não podem ser unificadas", vbExclamation
            '    Exit Function
            'End If
            If cClienteUnificacao.Codigo <> 0 And cClienteUnificacao.Codigo <> .Fields("codcliente").Value Then
               MsgBox "O Cliente atual desta unificacao é  : " & cClienteUnificacao.Codigo & " - " & cClienteUnificacao.nome & vbCrLf & vbCrLf & "A nota selecionada esta vinculada ao " & .Fields("codcliente").Value & " - " & .Fields("cliente").Value, vbExclamation
            
            Else
                If .Fields("codcliente").Value <> 0 Then
                    Dim rstDadosCliente As New ADODB.Recordset
                    
                    Set rstDadosCliente = dDaoUnif.GerarResultSet("select * from clientes where codigo=" & .Fields("codcliente").Value)
                    
                    cCliente.Codigo = .Fields("codcliente").Value
                    cCliente.nome = .Fields("cliente").Value
                    cCliente.TipoCli = UCase(IIf(IsNull(rstDadosCliente.Fields("tipocli").Value), "F", rstDadosCliente.Fields("tipocli").Value))
                    If cCliente.TipoCli = "F" Then
                        cCliente.CPF = IIf(IsNull(rstDadosCliente.Fields("CPF").Value), "", rstDadosCliente.Fields("CPF").Value)
                    Else
                        cCliente.CNPJ = IIf(IsNull(rstDadosCliente.Fields("CPF").Value), "", rstDadosCliente.Fields("CPF").Value)
                    End If
                End If
                
            End If
         End If
    End With
Else
    cCliente.Codigo = "0"
    cCliente.nome = "** Consumidor **"
End If


Set Unificacao_2_DefinirClientePelaNota = cCliente

Exit Function
sdjskj:
MsgBox Err.Description
Resume Next
End Function

Function GridRecebimento_TiposDePagamento_UI() As Boolean
On Error GoTo sdjskj
Dim cSQLTiposPagto As String

If cClienteUnificacao.Codigo = "0" Or cClienteUnificacao.nome = "** Consumidor **" Then
   cSQLTiposPagto = "select * from [TiposdePagamentos] where  DESTINO IN ( 'Caixa','Cartao de Credito' ) AND (Bloqueado <> 1) OR (Bloqueado IS NULL OR Bloqueado IS NULL) AND LOJA=" & RetornaCodigoLojaMatriz()
    'data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & Form1.lojaAtual.Recordset!Codigo & ") AND (DESTINO = 'Caixa' OR DESTINO = 'A Receber & Crediario' OR " & _
    '"DESTINO = 'Cheques Recebidos' OR DESTINO = 'Cartao de Credito') AND (Bloqueado <> 1 OR Bloqueado IS NULL) AND (grupoforma = '1.1') ORDER BY grupoforma, Descricao"
Else
    cSQLTiposPagto = "SELECT * FROM TiposdePagamentos WHERE (loja = " & RetornaCodigoLojaMatriz() & _
    ") AND DESTINO IN ('** NAO DEFINIDO **' ,'Caixa' ,'A Receber & Crediario' ,'Cheques Recebidos' ,'Cartao de Credito', '** CONDICIONAL **','** FATURADA **','** ENCOMENDA **') AND (Bloqueado <> 1 OR Bloqueado IS NULL) ORDER BY Descricao"
End If

Set dbgTiposDePagamento.DataSource = dDaoUnif.GerarResultSet(cSQLTiposPagto)


GridRecebimento_TiposDePagamento_UI = True

Exit Function

sdjskj:
MsgBox Err.Description

End Function

Function GridRecebimento_UI() As Boolean
On Error GoTo sdjskj

Dim nTotalLiquido As Currency
If IsNumeric(mskValorLiquido) Then
    nTotalLiquido = CCur(mskValorLiquido)
End If

If nTotalLiquido <= 0 Then
   MsgBox "Não existe nenhum valor para receber ", vbExclamation
   txtCodigoNota.SetFocus
   Exit Function
End If


If Not GridRecebimento_TiposDePagamento_UI Then Exit Function


GridRecebimento_UI = True
Exit Function

sdjskj:
MsgBox Err.Description

End Function

Function Rst_Parcorc() As ADODB.Recordset
On Error GoTo sdjskj

If rstParcOrc.State <> 1 Then
   Set rstParcOrc = New ADODB.Recordset
   rstParcOrc.Fields.Append "Parcela", adInteger
   rstParcOrc.Fields.Append "data", adDate
   rstParcOrc.Fields.Append "Valor", adCurrency
   rstParcOrc.Fields.Append "CodForma", adInteger
   rstParcOrc.Fields.Append "Destino", adVarChar, 50
   rstParcOrc.Fields.Append "Cartao", adInteger
   rstParcOrc.Fields.Append "avista", adVarChar, 1
   rstParcOrc.Fields.Append "controle", adVarChar, 20
   
   rstParcOrc.Open , , adOpenStatic, adLockBatchOptimistic
End If

Set Rst_Parcorc = rstParcOrc

Exit Function

sdjskj:
MsgBox Err.Description

End Function
Function Rst_Pagtoorc() As ADODB.Recordset
On Error GoTo sdjskj

If rstPagtoOrc.State <> 1 Then
   Set rstPagtoOrc = New ADODB.Recordset
   rstPagtoOrc.Fields.Append "Codforma", adInteger
   rstPagtoOrc.Fields.Append "forma", adVarChar, 10
   rstPagtoOrc.Fields.Append "grupoforma", adVarChar, 100
   rstPagtoOrc.Fields.Append "Valor", adCurrency
   rstPagtoOrc.Fields.Append "Parcelas", adInteger
   rstPagtoOrc.Fields.Append "PrimeiroVencimento", adDate
   rstPagtoOrc.Fields.Append "Destino", adVarChar, 50
   rstPagtoOrc.Fields.Append "Cartao", adInteger
   rstPagtoOrc.Fields.Append "avista", adVarChar, 1
   rstPagtoOrc.Fields.Append "perc", adCurrency
   
   
   
   
   rstPagtoOrc.Open , , adOpenStatic, adLockBatchOptimistic
End If

Set Rst_Pagtoorc = rstPagtoOrc

Exit Function

sdjskj:
MsgBox Err.Description

End Function


Function Unificacao_2_PagtoorcValorInformado() As Currency
On Error GoTo sdjskj
Dim nValorRecebido As Currency
Dim nIndice As Integer
With Rst_Pagtoorc
    If .RecordCount > 0 Then
       .MoveFirst
    
       nIndice = .AbsolutePosition
        While Not .EOF
                 nValorRecebido = nValorRecebido + .Fields("valor").Value
                 .MoveNext
        Wend
        .MoveFirst
        .Move nIndice
    End If
End With

Unificacao_2_PagtoorcValorInformado = nValorRecebido

Exit Function

sdjskj:
MsgBox Err.Description

End Function

Function Unificacao_2_RegistrarPagtoorc(nCodigoForma As Integer, cNomeForma As String, nValorForma As Currency, bCheque As Boolean, cDestino As String, cForma As String, nCartao As Integer, cAvista As String) As Boolean
On Error GoTo sdjskj

With Rst_Pagtoorc
    If .RecordCount > 0 Then
       .MoveFirst
       .Find "codforma=" & nCodigoForma
       If Not .EOF Then
           MsgBox "A forma de pagamento já foi informada", vbExclamation
           Exit Function
       End If
    End If
    Dim nPerc As Currency
    If cDestino = "Cartao de Credito" Then
       Dim rstCartao As New ADODB.Recordset
       Set rstCartao = dDaoUnif.GerarResultSet("select isnull(percavista,0) percavista from cartoes where codigocartao=" & nCartao)
       If rstCartao.RecordCount > 0 Then
           nPerc = rstCartao.Fields("percavista").Value
       End If
    End If
    
    .AddNew
    .Fields("codforma").Value = nCodigoForma
    .Fields("grupoforma").Value = cNomeForma
    .Fields("valor").Value = nValorForma
    .Fields("destino").Value = cDestino
    .Fields("forma").Value = cForma
    .Fields("cartao").Value = nCartao
    .Fields("avista").Value = cAvista
    .Fields("perc").Value = nPerc
    
    
End With

If Not Unificacao_2_GerarParcelas(nCodigoForma, nValorForma, , , cDestino) Then
   rstPagtoOrc.CancelUpdate
   Exit Function
End If

Rst_Pagtoorc.Fields("parcelas").Value = nParcelasAReceber
Rst_Pagtoorc.Fields("primeirovencimento").Value = dPrimeiroVencimento
Rst_Pagtoorc.Update
Rst_Pagtoorc.MoveLast

If bCheque Then
    If Not Unificacao_2_GerarCheques(nCodigoForma, nValorForma, nParcelasAReceber, IIf(cClienteUnificacao.CNPJ = "", cClienteUnificacao.CPF, cClienteUnificacao.CNPJ), cClienteUnificacao.nome) Then Exit Function
    
    Set dbgCheques.DataSource = Rst_Cheques
End If

Unificacao_2_RegistrarPagtoorc = True

Exit Function

sdjskj:
MsgBox Err.Description

End Function


Function Unificacao_2_AtualizarTotaisRecebidos() As Boolean
On Error GoTo sdjskj

With Rst_Pagtoorc
     
     Dim nTotalRecebido As Currency
     Dim nTotalLiq As Currency
     
     If IsNumeric(mskValorLiquido) Then
        nTotalLiq = CCur(mskValorLiquido)
     End If
     
     
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 nTotalRecebido = nTotalRecebido + .Fields("valor").Value
                 .MoveNext
        Wend
        .MoveLast
     End If
     mskValorRecebido = nTotalRecebido
     mskValorPendente = nTotalLiq - nTotalRecebido
    
End With

Unificacao_2_AtualizarTotaisRecebidos = True

Exit Function

sdjskj:
MsgBox Err.Description


End Function


Function Unificacao_2_GerarParcelas(nCodigoForma As Integer, nValor As Currency, Optional nParcela As Integer, Optional dPrimeiroVectoAtual As Date, Optional cDestino As String) As Boolean
On Error GoTo sdjskj
 
'Dim nParcelasAReceber As Integer
Dim nUltimaParcela As Integer
Dim rstData11 As New ADODB.Recordset
Dim nValorParcela As Currency
Dim nValorDiferenca  As Currency
Dim nQtParcelasAutomatica As Integer
'Dim dPrimeiroVencimento  As Date
Set rstData11 = dbgTiposDePagamento.DataSource
nQtParcelasAutomatica = IIf(IsNull(rstData11!juros), 1, rstData11!juros)
dPrimeiroVencimento = CDate("01/01/01")
nParcelasAReceber = 0
If nParcela = 0 Then
    DetalheForma.nDiasIntervalo = IIf(IsNull(rstData11!intervalo), 30, rstData11!intervalo)
    DetalheForma.vFormulario = "Unificacao2"
    DetalheForma.vTipoPagamento = rstData11!destino
    DetalheForma.nQTParcelaAuto = nQtParcelasAutomatica
    DetalheForma.Show 1
Else
    dPrimeiroVencimento = dPrimeiroVectoAtual
    nParcelasAReceber = nParcela
End If

If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
   Exit Function
End If '

nValorParcela = Round2(nValor / nParcelasAReceber, 2)

nValorDiferenca = Round2(nValor - (nValorParcela * nParcelasAReceber), 2)

With Rst_Parcorc
    If .RecordCount > 0 Then
       .MoveLast
       nUltimaParcela = .Fields("parcela").Value
    End If
    For i = 1 To nParcelasAReceber
        nUltimaParcela = nUltimaParcela + 1
        .AddNew
        !parcela = nUltimaParcela
        !Data = DateAdd("M", i - 1, dPrimeiroVencimento)
        !CodForma = nCodigoForma
        !valor = nValorParcela + IIf(i = nParcelasAReceber, nValorDiferenca, 0)
        !destino = cDestino
        .Update
    Next
End With

Set dbgParcorc.DataSource = Rst_Parcorc

Unificacao_2_GerarParcelas = True

Exit Function

sdjskj:
MsgBox Err.Description
End Function


Function Unificacao_2_BloquearAcessoANota(nCodigNota As Double) As Boolean
On Error GoTo sdjskj

Dim cMensagemConcorrencia As String

cMensagemConcorrencia = ccControleConcorrencia.Concorrencia_VerificarNotaBloqueada(nCodigNota)
If Len(Trim(cMensagemConcorrencia)) > 0 Then
   MsgBox "Não foi possível obter acesso exclusivo a nota" & vbCrLf & vbCrLf & cMensagemConcorrencia, vbExclamation
   
   Exit Function
  
End If

Unificacao_2_BloquearAcessoANota = True

Exit Function

sdjskj:
MsgBox Err.Description


End Function

Function Rst_Cheques() As ADODB.Recordset
On Error GoTo sdjskj

If rstCheques.State <> 1 Then
   Set rstCheques = New ADODB.Recordset
   rstCheques.Fields.Append "CodForma", adInteger
   rstCheques.Fields.Append "Parcela", adInteger
   rstCheques.Fields.Append "Vencimento", adDate
   rstCheques.Fields.Append "Valor", adCurrency
   rstCheques.Fields.Append "Banco", adVarChar, 50
   rstCheques.Fields.Append "numero", adVarChar, 50
   rstCheques.Fields.Append "Agencia", adVarChar, 50
   rstCheques.Fields.Append "Conta", adVarChar, 50
   rstCheques.Fields.Append "CPFTitular", adVarChar, 50
   rstCheques.Fields.Append "Titular", adVarChar, 100
   rstCheques.Fields.Append "CodTitular", adInteger
   
   rstCheques.Open , , adOpenStatic, adLockBatchOptimistic
End If

Set Rst_Cheques = rstCheques

Exit Function

sdjskj:
MsgBox Err.Description

End Function


Function Unificacao_2_GerarCheques(nCodForma As Integer, nValor As Currency, nParcelas As Integer, cCPF As String, cNomeTitular As String) As Boolean
On Error GoTo sdkjsjk

Dim nParcelasAtual As Integer
With Rst_Cheques
      Rst_Cheques.Filter = ""
      Rst_Parcorc.MoveFirst
      While Not Rst_Parcorc.EOF
            .AddNew
            If Rst_Parcorc.Fields("codforma").Value = nCodForma Then
                nParcelasAtual = nParcelasAtual + 1
                .Fields("codforma").Value = nCodForma
                .Fields("parcela").Value = nParcelasAtual
                .Fields("valor").Value = Rst_Parcorc.Fields("valor").Value
                .Fields("vencimento").Value = Rst_Parcorc.Fields("data").Value
                .Fields("CPFTitular").Value = cCPF
                .Fields("Titular").Value = cNomeTitular
                Rst_Cheques.Update
            End If
            Rst_Parcorc.MoveNext
      Wend
End With

Rst_Cheques.Filter = "codforma=" & nCodForma

Unificacao_2_GerarCheques = True
Exit Function
sdkjsjk:
MsgBox Err.Description
End Function
Function LimparRst() As Boolean
On Error GoTo sdkjsjk

If Rst_Cheques.RecordCount > 0 Then
   Rst_Cheques.MoveFirst
   While Not Rst_Cheques.EOF
            Rst_Cheques.Delete
            Rst_Cheques.MoveNext
   Wend
End If

If Rst_Pagtoorc.RecordCount > 0 Then
   Rst_Pagtoorc.MoveFirst
   While Not Rst_Pagtoorc.EOF
            Rst_Pagtoorc.Delete
            Rst_Pagtoorc.MoveNext
   Wend
End If

If Rst_Parcorc.RecordCount > 0 Then
   Rst_Parcorc.MoveFirst
   While Not Rst_Parcorc.EOF
            Rst_Parcorc.Delete
            Rst_Parcorc.MoveNext
   Wend
End If

LimparRst = True





Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Sub txtTitular_GotFocus()

txtTitular.BackColor = &HC0FFFF ' amarelo
txtTitular.SelStart = 0
txtTitular.SelLength = Len(txtTitular)
frameCheques.Enabled = False

End Sub

Private Sub txtTitular_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txtTitular_LostFocus()
txtTitular.BackColor = &HFFFFFF 'branco

End Sub

Function Unificacao_2_Efetivar() As Boolean
On Error GoTo skdjsk

If Not Unificacao_2_Validar() Then Exit Function


Unificacao_2_Efetivar = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function Unificacao_2_Validar() As Boolean
On Error GoTo skdjsk
Dim nValorLiquido As Currency
Dim nValorRecebido As Currency



If clNotasUnificadas.Count = 0 Then
    MsgBox "Não foi informado nenhuma nota", vbExclamation
    Exit Function
End If

If IsNumeric(mskValorLiquido) Then
   nValorLiquido = mskValorLiquido
End If

If IsNumeric(mskValorRecebido) Then
   nValorRecebido = CCur(mskValorRecebido)
End If

If nValorLiquido <> nValorRecebido Then
    MsgBox "o valor recebido [ " & FormatarNumeroPadraoRegional_2(CStr(nValorRecebido)) & " ]  nao confere com o valor liquido [ " & FormatarNumeroPadraoRegional_2(CStr(nValorLiquido)) & " ]", vbExclamation
    Unificacao_2_Validar = False
    Exit Function
End If

With Rst_Pagtoorc
     If .RecordCount > 0 Then
        .MoveFirst
        Dim nValorFormaCheque As Currency
        Dim nValorChequeS As Currency
        Dim bTemFormapagtoQuePrecisaDeCliente As Boolean
        While Not .EOF
                  If .Fields("destino").Value = "A Receber & Crediario" Or .Fields("destino").Value = "Cheques Recebidos" Then
                    bTemFormapagtoQuePrecisaDeCliente = True
                  End If
                  If .Fields("destino").Value = "Cheques Recebidos" Then
                     nValorFormaCheque = .Fields("valor").Value
                     Rst_Cheques.Filter = ""
                     Rst_Cheques.Filter = "CODFORMA=" & .Fields("CODFORMA").Value
                     If Rst_Cheques.RecordCount > 0 Then
                        Rst_Cheques.MoveFirst
                        While Not Rst_Cheques.EOF
                                nValorChequeS = nValorChequeS + Rst_Cheques.Fields("VALOR").Value
                                Rst_Cheques.MoveNext
                        Wend
                        If nValorFormaCheque <> nValorChequeS Then
                           MsgBox "O valor da forma de pagamento " & .Fields("GRUPOFORMA").Value & " [ " & FormatarNumeroPadraoRegional_2(CStr(nValorFormaCheque)) & " ] nao confere com a somatoria dos cheques [ " & FormatarNumeroPadraoRegional_2(CStr(nValorChequeS)) & " ]", vbExclamation
                           Exit Function
                        End If
                     End If
                  End If
                  .MoveNext
        Wend
        
        If bTemFormapagtoQuePrecisaDeCliente Then
            If cClienteUnificacao.Codigo = 0 Then
               MsgBox "A venda possui forma(s) de pagamento que exigem a escolha de uma cliente", vbInformation
               Unificacao_2_Validar = False
               Exit Function
            End If
        End If
        
        
        
        
     End If
End With
Dim rstTmpAbrirCx As New ADODB.Recordset

Set rstTmpAbrirCx = dDaoUnif.GerarResultSet("select * from abrircaixa where controlecx='" & cControleCX & "' and tipooperacao='F'")

If rstTmpAbrirCx.RecordCount > 0 Then
    MsgBox "O caixa atual foi fechado", vbInformation, "Caixa está fechado"
            
    Unificacao_2_Validar = False
    Exit Function
End If

Unificacao_2_Validar = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function Unificacao_2_PrepararCargaUnificacao() As Boolean
On Error GoTo skdjsk
Dim rstAbrir As New ADODB.Recordset

Set rstAbrir = dDaoUnif.GerarResultSet("SELECT * FROM caixas WHERE Status = 'A' and codigo = " & cCodCaixa & " and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")")

If rstAbrir.RecordCount = 0 Then
   MsgBox "O caixa não esta aberto", vbInformation, Me.Caption
   Exit Function
End If

If IIf(IsNull(rstAbrir.Fields("caixaoff").Value), False, rstAbrir.Fields("caixaoff").Value) Then
   MsgBox "O Caixa selecionado é um CAIXA OFFLINE. ACESSO SOMENTE NO PDV", vbExclamation
   Exit Function
End If



nFilialVenda = IIf(IsNull(rstAbrir!Filial), 0, rstAbrir!Filial)

If nFilialVenda = 0 Then
   MsgBox "Não existe filial vinculada ao caixa", vbExclamation
   Exit Function
End If

txtOperador = vNomeUsuario

txtCaixa = IIf(IsNull(rstAbrir.Fields("nome").Value), "CAIXA", rstAbrir.Fields("nome").Value)

nObjetoCaixaUnif = rstAbrir.Fields("codigo").Value

nCodCaixaUnif = CodOperadorCaixa

cControleCX = rstAbrir.Fields("controlecx").Value

bLocalizarPeloCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo), False, Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo)


Unificacao_2_PrepararCargaUnificacao = True

Exit Function
skdjsk:
MsgBox Err.Description


End Function
Function NomeUsuario(nCodigoUsuario As Integer) As String
On Error GoTo skdjskdj

Dim rstDadosUsuario As ADODB.Recordset
Set rstDadosUsuario = dDaoUnif.GerarResultSet("select nome from usuario where codigo=" & nCodigoUsuario)

If rstDadosUsuario.RecordCount > 0 Then NomeUsuario = rstDadosUsuario!nome

Exit Function
skdjskdj:
MsgBox Err.Description

End Function

Function ConsultarUnificacao(cMensagem As String, nPosTop As Double, nPosLeft As Double) As Double
On Error GoTo DKFJDK


ConsultarUnificacao = CapturarValores_Codigo(cMensagem, nPosLeft, nPosTop)
 
Exit Function
DKFJDK:
MsgBox Err.Description

End Function


Public Function ImprimeOrcamentoModoTexto(nCopias As Variant, docgerado As Double) As Integer
 On Error GoTo eorjkrj
         
         
         
         
         Dim vPortaImpressora As String
         vPortaImpressora = GetImpressoraOrcamento()
         If Len(Trim(vPortaImpressora)) > 0 Then
             Open Trim(vPortaImpressora) For Output As #1
         Else
               Open "DinArquivImpresso.dai" For Output As #1
               ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
         End If
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
'         Print #1, cNomeEmpresaAtiva
'
'         Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
'         Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
'         Print #1, "------------------------------------------------"
         Print #1, "UNIFICACAO DE COTACOES No: " & docgerado & "U"
         Dim rstDadosUnificacao As New ADODB.Recordset
         
         Set rstDadosUnificacao = dDaoUnif.GerarResultSet("select do.*, du.notaprincipal,du.desconto DescontoUnificacao from dadosorc do inner join dadosunificacao du on du.notaprincipal=do.codigo where du.docgerado=" & docgerado)
         
         Print #1, rstDadosUnificacao.Fields("data").Value & "   " & rstDadosUnificacao.Fields("hora").Value
         Print #1, rstDadosUnificacao.Fields("codcliente").Value & " - " & rstDadosUnificacao.Fields("cliente").Value
         Dim data4 As New ADODB.Recordset
         'If dbcombo1 <> "** Consumidor **" Then
          '  Set data4 = dDaoUnif.GerarResultSet("select * from clientes where codigo=" & rstDadosUnificacao.Fields("codcliente").Value & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")")

         '   Print #1, "Endereço: " & data4.Recordset!Endereco
         '   Print #1, "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         
         Print #1, "------------------------------------------------"
         Dim nValorNotaUnificada As Currency
         Dim nValorDescontoNotaUnificada As Currency
         Dim nTotalValorNotaUnificada As Currency
         
         nValorDescontoNotaUnificada = IIf(IsNull(rstDadosUnificacao.Fields("DescontoUnificacao").Value), 0, rstDadosUnificacao.Fields("DescontoUnificacao").Value)
         
         Print #1, "DETALHAMENTO -----------------------------------"
                 Dim notaunificadas As New ADODB.Recordset
                 Set notaunificadas = dDaoUnif.GerarResultSet("select nu.*,do.codigocotacao,do.codigoorcamento from notasunificadas nu inner join dadosorc do on do.codigo=nu.nota where nu.docgerado=" & Val(docgerado))
                 
                 With notaunificadas
                      If .RecordCount > 0 Then
                         .MoveFirst
                         Dim data3 As New ADODB.Recordset
                         While Not .EOF
                                Set data3 = dDaoUnif.GerarResultSet("select * from vendedor where codigo='" & !Vendedor & "'")
                                
                                
                                If data3.RecordCount > 0 Then
                                   cNomeVendedor = data3!nome
                                Else
                                   cNomeVendedor = ""
                                End If
                                nValorNotaUnificada = dDaoUnif.GerarResultSet("select sum(total) TotalNota from itensorc where codigo=" & !nota)!TotalNota
                                
                                nTotalValorNotaUnificada = nTotalValorNotaUnificada + nValorNotaUnificada
                                
                                Print #1, "SEQ: " & !codigocotacao & " - " & cNomeVendedor & " - R$ " & Format(nValorNotaUnificada, "###,##0.00")
                                
                                .MoveNext
                                
                         Wend
                      End If
                 End With
         
         
         'Print #1, "------------------------------------------------"
         'Print #1, "Ref.  Descrição      Qt.     Preco         Total"
         'Print #1, "------------------------------------------------"
         Dim rstTotalItens As New ADODB.Recordset
         Set rstTotalItens = dDaoUnif.GerarResultSet("select isnull(sum(io.quantidade),0) totalitens from itensorc io inner join notasunificadas nu on nu.nota=io.codigo where nu.docgerado=" & docgerado)
         Print #1, "------------------------------------------------"
         Print #1, "             TOTAL BRUTO R$ " & Format(nTotalValorNotaUnificada, "##,##0.00")
         Print #1, "                DESCONTO R$ " & Format(nValorDescontoNotaUnificada, "##,##0.00")
         Print #1, "              TOTAL LIQ. R$ " & Format(nTotalValorNotaUnificada - nValorDescontoNotaUnificada, "##,##0.00")
         Print #1, "             TOTAL DE ITENS " & rstTotalItens.Fields("totalitens").Value
         Print #1, "------------------------------------------------"
         
         
            Print #1, "Forma de Pagamento"
            Print #1, "------------------------------------------------"
            Dim data5 As New ADODB.Recordset
            Set data5 = dDaoUnif.GerarResultSet("select * from pagtoorc where codigo=" & rstDadosUnificacao.Fields("notaprincipal").Value)
            With data5
                 .MoveFirst
                 While Not data5.EOF
                      Print #1, !CodForma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
            End With
            Print #1, "------------------------------------------------"
            Dim data7 As New ADODB.Recordset
            Set data7 = dDaoUnif.GerarResultSet("select * from parcorc where codigo=" & rstDadosUnificacao.Fields("notaprincipal").Value)
            With data7
                 .MoveLast
                 If .RecordCount >= 1 And !Data <> date Then
                    .MoveFirst
                    Print #1, "Detalhes do Pagamento"
                    Print #1, "------------------------------------------------"
                    
                    While Not .EOF
                          If !Data <> date Then
                             Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                          End If
                         .MoveNext
                    Wend
                    
                    Print #1, ""
            '        Print #1, ""
            '         Print #1, "------------------------------------------------"
             '       Print #1, "RECONHECO E PAGAREI A QUANTIA ACIMA"
                 End If
            End With
              If Not IsNull(Form1.lojaAtual.Recordset!mensagem) Then
               
               Print #1, Form1.lojaAtual.Recordset!mensagem
            End If
            Print #1, "DOCUMENTO SEM VALOR FISCAL"
            'Print #1, "------------------------------------------------"
            
            'If IsNull(datPrimaryRs.Recordset!entrega) = False Then
            '   Print #1, "End. de Entrega"
            '   Print #1, datPrimaryRs.Recordset!entrega
            'End If
         
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Close #1
         If Len(ArvImpresso1) > 0 Then
            Open ArvImpresso1 For Input As #1
                 ArvImpresso2 = Input(LOF(1), #1)
            Close
            Dim pImpressoraSelecionada  As Printer
            Set pImpressoraSelecionada = pImpressoras.ImpressorasDisponiveis.Item(1)
            
            If Not pImpressoraSelecionada Is Nothing Then
               Set Printer = pImpressoraSelecionada
                Printer.Print " "
                Printer.Print " "
                Printer.Print ArvImpresso2
                Printer.EndDoc
            End If
        
            
            
         End If
         
Exit Function
eorjkrj:
MsgBox Err.Description
Resume Next
End Function

Function ValorEmAbertoDuplicata(nCodigoCliente As Double, nLojaAtual As Integer, Optional bAtraso As Boolean) As Currency

On Error GoTo sdkjskdsk
        
        Dim nValorDuplicata As Currency
        Dim RST_TMP As New ADODB.Recordset
         
        Set RST_TMP = dDaoUnif.GerarResultSet("select * from areceber where codcliente='" & nCodigoCliente & "' and loja=" & nLojaAtual & " and situacao <>'Q'" & IIf(bAtraso, "and datediff(d,dataresto,getdate())>0", ""))
         
 
        With RST_TMP
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                 
                           nValorDuplicata = nValorDuplicata + IIf(IsNull(!Valorrestante), 0, !Valorrestante)
                           .MoveNext
                           
                 Wend
              End If
        End With
        
        ValorEmAbertoDuplicata = nValorDuplicata
        
        
Exit Function
sdkjskdsk:
MsgBox Err.Description
Resume Next
        
End Function

