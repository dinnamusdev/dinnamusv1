VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form CheckOut 
   BackColor       =   &H00008080&
   BorderStyle     =   0  'None
   Caption         =   "Check-Out DinnamuS"
   ClientHeight    =   8955
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00404040&
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   Picture         =   "CheckOut.frx":0000
   ScaleHeight     =   8955
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataListLib.DataCombo ITENSCANCELADO 
      Bindings        =   "CheckOut.frx":3D54
      Height          =   375
      Left            =   1650
      TabIndex        =   25
      Top             =   1665
      Visible         =   0   'False
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   661
      _Version        =   393216
      ListField       =   "PRODUTO"
      BoundColumn     =   "PRODUTO2"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Tarja 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1520
      Left            =   -30
      TabIndex        =   40
      Top             =   3150
      Visible         =   0   'False
      Width           =   12015
      Begin VB.Frame Frame4 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1125
         Left            =   2280
         TabIndex        =   47
         Top             =   360
         Visible         =   0   'False
         Width           =   8280
         Begin VB.CommandButton admTEF 
            BackColor       =   &H00E0E0E0&
            CausesValidation=   0   'False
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
            Height          =   810
            Left            =   5820
            MaskColor       =   &H00000000&
            Picture         =   "CheckOut.frx":3D6B
            Style           =   1  'Graphical
            TabIndex        =   68
            Top             =   120
            Width           =   2265
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   4
            Left            =   3000
            Picture         =   "CheckOut.frx":4639
            Style           =   1  'Graphical
            TabIndex        =   51
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   7
            Left            =   120
            Picture         =   "CheckOut.frx":77A1
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   5
            Left            =   1560
            Picture         =   "CheckOut.frx":AAAC
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   6
            Left            =   4440
            Picture         =   "CheckOut.frx":DDD7
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   120
            Width           =   1200
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   3690
         TabIndex        =   61
         Top             =   375
         Visible         =   0   'False
         Width           =   4530
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   14
            Left            =   240
            Picture         =   "CheckOut.frx":10E46
            Style           =   1  'Graphical
            TabIndex        =   64
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   13
            Left            =   1680
            Picture         =   "CheckOut.frx":141A2
            Style           =   1  'Graphical
            TabIndex        =   63
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   12
            Left            =   3120
            Picture         =   "CheckOut.frx":17260
            Style           =   1  'Graphical
            TabIndex        =   62
            Top             =   120
            Width           =   1200
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   3885
         TabIndex        =   41
         Top             =   345
         Visible         =   0   'False
         Width           =   4770
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   3
            Left            =   3120
            Picture         =   "CheckOut.frx":1A49E
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   2
            Left            =   1680
            Picture         =   "CheckOut.frx":1D55C
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   0
            Left            =   240
            Picture         =   "CheckOut.frx":20A68
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            Caption         =   "Con&firmar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   1
            Left            =   3360
            Picture         =   "CheckOut.frx":23B68
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   3120
         TabIndex        =   52
         Top             =   345
         Visible         =   0   'False
         Width           =   7245
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            Caption         =   "Canc. Cupom - F5"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   15
            Left            =   5655
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   11
            Left            =   4335
            Picture         =   "CheckOut.frx":26691
            Style           =   1  'Graphical
            TabIndex        =   56
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   9
            Left            =   1560
            Picture         =   "CheckOut.frx":29796
            Style           =   1  'Graphical
            TabIndex        =   55
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   8
            Left            =   120
            Picture         =   "CheckOut.frx":2CA6B
            Style           =   1  'Graphical
            TabIndex        =   54
            Top             =   120
            Width           =   1200
         End
         Begin VB.CommandButton BTControle 
            BackColor       =   &H00E7F2F5&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   800
            Index           =   10
            Left            =   3000
            Picture         =   "CheckOut.frx":2FDE6
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   120
            Width           =   1200
         End
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "DinnamuS Check-Out"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4680
         TabIndex        =   46
         Top             =   0
         Width           =   3135
      End
      Begin VB.Image Image5 
         Height          =   300
         Left            =   0
         Picture         =   "CheckOut.frx":33110
         Stretch         =   -1  'True
         Top             =   0
         Width           =   12015
      End
   End
   Begin VB.ListBox List1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      IntegralHeight  =   0   'False
      ItemData        =   "CheckOut.frx":34FA6
      Left            =   1245
      List            =   "CheckOut.frx":34FA8
      TabIndex        =   32
      Top             =   7410
      Width           =   9825
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Caption         =   "Frame7"
      Height          =   510
      Left            =   675
      TabIndex        =   66
      Top             =   8145
      Width           =   345
      Begin VB.Image Image2 
         Appearance      =   0  'Flat
         Height          =   240
         Left            =   30
         Picture         =   "CheckOut.frx":34FAA
         Stretch         =   -1  'True
         Top             =   30
         Visible         =   0   'False
         Width           =   225
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "CheckOut.frx":36CA4
      Height          =   300
      Left            =   8235
      TabIndex        =   57
      Top             =   1320
      Visible         =   0   'False
      Width           =   3690
      _ExtentX        =   6509
      _ExtentY        =   529
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14286847
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   15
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
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3149,858
         EndProperty
      EndProperty
   End
   Begin VB.Frame FrImpressora 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   660
      TabIndex        =   24
      Top             =   7770
      Width           =   11025
      Begin DevPowerFlatBttn.FlatBttn BTCaixa 
         Height          =   315
         Left            =   7575
         TabIndex        =   36
         Top             =   435
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         Style           =   1
         BackColor       =   11650759
         Caption         =   "Caixa - F7"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   2637384
         Object.ToolTipText     =   ""
      End
      Begin DevPowerFlatBttn.FlatBttn BTOperac 
         Height          =   315
         Left            =   5985
         TabIndex        =   37
         Top             =   435
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Style           =   1
         BackColor       =   11650759
         Caption         =   "Operações - F6"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   2637384
         Object.ToolTipText     =   ""
      End
      Begin DevPowerFlatBttn.FlatBttn BTVendas 
         Height          =   315
         Left            =   4680
         TabIndex        =   38
         Top             =   450
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         Style           =   1
         BackColor       =   11650759
         Caption         =   "Vendas - F5"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   2637384
         Object.ToolTipText     =   ""
      End
      Begin DevPowerFlatBttn.FlatBttn BTCliente 
         Height          =   315
         Left            =   8610
         TabIndex        =   39
         Top             =   435
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   556
         Style           =   1
         BackColor       =   11650759
         Caption         =   "Cliente - F8"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   2637384
         Object.ToolTipText     =   ""
      End
      Begin DevPowerFlatBttn.FlatBttn FlatBttn1 
         Height          =   315
         Left            =   9840
         TabIndex        =   71
         Top             =   435
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         Style           =   1
         BackColor       =   11650759
         Caption         =   "Fidel. - F10"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   2637384
         Object.ToolTipText     =   ""
      End
      Begin VB.Label lbTotalitens 
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Itens: "
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E7F2F5&
         Height          =   270
         Left            =   2820
         TabIndex        =   35
         Top             =   435
         Width           =   2085
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Itens Vendidos - F11"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E7F2F5&
         Height          =   270
         Left            =   435
         TabIndex        =   34
         Top             =   450
         Width           =   2205
      End
      Begin VB.Image Image4 
         Height          =   945
         Left            =   -30
         Picture         =   "CheckOut.frx":36CBA
         Stretch         =   -1  'True
         Top             =   30
         Width           =   11115
      End
   End
   Begin VB.Frame frmImagem 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   465
      Left            =   11070
      TabIndex        =   33
      Top             =   7785
      Visible         =   0   'False
      Width           =   945
      Begin VB.Image imgLogoLoja 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   3255
         Left            =   75
         Stretch         =   -1  'True
         Top             =   105
         Width           =   4870
      End
   End
   Begin VB.TextBox Produto 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   105
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   2025
      Width           =   11850
   End
   Begin DevPowerFlatBttn.FlatBttn Command1 
      Height          =   315
      Left            =   6045
      TabIndex        =   26
      Top             =   1695
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "&Qtd. Auto"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin MSMask.MaskEdBox HoraExt 
      DragMode        =   1  'Automatic
      Height          =   255
      Left            =   10920
      TabIndex        =   23
      Top             =   0
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   0
      ForeColor       =   16777215
      AutoTab         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   """às"" HH:mm:ss"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   585
      Left            =   0
      TabIndex        =   16
      Top             =   720
      Width           =   11985
      Begin VB.CommandButton cmdTbPreco 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Tb.Preço"
         Height          =   270
         Left            =   6150
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   -30
         Width           =   1275
      End
      Begin VB.CommandButton cmdVendedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Vendedor"
         Height          =   270
         Left            =   3315
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   -30
         Width           =   1275
      End
      Begin VB.TextBox dcCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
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
         Height          =   360
         Left            =   8700
         TabIndex        =   59
         Top             =   225
         Width           =   3195
      End
      Begin VB.TextBox txCodCliente 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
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
         Height          =   360
         Left            =   8250
         TabIndex        =   58
         Top             =   225
         Width           =   285
      End
      Begin MSDataListLib.DataCombo dcVendedor 
         Height          =   285
         Left            =   3315
         TabIndex        =   69
         Top             =   240
         Width           =   2820
         _ExtentX        =   4974
         _ExtentY        =   503
         _Version        =   393216
         Style           =   2
         BackColor       =   0
         ForeColor       =   16777215
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcTbPreco 
         Height          =   285
         Left            =   6165
         TabIndex        =   73
         Top             =   240
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   503
         _Version        =   393216
         Style           =   2
         BackColor       =   0
         ForeColor       =   16777215
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image Alerta 
         Height          =   240
         Left            =   11655
         Picture         =   "CheckOut.frx":3C78D
         Top             =   45
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label blCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente (F9):           - "
         ForeColor       =   &H00E0E0E0&
         Height          =   240
         Left            =   8235
         TabIndex        =   60
         Top             =   0
         Width           =   1320
      End
      Begin VB.Label Operador 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1305
         TabIndex        =   20
         Top             =   225
         Width           =   1935
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Operador:"
         ForeColor       =   &H00E0E0E0&
         Height          =   240
         Left            =   1290
         TabIndex        =   19
         Top             =   -15
         Width           =   1065
      End
      Begin VB.Label NumeroVenda 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   135
         TabIndex        =   18
         Top             =   225
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Venda :"
         ForeColor       =   &H00E0E0E0&
         Height          =   240
         Left            =   150
         TabIndex        =   17
         Top             =   0
         Width           =   810
      End
   End
   Begin VB.TextBox CodProd 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   135
      TabIndex        =   0
      Top             =   1665
      Width           =   1515
   End
   Begin VB.TextBox qtd 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2280
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   3480
      Width           =   1455
   End
   Begin MSMask.MaskEdBox Preco 
      Height          =   615
      Left            =   90
      TabIndex        =   3
      Top             =   3480
      Width           =   2115
      _ExtentX        =   3731
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;-#,##0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox Subtotal 
      Height          =   615
      Left            =   3840
      TabIndex        =   7
      Top             =   3480
      Width           =   2715
      _ExtentX        =   4789
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;-#,##0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox Total 
      Height          =   1005
      Left            =   6780
      TabIndex        =   10
      Top             =   3120
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   1773
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   42
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc itensorc 
      Height          =   330
      Left            =   -720
      Top             =   4560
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
      RecordSource    =   "select * from itensorc where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   330
      Left            =   -720
      Top             =   4320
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
      RecordSource    =   "select * from dadosorc where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc itenstabelapreco 
      Height          =   330
      Left            =   -720
      Top             =   5160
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   330
      Left            =   -720
      Top             =   5400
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
      RecordSource    =   "select * from tabeladepreco where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc itensgrade 
      Height          =   330
      Left            =   -720
      Top             =   5640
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc Produtos 
      Height          =   330
      Left            =   -720
      Top             =   5880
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
      RecordSource    =   "select * from cadproduto where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox DataExt 
      DragMode        =   1  'Automatic
      Height          =   255
      Left            =   7320
      TabIndex        =   21
      Top             =   0
      Width           =   3540
      _ExtentX        =   6244
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   0
      ForeColor       =   16777215
      AutoTab         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dddd, d ""de"" MMMM ""de"" yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   -240
      Top             =   4800
   End
   Begin VB.TextBox tabelaativa 
      Height          =   360
      Left            =   -240
      TabIndex        =   11
      Text            =   "161"
      Top             =   4800
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc abrir 
      Height          =   330
      Left            =   -720
      Top             =   6120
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
      RecordSource    =   "select * from itenstabelapreco where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc DatPrimaryRS 
      Height          =   330
      Left            =   -720
      Top             =   6360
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
      RecordSource    =   "select * from dadosorc where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc Cancelamento 
      Height          =   330
      Left            =   -720
      Top             =   6600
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
      RecordSource    =   "select * from Cancelamento where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Timer tempo_caixa 
      Interval        =   1000
      Left            =   -240
      Top             =   4800
   End
   Begin DevPowerFlatBttn.FlatBttn Command6 
      Height          =   315
      Left            =   7035
      TabIndex        =   27
      Top             =   1695
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   556
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "Con&s.Nome"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn Command2 
      Height          =   315
      Left            =   8250
      TabIndex        =   28
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "Excluir &Item(s)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn cmdAbrirGaveta 
      Height          =   315
      Left            =   10815
      TabIndex        =   29
      Top             =   1695
      Width           =   885
      _ExtentX        =   1561
      _ExtentY        =   556
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "&Ab.Gav."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin DevPowerFlatBttn.FlatBttn Command5 
      Height          =   315
      Left            =   11685
      TabIndex        =   30
      Top             =   1695
      Width           =   250
      _ExtentX        =   450
      _ExtentY        =   556
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "+"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HighlightColor  =   16777215
      MousePointer    =   1
      TextColor       =   16777215
      Object.ToolTipText     =   ""
   End
   Begin MSDataListLib.DataCombo nome_produto 
      Bindings        =   "CheckOut.frx":3E487
      Height          =   360
      Left            =   1740
      TabIndex        =   31
      Top             =   2280
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   635
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   1560
      TabIndex        =   13
      Top             =   1665
      Width           =   10360
      Begin VB.OptionButton consultar 
         BackColor       =   &H00000000&
         Caption         =   "&Consultar"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   15
         Top             =   60
         Width           =   1455
      End
      Begin VB.OptionButton vender 
         BackColor       =   &H00000000&
         Caption         =   "&Vender"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   105
         TabIndex        =   14
         Top             =   60
         Value           =   -1  'True
         Width           =   1455
      End
      Begin DevPowerFlatBttn.FlatBttn Command3 
         Height          =   315
         Left            =   8160
         TabIndex        =   65
         Top             =   30
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   556
         AutoSize        =   0   'False
         BackColor       =   0
         Caption         =   "C/&Gaveta"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HighlightColor  =   16777215
         MousePointer    =   1
         TextColor       =   16777215
         Object.ToolTipText     =   ""
      End
   End
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   -720
      Top             =   6840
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
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc Cliente 
      Height          =   330
      Left            =   -720
      Top             =   7080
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
      RecordSource    =   "select * from clientes where codigo = null order by nome "
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&p"
      Height          =   360
      Left            =   2400
      TabIndex        =   67
      Top             =   8160
      Width           =   465
   End
   Begin VB.Image Image1 
      Height          =   240
      Left            =   780
      Picture         =   "CheckOut.frx":3E49E
      Top             =   7785
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Label empresa1 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   135
      TabIndex        =   22
      Top             =   210
      Width           =   11805
   End
   Begin VB.Label empresa2 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   540
      Left            =   165
      TabIndex        =   12
      Top             =   240
      Width           =   11790
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sub-Total (R$)"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3840
      TabIndex        =   8
      Top             =   3000
      Width           =   2790
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8970
      TabIndex        =   9
      Top             =   2640
      Width           =   2985
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Qtd."
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2400
      TabIndex        =   6
      Top             =   3000
      Width           =   825
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Preço (R$)"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   3000
      Width           =   2055
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Produto - F12"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   2010
   End
End
Attribute VB_Name = "CheckOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'tef
Public cCapturarPrecoAvulso As Metodos_Aux.CapturaValores
Public cControleConcorrencia As New FUNCOES_EXTRAS.Ctrl_Concorrencia
Public cRetornoCartaoFidelidade As New Collection
Private trans As Integer
Public cCartaoDinnamuS As New CartaoDinnamuS.CartaoFidelidade
Public nFilial As Integer
Public ControleTEF As String
Public bSituacaoTransacaoTef As Integer
Public ReimprimirFormasdePagamento As Integer
Public statusOnlineECF As String
Public StatusRelAdministracao As String
Public ativacao As Integer
Public cMsg1Cupom, cMsg2Cupom, cMsg3Cupom
Public EntrandoEmVendaTEF  As Integer
Public HabilitarTEF As Boolean
'fim tef
Private nCodigoNotaInterrompida As Long
Private bNotaInterrompida As Boolean
Private cTipoOperacao As String
Public bAcionarGavata As Boolean
Private pProduto As New FUNCOES_EXTRAS.Produto
Public bAbrirPortaSweda As Boolean
Public dDao As New DAO_DinnamuS.conexao
Public bVendaFinalizada As Boolean
Public FrameVendaExpandido As Integer
Public CarregaForm  As Integer
Public Meses As Variant
Public Fracionado As Integer
Public vCodigoControleCX
Public cLiberadoExclusao As String
Public vTroca_Usuario As Boolean
Public vCodTime As Integer
Public vPortaImpressao As String
Public StatusRel As String
Public codorc As String
Public vLimiteCompraCliente As Currency
Public bIdentificouSenhaCartao As Boolean

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    If UCase(Chr(KeyCode)) = "V" And Shift = 4 Then
        dcVendedor.SetFocus
    ElseIf KeyCode = vbKeyF1 Then
        If BTVendas.Checked = True And Frame3.Visible = True Then
            BTControle_Click (0)
        ElseIf BTOperac.Checked = True And Frame4.Visible = True Then
            BTControle_Click (7)
        ElseIf BTCaixa.Checked = True And Frame5.Visible = True Then
            BTControle_Click (8)
        ElseIf BTCliente.Checked = True And Frame6.Visible = True Then
            BTControle_Click (14)
        End If
    ElseIf KeyCode = vbKeyF2 Then
        If BTVendas.Checked = True And Frame3.Visible = True Then
            BTControle_Click (2)
        ElseIf BTOperac.Checked = True And Frame4.Visible = True Then
            BTControle_Click (5)
        ElseIf BTCaixa.Checked = True And Frame5.Visible = True Then
            BTControle_Click (9)
        ElseIf BTCliente.Checked = True And Frame6.Visible = True Then
            BTControle_Click (13)
        End If
    ElseIf KeyCode = vbKeyF3 Then
        If BTOperac.Checked = True And Frame4.Visible = True Then
            BTControle_Click (4)
        ElseIf BTCaixa.Checked = True And Frame5.Visible = True Then
            BTControle_Click (10)
        ElseIf BTCliente.Checked = True And Frame6.Visible = True Then
            BTControle_Click (12)
        End If
    ElseIf KeyCode = vbKeyF4 Then
        If BTOperac.Checked = True And Frame4.Visible = True Then
            BTControle_Click (6)
        ElseIf BTCaixa.Checked = True And Frame5.Visible = True Then
            BTControle_Click (11)
        End If
        
    ElseIf KeyCode = vbKeyF5 Then
        
        If BTCaixa.Checked = True Then
           BTControle_Click (15)
        Else
            If BTVendas.Checked = False Then
                BTVendas.Checked = True
                BTVendas_Click
            Else
                BTVendas.Checked = False
                BTVendas_Click
            End If
        End If
        
    ElseIf KeyCode = vbKeyF6 Then
        If BTOperac.Checked = False Then
            BTOperac.Checked = True
            BTOperac_Click
        Else
            BTOperac.Checked = False
            BTOperac_Click
        End If
    ElseIf KeyCode = vbKeyF7 Then
        If BTCaixa.Checked = False Then
            BTCaixa.Checked = True
            btCaixa_Click
        Else
            BTCaixa.Checked = False
            btCaixa_Click
        End If
    ElseIf KeyCode = vbKeyF8 Then
        If BTCliente.Checked = False Then
            BTCliente.Checked = True
            BTCliente_Click
        Else
            BTCliente.Checked = False
            BTCliente_Click
        End If
    ElseIf KeyCode = vbKeyF9 Then
        If Tarja.Visible = True Then
            Exit Sub
        End If
        txCodCliente.SetFocus
        txCodCliente.SelStart = 0
        txCodCliente.SelLength = Len(txCodCliente.Text)
    ElseIf KeyCode = vbKeyF10 Then
                    
          TratarRetornoCartaoFidelidade ConsultarCartaoFidelidade()
          
    ElseIf KeyCode = vbKeyF11 Then
        If Tarja.Visible = True Then
            Exit Sub
        End If
        List1.SetFocus
        List1.Selected(List1.ListCount - 1) = True
    ElseIf KeyCode = vbKeyF12 Then
        CodProd.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        If BTVendas.Checked = True Then
            BTControle_Click 3
        End If
    ElseIf KeyCode = 107 Then
        If Command5.Caption = "+" Then
            Command5_Click
        End If
    ElseIf UCase(Chr(KeyCode)) = "P" And Shift = 4 Then
           '  cmdImprimir_Click
    ElseIf KeyCode = 109 Then
        If Command5.Caption = "-" Then
            Command5_Click
        End If
    End If


Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub AdcionarTextoListBox(texto As String)
On Error GoTo Erro
Dim vAltura As Double
    
    List1.AddItem IIf(Len(Trim(texto)) <= 0, " ", texto)
    
    If List1.Height < 3600 Then
        vAltura = List1.ListCount * 375
    Else
        vAltura = 3735
    End If
    
    If vAltura < 3735 Then
        List1.Height = vAltura + 200
        List1.Top = FrImpressora.Top - List1.Height + 100
    Else
        List1.Top = 4200
        List1.Height = 3735
    End If
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub BloqueiaCampos(Bloqueio As Boolean)
On Error GoTo dkjdjk
If Bloqueio = False Then
    CodProd.Locked = True
Else
    CodProd.Locked = False
End If
Command1.Enabled = Bloqueio
Command2.Enabled = Bloqueio
Command3.Enabled = Bloqueio
Command5.Enabled = Bloqueio
Command6.Enabled = Bloqueio
vender.Enabled = Bloqueio
consultar.Enabled = Bloqueio
BTControle(0).Enabled = Bloqueio
BTControle(2).Enabled = Bloqueio
BTControle(7).Enabled = Bloqueio
BTControle(5).Enabled = Bloqueio
BTControle(9).Enabled = Bloqueio
BTControle(10).Enabled = Bloqueio
BTControle(11).Enabled = Bloqueio
Label7.Enabled = Bloqueio
Label6.Enabled = Bloqueio
Label5.Enabled = Bloqueio
Label4.Enabled = Bloqueio
Label3.Enabled = Bloqueio
List1.Enabled = Bloqueio

Exit Sub
dkjdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub OcultaCampos(valor As Boolean)
    Produto.Visible = valor
    Command5.Visible = valor
    Command3.Visible = valor
    Command6.Visible = valor
    Command2.Visible = valor
    Command1.Visible = valor
    FrImpressora.Visible = valor
    Tarja.Visible = False
    BTCaixa.Visible = valor
    BTOperac.Visible = valor
    BTVendas.Visible = valor
    BTCliente.Visible = valor
    Frame1.Visible = valor
    Total.Visible = valor
    List1.Visible = valor
    Label7.Visible = valor
    Frame7.Visible = valor
    
End Sub

Private Sub ExpandeFundo(valor As Boolean)
    If valor = True Then
        frmImagem.Visible = True
        frmImagem.Top = 0
        frmImagem.Left = 0
        frmImagem.Height = CheckOut.Height
        frmImagem.Width = CheckOut.Width
        'imgLogoLoja.Top = 4430
        Frame3.Visible = False
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = False
        BTVendas.Checked = False
        BTOperac.Checked = False
        BTCaixa.Checked = False
        BTCliente.Checked = False
    Else
        frmImagem.Top = 0
        frmImagem.Height = 1
        frmImagem.Width = 1
        'imgLogoLoja.Top = 105
        'If Len(Trim(imgLogoLoja.Picture)) <= 0 Or imgLogoLoja.Picture = 0 Then
            frmImagem.Visible = False
        'End If
    End If
End Sub

Function IniciaNota()
On Error GoTo dkjdjk
    Command5.Enabled = True
    For i = List1.ListCount To 3 Step -1
        List1.RemoveItem (i - 1)
    Next
    List1.Height = 450
    List1.Top = FrImpressora.Height - 1550
    CodProd = ""
    Produto = ""
    Subtotal = ""
    Preco = ""
    qtd = ""
    Total = ""
    List1.Clear
    CabecalhoNota
    lbTotalitens.Caption = "Total de Itens:"
Exit Function
dkjdjk:
MsgBox Err.Description
Resume Next
End Function

Function RegistraItemPapel(ByVal descricao As String, ByVal vQtd As String, ByVal Preco As Currency, ByVal cCodBarra As String) As Integer
On Error GoTo gsdahsgd
    KeyAscii = 0
    Dim cLinha, strCodigoBarra, strDetalhes, strQtd, strValor As String
        
    AdcionarTextoListBox (Left(descricao, 50))
    cLinha = ""
    strCodigoBarra = IIf(IsNull(cCodBarra) Or Len(Trim(cCodBarra)) <= 0 Or Trim(cCodBarra) = "0", " ", Trim(cCodBarra))
    strQtd = vQtd '`IIf(IsNull(qtd) Or Val(Replace(vQtd, ",", ".")) = 0, " ", qtd)
    strValor = IIf(IsNull(Preco) Or Val(Preco) = 0, "", "  R$ " & Format(Preco, "###,##0.00"))
    cLinha = strDetalhes & IIf(Len(Trim(strCodigoBarra)) <= 0, Space(30), Padr(Trim(strCodigoBarra), 30, " "))
    cLinha = cLinha & IIf(Len(Trim(strQtd)) <= 0, Space(6), Padr(Trim(strQtd), 6, " "))
    cLinha = cLinha & IIf(Len(Trim(strValor)) <= 0, Space(12), Padr(Trim(strValor), 12, " "))
    strValorTotal = Round(CStr(CCur(IIf(Len(Trim(strQtd)) <= 0, 0, strQtd)) * CCur(IIf(Len(Trim(Preco)) <= 0, 0, Preco))), 2)
    strValorTotal = Padl(IIf(IsNull(strValorTotal) Or Val(Replace(strValorTotal, ",", ".")) = 0, "", "R$ " & Format(strValorTotal, "###,##0.00")), 13)
    cLinha = cLinha & IIf(Len(Trim(strValorTotal)) <= 0, "", Trim(strValorTotal))
    AdcionarTextoListBox (cLinha)
    List1.Selected(List1.ListCount - 1) = True
     
Exit Function
gsdahsgd:
MsgBox Err.Description
Resume Next
End Function

Private Sub BTCad_Click()
Frame5.Visible = True
Frame3.Visible = False
Frame4.Visible = False
BTVendas.Checked = False
BTOperac.Checked = False
If BTCad.Checked = False Or KeyAscii = 27 Then
    Frame3.Visible = False
    Frame4.Visible = False
    Frame5.Visible = False
    BTVendas.Checked = False
    BTOperac.Checked = False
End If
End Sub
Private Sub ApagarVenda()
On Error GoTo skdjaksdjk

    Frame3.Visible = False
    Frame4.Visible = False
    
    BTVendas.Checked = False
    BTOperac.Checked = False
    
    If List1.ListCount > 2 Then
       If MsgBox("Confirma o cancelamento da venda << " & NumeroVenda & " >> ?", vbInformation + vbYesNo, "Cancelamento") = vbYes Then
          LiberarComSenha.vLiberaExclusaoItem = "S"
          LiberarComSenha.lbMensagem = "Informe a sigla e senha de um usuário para Excluir a Venda."
          LiberarComSenha.lbMensagem.Visible = True
          cLiberadoExclusao = ""
          LiberarComSenha.Show 1
          
          If cLiberadoExclusao <> "" Then
             If Not CancelaNotaAberta() Then
                MsgBox "Nao foi possível cancelar a nota", vbExclamation
                Exit Sub
             End If
             CabecalhoNota
             NovaVenda
          Else
             MsgBox "Você não possui PERMISSÃO para efetuar esta operação", vbExclamation, "DinnamuS"
          End If
        End If
    End If
    CodProd.SetFocus

Exit Sub
skdjaksdjk:
MsgBox Err.Description
Resume Next
End Sub
Public Function VerificarPermissaoCancelamento() As Boolean
On Error GoTo skjdsk

LiberarComSenha.vLiberaExclusaoItem = "S"
LiberarComSenha.lbMensagem = "Informe a sigla e senha de um usuário para Excluir a Venda."
LiberarComSenha.lbMensagem.Visible = True
cLiberadoExclusao = ""
LiberarComSenha.Show 1
If cLiberadoExclusao = "S" Then
   VerificarPermissaoCancelamento = True
End If

Exit Function
skjdsk:
MsgBox Err.Description

End Function
Public Function CancelarNotaCheckOut() As Boolean
On Error GoTo dkjsk

CancelaNotaAberta
CabecalhoNota
NovaVenda

CancelarNotaCheckOut = True

Exit Function
dkjsk:
MsgBox Err.Description

End Function
Private Sub NovaVenda()
On Error GoTo sdkjskjdk
     
    If List1.ListCount > 2 Then
       MsgBox "Existe uma nota Aberta. Utilize o botão APAGAR", vbInformation, "DinnamuS"
       CodProd.SetFocus
       Exit Sub
    End If
    
    Tarja.Visible = False
    Frame3.Visible = False
    Frame4.Visible = False
    Frame5.Visible = False
    Frame6.Visible = False
    BTVendas.Checked = False
    BTOperac.Checked = False
    BTCaixa.Checked = False
    BTCliente.Checked = False
    bIdentificouSenhaCartao = False
    nRet = IniciaNota()
    
    With dadosorc.Recordset
        .AddNew
        !Codigo = GerarNovoCodigoTabela(dadosorc.ConnectionString, "dadosorc")
        !Feito = "N"
        !Data = Date
        !Hora = Str(Time)
        !codmov = "2"
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !nomemov = "Saída por Venda"
        !tipomov = "S"
        nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
        If nClientePadrao > 0 Then
            cNomeCliente = RetornaNomeCliente(nClientePadrao)
        End If
        txCodCliente.Text = IIf(nClientePadrao = 0, 0, nClientePadrao)
        !CodCliente = Trim(txCodCliente.Text)
        dcCliente.Text = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
        !Cliente = Trim(dcCliente.Text)
        Alerta.Visible = False
        .Update
        nCodigoVenda = !Codigo
        NumeroVenda = nCodigoVenda
        nRet = IniciaNota()
    End With

    dadosorc.RecordSource = "select * from dadosorc where codigo=" & nCodigoVenda
    dadosorc.Refresh
    
    itensorc.RecordSource = "select * from itensorc where codigo=" & nCodigoVenda
    itensorc.Refresh

    'erro aqui
    
    'CheckOut.CodProd.SetFocus
    CheckOut.Preco = ""
    CheckOut.qtd = ""
    CheckOut.Total = ""
    CheckOut.Subtotal = ""
    CheckOut.Produto = ""

Exit Sub
sdkjskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ImprimeOrcamentoModoTexto(Numero_da_Venda As Double)
On Error GoTo eorjkrj
    
    DoEvents
    If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
            frmImpressao.optImpressora(0).Value = True
            frmImpressao.Parametros_da_Venda Numero_da_Venda, "Orçamento"
            naofaz = "S"
            BloqueiaCampos (False)
            frmImpressao.Imprimindo_Vendas
            BloqueiaCampos (True)
            naofaz = ""
        ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
            naofaz = "S"
            frmImpressao.optImpressora(0).Value = True
            frmImpressao.Parametros_da_Venda Numero_da_Venda, "Orçamento"
            BloqueiaCampos (False)
            frmImpressao.Show 1
            BloqueiaCampos (True)
            naofaz = ""
        End If
    End If
    
Exit Sub
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Sub

Function RetornaNomeCliente(nCodigo) As String
On Error GoTo kfdjdkfjk

    cSalvaCliente = Cliente.RecordSource
    Cliente.RecordSource = "select nome from clientes where codigo=" & nCodigo & " and loja=" & Form1.lojaAtual.Recordset!Codigo
    Cliente.Refresh
    CNOME = ""
    If Cliente.Recordset.RecordCount > 0 Then
       CNOME = Cliente.Recordset!nome
    End If
    RetornaNomeCliente = CNOME
    
    Cliente.RecordSource = cSalvaCliente
    Cliente.Refresh

Exit Function
kfdjdkfjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub VerOcorrenciasCliente(vCodCliente As String)
On Error GoTo Erro
        
    Dim nRet
    Dim vClientePadrao As Integer
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Then
        adoConsulta.RecordSource = "select * from OcorrenciasDosClientes where idcliente=" & vCodCliente & " and Exibir=1"
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount > 0 Then
           Dim vHistoricoCliente As String
           With adoConsulta.Recordset
                While Not .EOF
                    vHistoricoCliente = vHistoricoCliente & !Detalhes & vbCrLf
                    .MoveNext
                Wend
           End With
                naofaz = "S"
                nRet = mensagem_Dinnamus(vHistoricoCliente, 5, "INFORMAÇÕES SOBRE O CLIENTE:", "")
        End If
        adoConsulta.RecordSource = "select * from areceber where codcliente=" & vCodCliente & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        adoConsulta.Refresh
    End If

Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - Vendas"
Resume Next
End Sub

Private Sub VerDuplicatas(vCodCliente As String)
On Error GoTo Erro
    
    Dim vClientePadrao As Integer
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao) Or Val(IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)) = 0, 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Then
        adoConsulta.RecordSource = "select * from areceber where codcliente=" & vCodCliente & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount > 0 Then
           Alerta.Visible = True
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - Vendas"
Resume Next
End Sub


Private Sub admTEF_Click()
AcionaGP_ModoADm
End Sub

Private Sub admTEF_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode <> 13 Then
       Atalhos KeyCode, Shift
    End If
End Sub

Private Sub BTCaixa_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub BTCliente_Click()
On Error GoTo gsdahsgd
    Tarja.Visible = True
    Frame3.Visible = False
    Frame4.Visible = False
    Frame5.Visible = False
    Frame6.Visible = True
    BTVendas.Checked = False
    BTOperac.Checked = False
    BTCaixa.Checked = False
    If BTCliente.Checked = False Then
        Tarja.Visible = False
        Frame3.Visible = False
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = False
        BTVendas.Checked = False
        BTOperac.Checked = False
        BTCaixa.Checked = False
    End If
    CodProd.SetFocus
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub

Public Sub BTControle_Click(Index As Integer)
On Error GoTo dskhfdjh

Tarja.Visible = False
Frame3.Visible = False
Frame4.Visible = False
Frame5.Visible = False
Frame6.Visible = False
BTVendas.Checked = False
BTOperac.Checked = False
BTCaixa.Checked = False
BTCliente.Checked = False

If List1.ListCount > 2 And Index <> 0 And Index <> 2 Then
    MsgBox "Existe uma nota Aberta. Termine esta operação de venda para poder entrar natela de Controle de Caixa.", vbInformation, "Automação - DinnamuS"
    Exit Sub
End If

If Index = 0 Then
    NovaVenda
ElseIf Index = 2 Then
    ApagarVenda
ElseIf Index = 3 Then
    If MsgBox("Você deseja sair do módulo de Check-Out ?", vbInformation + vbYesNo, "DinnamuS - Vendas") = vbYes Then
        If List1.ListCount > 2 Then
           If MsgBox("Existem uma nota em aberto. Caso voce feche o CHECKOUT , ela sera cancelada. " & vbCrLf & "Deseja Confirma esta operação ?", vbYesNo + vbExclamation, "DinnamuS") = vbYes Then
              ApagarVenda
              If List1.ListCount <= 2 Then
                Unload caixalivre
                Unload Me
              End If
           Else
              Exit Sub
           End If
        Else
            Unload Me
        End If
    End If
ElseIf Index = 4 Then
    If List1.ListCount > 2 Then
        MsgBox "Existe uma nota Aberta. Termine esta operação de venda para se poder Trocar de Usuário.", vbInformation, "Automação - DinnamuS"
    Else
        vTroca_Usuario = False
        LiberarComSenha.vTrocaUsuario = "S"
        Me.Enabled = False
        LiberarComSenha.Label3 = "Troca de Usuário"
        LiberarComSenha.lbMensagem = "Informe a sigla e senha de um usuário para efetuar a Troca Rápida."
        LiberarComSenha.lbMensagem.Visible = True
        LiberarComSenha.Show 1
        Me.Enabled = True
        If vTroca_Usuario = True Then
            BloqueiaCampos (True)
            
            MensagemTEF.TITULO = "Automação DinnamuS"
            MensagemTEF.mensagem = "Efetuando a troca de Usuário. " + vbCr + vbLf + "Aguarde alguns segundos."
            MensagemTEF.duracao = 4
            MensagemTEF.VIP = "S"
            Me.Enabled = False
            MensagemTEF.Show 1
            Me.Enabled = True
            CarregaForm = 0
            Form_Activate
        End If
    End If
    CodProd.SetFocus
    
ElseIf Index = 5 Then
    
    Me.Enabled = False
    caixa.Show 1
    Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 6 Then
   
    nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota")
    If Val(nRet) <= 0 Then
        ConsultaOrc.opcao.Text = "CK"
        ConsultaOrc.Show 1
        If Len(Trim(codorc)) > 0 Then
            nRet = Val(codorc)
        End If
    End If
    If Val(nRet) > 0 Then
        If MsgBox("Deseja reimprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão DA NOTA") = vbYes Then
           ImprimeOrcamentoModoTexto (CDbl(nRet))
        End If
    End If
    CodProd.SetFocus
    
ElseIf Index = 7 Then

    
    Me.Enabled = False
    estorno_Click
    Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 8 Then
    
    CarregaForm = 0
    Me.Enabled = False
    abrircaixa.Show 1
    If Len(Trim(CODCAIXA)) > 0 And CODCAIXA <> 0 Then
        BloqueiaCampos (False)
        LiberarComSenha.Carrega_Informacoes_ECF (CodOperadorCaixa)
    End If
    Me.Enabled = True
    CodProd.SetFocus
    
ElseIf Index = 9 Then
    
    Checkout_LeituraX
    Me.Caption = "CheckOut"
    CodProd.SetFocus

ElseIf Index = 10 Then
    
    Checkout_reducaoZ Not bAbrirPortaSweda
    Me.Caption = "CheckOut"
    CodProd.SetFocus

ElseIf Index = 11 Then
    
    Me.Enabled = False
    ConsultaCaixa.Show 1
    Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 12 Then

    If Trim(txCodCliente.Text) <> "0" And Len(Trim(txCodCliente.Text)) > 0 And Trim(dcCliente.Text) <> "** Consumidor **" And Len(Trim(dcCliente.Text)) > 0 Then
        adoConsulta.RecordSource = "select * from areceber where codcliente=" & txCodCliente.Text & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount > 0 Then
            Cliente.RecordSource = "select * from clientes where codigo=" & txCodCliente & " and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            Cliente.Refresh
            ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(Cliente.Recordset!limite), 0, Cliente.Recordset!limite)
            ConsultaDuplicatas.txtfields(2).Text = txCodCliente.Text
            ConsultaDuplicatas.nome = dcCliente.Text
            Me.Enabled = False
            ConsultaDuplicatas.Show 1
            Me.Enabled = True
        Else
            MsgBox "O Cliente não possui conta em aberto.", vbInformation, "Automação DinnamuS"
        End If
    Else
        MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
    End If
    CodProd.SetFocus


ElseIf Index = 13 Then
    
    Me.Enabled = False
    PagarDoc.nFilial = nFilial
    PagarDoc.cControleCaixa = vCodigoControleCX
    PagarDoc.nCodigoOpCaixa = CodOperadorCaixa
    PagarDoc.nCodigoObjetoCaixa = cCodCaixa
    PagarDoc.Show 1
    Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 14 Then
    
    If Len(Trim(dcCliente.Text)) > 0 And Trim(dcCliente.Text) <> "** Consumidor **" Then
        If Len(Trim(txCodCliente.Text)) > 0 And Trim(txCodCliente.Text) <> 0 Then
            frmDetalhesClientes.vNomeCliente = dcCliente.Text
            frmDetalhesClientes.vCodCliente = txCodCliente.Text
            Me.Enabled = False
            frmDetalhesClientes.Show 1
            Me.Enabled = True
        Else
            MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
        End If
    Else
        MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
    End If
    
    CodProd.SetFocus
ElseIf Index = 15 Then
       
         If VerificaAcesso("CancelarCupom", , , "Cancelar Cupom Fiscal") = 1 Then
            If MsgBox("Confirma o cancelemento do cupom fiscal ?", vbQuestion + vbYesNo) = vbYes Then
               CancelarCupomFiscal
            End If
         Else
             MsgBox "Usuário não possue permissão a esta operação", vbExclamation
         End If
         CodProd.SetFocus
End If

Exit Sub
dskhfdjh:
MsgBox Err.Description
Resume Next
End Sub
Private Function CancelaNotaAberta() As Boolean
On Error GoTo jdkfjdk

    If Not CheckOut_RegistrarNotaEmEdicao(0, "0") Then Exit Function
    
    If Not Image2.Visible Then
        If Command5.Caption = "+" Then
            CancelarCupomFiscal
        Else
            CancelarOcamento
        End If
    End If
    
CancelaNotaAberta = True

Exit Function
jdkfjdk:
MsgBox Err.Description
Resume Next
End Function

Function CancelarCupomFiscal()
On Error GoTo skjdskjdk

    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        
        Dim vComandoExecutado As Boolean
        vComandoExecutado = False
        While vComandoExecutado = False
            RetornoBematech = CancelamentoCupomBematechNoMeio
            If RetornoBematech < 1 Then
                vComandoExecutado = True
                Exit Function
            Else
                vComandoExecutado = True
            End If
        Wend
                  
    ElseIf vECF = "Daruma" Then
           
           If Not VerSeAImpressoraEstaLigada() Then
              MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
              CancelarCupomFiscal = False
              Exit Function
           Else
                If Daruma_FI_CancelaCupom <> 1 Then
                   MsgBox "Não foi possivel cancelar o item", vbExclamation
                   Exit Function
                End If
           End If
           
    ElseIf vECF = "SWEDA MFD STxxxx" Then
           If Not VerSeAImpressoraSweedaEstaLigada() Then
              MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
              CancelarCupomFiscal = False
              Exit Function
           Else
                If ECF_CancelaCupom <> 1 Then
                   MsgBox "Não foi possivel cancelar o item", vbExclamation
                   Exit Function
                End If
           End If
    ElseIf vECF = "Corisco" Then
    
    End If

    CancelarCupomFiscal = 1

Exit Function
skjdskjdk:
MsgBox Err.Description
Resume Next
End Function
Private Sub CancelarOcamento()
On Error GoTo ksjdksj

    Open vPortaImpressao For Output As #1
   
    Print #1, " "
    Print #1, "************************************************"
    Print #1, " ORÇAMENTO CANCELADO POR:" & Operador
    Print #1, "************************************************"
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


    Printer.EndDoc

Exit Sub
ksjdksj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub btCaixa_Click()
On Error GoTo gsdahsgd
    Tarja.Visible = True
    Frame3.Visible = False
    Frame4.Visible = False
    Frame5.Visible = True
    Frame6.Visible = False
    BTVendas.Checked = False
    BTOperac.Checked = False
    BTCliente.Checked = False
    If BTCaixa.Checked = False Then
        Tarja.Visible = False
        Frame3.Visible = False
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = False
        BTVendas.Checked = False
        BTOperac.Checked = False
        BTCliente.Checked = False
    End If
    CodProd.SetFocus
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BTControle_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode <> 13 Then
       Atalhos KeyCode, Shift
    End If
End Sub

Private Sub BTOperac_Click()
On Error GoTo gsdahsgd
    Tarja.Visible = True
    Frame4.Visible = True
    Frame3.Visible = False
    Frame5.Visible = False
    Frame6.Visible = False
    BTVendas.Checked = False
    BTCaixa.Checked = False
    BTCliente.Checked = False
    If BTOperac.Checked = False Then
        Tarja.Visible = False
        Frame3.Visible = False
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = False
        BTVendas.Checked = False
        BTCaixa.Checked = False
        BTCliente.Checked = False
    End If
    CodProd.SetFocus
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BTOperac_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub BTVendas_Click()
On Error GoTo gsdahsgd
    Tarja.Visible = True
    Frame3.Visible = True
    Frame4.Visible = False
    Frame5.Visible = False
    Frame6.Visible = False
    BTOperac.Checked = False
    BTCaixa.Checked = False
    BTCliente.Checked = False
    If BTVendas.Checked = False Then
        Tarja.Visible = False
        Frame3.Visible = False
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = False
        BTOperac.Checked = False
        BTCaixa.Checked = False
        BTCliente.Checked = False
    End If
    CodProd.SetFocus
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BTVendas_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub


Private Sub cmdAbrirGaveta_Click()
On Error GoTo skadjaskd

nRet = VerificaAcesso("AbrirGaveta")
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
Else
    FormaPagtoCheckout.AcionaGavetaDinheiro
End If

CodProd.SetFocus
    
Exit Sub
skadjaskd:
MsgBox Err.Description
End Sub

Private Sub cmdImprimir_Click()
If List1.ListCount <= 3 Then
    If cmdImprimir.Caption = "&p" Then
       Image2.Visible = Not Image2.Visible
    End If
End If
CodProd.SetFocus
 
End Sub

Private Sub cmdTbPreco_GotFocus()
dcTbPreco.SetFocus
End Sub

Private Sub cmdVendedor_Click()
dcVendedor.SetFocus
End Sub

Private Sub CodProd_GotFocus()
CodProd.SelStart = 0
tempo_caixa.Enabled = True
CodProd.SelLength = Len(CodProd)
End Sub
Function CheckOut_PossueEstoque(nIG_ChaveUnica As Long, nQt As Currency, nCodigoVenda As Long) As Boolean
On Error GoTo mdskdjsj
Dim bRetorno As Boolean
Dim nEstoque As Currency
Dim nQtNota As Currency
Dim rstTmp As New ADODB.Recordset

nQtNota = dDao.GerarResultSet("select isnull(sum(quantidade),0) JaVendidos from itensorc where CODPROD=" & nIG_ChaveUnica & " AND codigo=" & nCodigoVenda).Fields("JaVendidos").Value

If IIf(IsNull(Form1.lojaAtual.Recordset!bloqueiaprodutozerado), False, Form1.lojaAtual.Recordset!bloqueiaprodutozerado) Then
    Set rstTmp = dDao.GerarResultSet("select isnull(estoqueinicial,0) estoqueinicial from itensgradeproduto where chaveunica=" & nIG_ChaveUnica)
    If rstTmp.RecordCount > 0 Then
       If rstTmp.Fields("EstoqueInicial").Value >= nQt + nQtNota Then
           bRetorno = True
       End If
    End If
Else
    bRetorno = True
End If

CheckOut_PossueEstoque = bRetorno

Exit Function
mdskdjsj:
MsgBox Err.Description
End Function
Private Sub CodProd_KeyPress(KeyAscii As Integer)
    CodProd_Pesquisar KeyAscii, 0
End Sub
Private Sub CodProd_Pesquisar(KeyAscii As Integer, nIdUnico As Long)
On Error GoTo gsdahsgd

Dim cSituacaoTributaria As String
If CodProd.Locked Then Exit Sub

If Tarja.Visible = True Then
    KeyAscii = 0
End If

If Chr(KeyAscii) = "," Or Chr(KeyAscii) = "." Then
   Exit Sub
End If

If UCase(Chr(KeyAscii)) = "V" Then
    KeyAscii = 0
    Exit Sub
End If

If KeyAscii = 39 Or KeyAscii = 34 Then
    KeyAscii = 0
    Exit Sub
End If
If Chr(KeyAscii) = "*" Then
   Dim cQt  As String
   cQt = Replace(Replace(CodProd, "*", ""), ",", ".")
   If IsNumeric(cQt) Then
      If CDbl(cQt) > "99999" Then
         MsgBox "A quantidade não pode ser superior a 99999", vbExclamation
      Else
        qtd = cQt
      End If
      CodProd = ""
      CodProd.SetFocus
   End If
End If


If (Not UCase(Chr(KeyAscii)) Like "[0-9]" Or KeyAscii = 32) And KeyAscii <> 13 Then
    
    If UCase(Chr(KeyAscii)) = "X" Then
       Command1_Click
    End If
    If KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
    Exit Sub
    
End If
If KeyAscii = 13 Then
   If InStr(CodProd, ",") > 0 Or InStr(CodProd, ".") > 0 Then
      MsgBox "Código inválido", vbInformation
      CodProd = ""
      CodProd.SetFocus
      Exit Sub
   End If
   Dim nQtPesoBalanca As Currency
   Dim nValorBalanca As Currency
   If Left(CodProd, 1) = "2" And Len(Trim(CodProd)) = 13 Then 'Parece ser Codigo de barra da Balanca
      cCodigoPLU = TratarCodigoEANBalanca(CodProd)
      Produtos.RecordSource = "select cadproduto.chaveunica, cadproduto.Codigo, cadproduto.ref, isnull(cadproduto.produtousaqtetiquetabalanca,0) produtousaqt, itensgradeproduto.codbarraint from itensgradeproduto inner join cadproduto on cadproduto.chaveunica=itensgradeproduto.codigo where cadproduto.loja=" & RetornaCodigoLojaMatriz & " and (CASE WHEN LEN(LTRIM(RTRIM(ISNULL(cadproduto.ref,''))))='0' THEN cast(cadproduto.codigo as varchar) else cadproduto.ref end)  ='" & cCodigoPLU & "'"
      Produtos.Refresh
      With Produtos.Recordset
           If .RecordCount > 0 Then 'e codigo da balanca
              Dim clDadosProdutoBalanca As New Collection
              Set clDadosProdutoBalanca = Tratar_QT_ou_Valor_EANBalanca(CodProd, !produtousaqt)
              
              If clDadosProdutoBalanca(1) = "Peso" Or clDadosProdutoBalanca(1) = "Quantidade" Then
                 nQtPesoBalanca = CCur(clDadosProdutoBalanca(2))
                 nValorBalanca = 0
              ElseIf clDadosProdutoBalanca(1) = "Valor" Then
                 nQtPesoBalanca = 0
                 nValorBalanca = clDadosProdutoBalanca(2)
                 
              Else
                 
              End If
              
                            
              cSalvaCodBarra = CodProd
              ncodproduto = Produtos.Recordset!ChaveUnica
              CodProd = Produtos.Recordset!Codigo
              GoTo ConsultaPelaBalanca:
           End If
      End With
   End If
    
   If Len(Trim(CodProd)) = 0 And CCur(IIf(Len(Trim(Total)) = 0, 0, Total)) > 0 And Not bVendaFinalizada Then
        
       BloqueiaCampos False
       DoEvents
       nRet = FormaDePagamento()
       BloqueiaCampos True
       Exit Sub
   End If
   
   If Trim(CodProd) Like "*#*" Then
    If Not bNotaInterrompida Then
        Set pProduto = FuncoesExtras_LocalizarProdutoRapida(RetornaCodigoLojaMatriz, CInt(tabelaativa), CodProd, nFilial)
        If pProduto.CP_Codigo = 0 Then
           Dim cMsgFuncoes As String
           cMsgFuncoes = FuncoesExtra_Mensagem
           MsgBox IIf(Len(Trim(cMsgFuncoes)) > 0, FuncoesExtra_Mensagem, "Produto não localizado"), vbExclamation
           CodProd = ""
           Exit Sub
        End If
        ncodproduto = pProduto.CP_Chaveunica
        Produtos.RecordSource = "select * from cadproduto where chaveunica=" & pProduto.CP_Chaveunica
        Produtos.Refresh
        itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica, itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.CODIGO ='" & pProduto.CP_Chaveunica & "' AND loja=" & RetornaCodigoLojaMatriz    'Trim(tabelaativa)
        itenstabelapreco.Refresh

    Else
        Produtos.RecordSource = "select * from cadproduto where chaveunica in ( select codigo from itensgradeproduto where chaveunica=" & CodProd & ")"
        Produtos.Refresh
        itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica, itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.CODIGO =" & Produtos.Recordset.Fields("chaveunica").Value & " AND loja=" & RetornaCodigoLojaMatriz     'Trim(tabelaativa)
        itenstabelapreco.Refresh
        ncodproduto = Produtos.Recordset.Fields("chaveunica").Value
    End If
    
    
                  
    
    'itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica , itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE CODBARRAINT ='" & Val(CodProd) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
    'itenstabelapreco.Refresh
    
    'If itenstabelapreco.Recordset.RecordCount > 0 Then
    '   ncodproduto = itenstabelapreco.Recordset!Codigo
    'Else
    '   If itenstabelapreco.Recordset.RecordCount = 0 Then
    '      itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica, itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE REFERENCIA ='" & CStr(CodProd) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
    '      itenstabelapreco.Refresh
    '      If itenstabelapreco.Recordset.RecordCount > 0 Then
    '         ncodproduto = itenstabelapreco.Recordset!Codigo
    '      Else
    '         If itenstabelapreco.Recordset.RecordCount = 0 Then
    '
    '            itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica,itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE CODBARRAFORN ='" & Val(CodProd) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo 'Trim(tabelaativa)
    '            itenstabelapreco.Refresh
    '            If itenstabelapreco.Recordset.RecordCount > 0 Then
    '               ncodproduto = itenstabelapreco.Recordset!Codigo
    '            Else
    '               If itenstabelapreco.Recordset.RecordCount = 0 Then
                       'If Len(Trim(CodProd)) < 10 Then
ConsultaPelaBalanca:
                       '   Produtos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(Trim(CodProd))
                       '   Produtos.Refresh
                       '   If Produtos.Recordset.RecordCount = 0 Then
                       '      MsgBox "Produto não localizado!", vbInformation, "Cadastro de Produtos"
                       '      CodProd = ""
                       '      CodProd.SelStart = 0
                       '      CodProd.SelLength = Len(CodProd.Text)
                       '      CodProd.SetFocus
                       '      Exit Sub
                       '   End If
                       '   If Produtos.Recordset!bloqueado = True Then
                       '      MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                       '      Exit Sub
                       '   End If
                       '   itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica, itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.CODIGO ='" & Trim(Produtos.Recordset!ChaveUnica) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo  'Trim(tabelaativa)
                       '   itenstabelapreco.Refresh
                       '   If itenstabelapreco.Recordset.RecordCount <= 0 Then
                       '      Exit Sub
                       '   Else
                       '      ncodproduto = itenstabelapreco.Recordset!Codigo
                       '   End If
                       'Else
                       '   MsgBox "Produto não localizado!", vbInformation, "Cadastro de Produtos"
                       '   CodProd = ""
                       '   Exit Sub
                       'End If
                   ''End If
               ' E nd If
             'End If
      '     End If
     '  End If
    'End If
Else
    KeyAscii = 0
End If
End If
If ncodproduto > 0 Then
Produtos.RecordSource = "select * from cadproduto where chaveunica=" & ncodproduto
Produtos.Refresh
With Produtos.Recordset

     If .RecordCount > 0 Then
        itenstabelapreco.RecordSource = "SELECT itensgradeproduto.chaveunica IGChaveUnica, itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(tabelaativa) & " WHERE itensgradeproduto.CODIGO ='" & Produtos.Recordset!ChaveUnica & "' AND loja=" & RetornaCodigoLojaMatriz   'Trim(tabelaativa)
        itenstabelapreco.Refresh
        Produto = ""
        If Not bNotaInterrompida Then
          Preco = ""
        End If
        Subtotal = ""
        Produto = IIf(IsNull(Produtos.Recordset!nomebalanca) Or Len(Produtos.Recordset!nomebalanca) <= 0, Produtos.Recordset!nome, Produtos.Recordset!nomebalanca)
        
        If IsNull(itenstabelapreco.Recordset!venda) Or itenstabelapreco.Recordset!venda <= 0 And Not bNotaInterrompida Then
            MsgBox "Este produto não possui preço.", vbInformation, "DinnamuS - Chek-Out"
            Produto = ""
            CodProd.SelStart = 0
            CodProd.SelLength = Len(CodProd.Text)
            CodProd.SetFocus
            Exit Sub
        Else
            If Not bNotaInterrompida Then
                Preco = itenstabelapreco.Recordset!venda
            End If
        End If
        If Not bNotaInterrompida Then
            If IIf(IsNull(Produtos.Recordset!precolivre), False, Produtos.Recordset!precolivre) Then
                Dim nPrecoAvulso As Currency
                nPrecoAvulso = CapturarPrecoAvulso()
                If nPrecoAvulso > 0 Then
                    If VerificaAcesso("Prod.PrcLivre", , , "Liberação de Preço Livre R$ " & Format(nPrecoAvulso, "##,##0.00")) = 1 Then
                        Preco = nPrecoAvulso
                    Else
                        MsgBox "Função não autorizada ao operador", vbExclamation
                        Produto = ""
                        Preco = ""
                        Subtotal = ""
                        CodProd.SelStart = 0
                        CodProd.SelLength = Len(CodProd.Text)
                        CodProd.SetFocus
                    Exit Sub
                    End If
                Else
                    MsgBox "Informe uma preço válido", vbInformation
                    Produto = ""
                    CodProd.SelStart = 0
                    CodProd.SelLength = Len(CodProd.Text)
                    CodProd.SetFocus
                    Exit Sub
                End If
            Else
                Preco = IIf(IsNull(itenstabelapreco.Recordset!venda), 0, itenstabelapreco.Recordset!venda)
                Dim nTabelaSubstituta As Integer
                Dim nQtUsarTabelaSubstituta As Integer
                Dim nQtVenda As Long
                nTabelaSubstituta = IIf(IsNull(Produtos.Recordset!tabelasubstituta), 0, Produtos.Recordset!tabelasubstituta)
                If nTabelaSubstituta > 0 Then
                   nQtUsarTabelaSubstituta = IIf(IsNull(Produtos.Recordset!qtparatabelasubstituta), 0, Produtos.Recordset!qtparatabelasubstituta)
                   nQtVenda = IIf(qtd = "", 1, qtd)
                   If CCur(nQtVenda) > nQtUsarTabelaSubstituta Then
                      Preco = PegarPreco(itenstabelapreco.Recordset!IGChaveUnica, nTabelaSubstituta)
                   End If
                End If
            End If
        End If
        
        
        
        If qtd = "" Then
            If Command1.Caption = "&Qtd. Auto" Then
                qtd = "1"
            End If
        End If
        
         If nQtPesoBalanca > 0 Then
            qtd = nQtPesoBalanca
         ElseIf nValorBalanca > 0 Then
                qtd = nValorBalanca / itenstabelapreco.Recordset!venda
         End If
         
        If Len(Trim(qtd)) > 0 And IsNumeric(qtd) = True And Not bNotaInterrompida Then
            If (Not !Francionado = True Or IsNull(!Francionado)) And CInt(qtd) <> qtd Then
                MsgBox "Este produto não pode ser vendido com quantidade fracionada.", vbInformation, "DinnamuS - Chek-Out"
                Produto = ""
                qtd = ""
                CodProd.SelStart = 0
                CodProd.SelLength = Len(CodProd.Text)
                CodProd.SetFocus
                Exit Sub
            End If
        End If
            
        Subtotal = Round(CDbl(Preco) * CDbl(IIf(Len(Trim(qtd)) <= 0, "0", qtd)), 2)
        
        If IIf(IsNull(Form1.lojaAtual.Recordset!bloqueiaprodutozerado), False, Form1.lojaAtual.Recordset!bloqueiaprodutozerado) Then
            If Not CheckOut_PossueEstoque(itenstabelapreco.Recordset.Fields("chaveunica").Value, CCur(qtd), NumeroVenda) Then
                MsgBox "Estoque insuficiente", vbInformation, "DinnamuS - Chek-Out"
                Produto = ""
                CodProd.SelStart = 0
                qtd = ""
                Subtotal = ""
                Preco = ""
                CodProd.SelLength = Len(CodProd.Text)
                CodProd.SetFocus
                Exit Sub
            End If
        End If
        
        If vender.Value = True Then
           If Len(Trim(qtd)) > 0 Then
              a = itenstabelapreco.Recordset!ChaveUnica
              b = IIf(IsNull(Produtos.Recordset!nomebalanca) Or Len(Produtos.Recordset!nomebalanca) <= 0, Produtos.Recordset!nome, Produtos.Recordset!nomebalanca)
              c = IIf(IsNull(itenstabelapreco.Recordset!COR), "", itenstabelapreco.Recordset!COR)
              d = IIf(IsNull(itenstabelapreco.Recordset!Tamanho), "", itenstabelapreco.Recordset!Tamanho)
              E = IIf(IsNull(Produtos.Recordset!UltimoPreco), 0, Produtos.Recordset!UltimoPreco)
              f = IIf(IsNull(Produtos.Recordset![TributaçãoIcms]), 1, Produtos.Recordset![TributaçãoIcms])
              g = IIf(IsNull(Produtos.Recordset!percentualdeicms) Or Produtos.Recordset!percentualdeicms <= 0, "17", Produtos.Recordset!percentualdeicms)
              h = Format(qtd, "0.00" & IIf(IsNull(!Francionado) = False Or !Francionado, "0", ""))
              i = Preco
              j = CodProdss
              k = IIf(IsNull(Produtos.Recordset!Unidade), "", Produtos.Recordset!Unidade)
              l = CodProd   'IIf(IsNull(itenstabelapreco.Recordset!CODBARRAFORN) Or Len(Trim(itenstabelapreco.Recordset!CODBARRAFORN)) <= 0, itenstabelapreco.Recordset!codbarraint, itenstabelapreco.Recordset!CODBARRAFORN)
              cSituacaoTributaria = IIf(IsNull(Produtos.Recordset!TributaçãoIcms), "1", Produtos.Recordset!TributaçãoIcms)
              
              If Not Image2.Visible And Not bNotaInterrompida Then  'impressao desabilitada
                 If Not ImprimiItemNaImpressora(IIf(nQtPesoBalanca > 0, cSalvaCodBarra, l), Produto, qtd, Preco, g, IIf(IsNull(!Francionado), True, !Francionado), cSituacaoTributaria) Then Exit Sub
                 
                 If Command5.Caption = "+" Then
                   cTipoOperacao = "2"
                 Else
                   cTipoOperacao = "1"
                 End If
              Else
                cTipoOperacao = "0"
              End If
              
              Command5.Enabled = False

              If List1.ListCount = 2 Then
                  If Not bNotaInterrompida Then
                     CheckOut_RegistrarNotaEmEdicao NumeroVenda, cTipoOperacao
                  End If
                  AdcionarTextoListBox (" ")
                  AdcionarTextoListBox ("         Codigo              Qtd.  Preço       Total       ")
                  AdcionarTextoListBox ("-----------------------------------------------------------")
              End If
              
              nRet = RegistraItemPapel(Produto, Round(h, 3), Preco, IIf(nQtPesoBalanca > 0, cSalvaCodBarra, l))
              If Not bNotaInterrompida Then
                  nRet = RegistraItemVenda(a, b, c, d, E, f, g, Round(CCur(h), 3), CCur(i), l, k)
              End If
              Total = CDbl(IIf(Len(Trim(Total)) = 0, 0, Total)) + (Round(CDbl(Preco) * CDbl(qtd), 2))
              qtd = ""
           Else
               qtd.Locked = False
               qtd.Text = " "
               qtd.SetFocus
               qtd.SelStart = 0
               qtd.SelLength = Len(qtd)
               Exit Sub
           End If
        End If
        CodProd = ""
        CodProd.SetFocus
        CodProd.SelStart = 0
        CodProd.SelLength = Len(CodProd)
        
     End If

End With
End If
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub
Function TratarCodigoEANBalanca(cCodigo As String) As String
On Error GoTo ksdjskdjk
Dim nTamanhoCodigo As Integer
Dim cCodigoProduto As String
Dim cPosicaoCodigo As String
nTamanhoCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!Balanca_qtdigitoscodigo), 5, Form1.lojaAtual.Recordset!Balanca_qtdigitoscodigo)

cPosicaoCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!Balanca_posicaozeros), 5, Form1.lojaAtual.Recordset!Balanca_posicaozeros)


If cPosicaoCodigo = "Esquerda" Then
    cCodigoProduto = Format(Mid(Left(cCodigo, 7), 2, nTamanhoCodigo), "#")
Else
    cCodigoProduto = Format(Right(Left(cCodigo, 7), nTamanhoCodigo), "#")
End If

TratarCodigoEANBalanca = cCodigoProduto

Exit Function
ksdjskdjk:
MsgBox Err.Description
End Function

Function Tratar_QT_ou_Valor_EANBalanca(cCodigo As String, Optional bProdutoUsaQtNaEtiqueta As Boolean) As Collection
On Error GoTo ksdjskdjk
Dim cImpressoBarra As String
Dim clDadosProduto As New Collection
Dim cPesado As String
cImpressoBarra = IIf(IsNull(Form1.lojaAtual.Recordset!Balanca_Qt_Peso), "Peso", Form1.lojaAtual.Recordset!Balanca_Qt_Peso)

cPesado = Left(Right(cCodigo, 6), 5)
Set clDadosProduto = New Collection
If bProdutoUsaQtNaEtiqueta Then
   clDadosProduto.Add "Quantidade"
   clDadosProduto.Add IIf(Len(Trim(Format(Mid(cPesado, 1, 5), "#"))) = 0, "0", Format(Mid(cPesado, 1, 5), "#"))
Else
    If cImpressoBarra = "Peso" Then
       clDadosProduto.Add "Peso"
       clDadosProduto.Add IIf(Len(Trim(Format(Mid(cPesado, 1, 2), "#"))) = 0, "0", Format(Mid(cPesado, 1, 2), "#")) & "." & Mid(cPesado, 3, 4)
    ElseIf cImpressoBarra = "Valor" Then
       clDadosProduto.Add "Valor"
       clDadosProduto.Add IIf(Len(Trim(Format(Mid(cPesado, 1, 3), "#"))) = 0, "0", Format(Mid(cPesado, 1, 3), "#")) & "." & Mid(cPesado, 4, 2)
    End If
End If

Set Tratar_QT_ou_Valor_EANBalanca = clDadosProduto

Exit Function
ksdjskdjk:
MsgBox Err.Description
End Function


Function ImprimiItemNaImpressora(ByVal cCodigoProd, ByVal CNOME, ByVal nQt, ByVal nPreco, ByVal nAliquota, ByVal bFracionado As Boolean, cSituacaoTributaria As String) As Boolean
On Error GoTo DKFJDKJ
nRet = True
If Command5.Caption = "+" Then
        
        If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
              
            If Not VerSeAImpressoraBematechEstaLigada Then
                MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
                ImprimiItemNaImpressora = False
                Exit Function
            Else
                If itensorc.Recordset.RecordCount = 0 Then
                    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
                       If VerificaCupomBematechAberto Then ' existe um cupom fiscal aberto
                          RetornoBematech = CancelamentoCupomBematechNoMeio
                          If RetornoBematech < 1 Then
                              CupomBematech = False
                              Exit Function
                          End If
                       End If
                    End If
                End If
                If Not ImprimirItemCupomBematech(cCodigoProd, CNOME, nQt, nPreco, nAliquota, bFracionado, cSituacaoTributaria) Then
                    MsgBox "Não foi possivel imprimir o item", vbExclamation
                    Exit Function
                End If
            End If
              
        ElseIf vECF = "Daruma" Then
               
            If Not VerSeAImpressoraEstaLigada() Then
                MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
                ImprimiItemNaImpressora = False
                Exit Function
            Else

                If Not ImprimirItemCupomDaruma(cCodigoProd, CNOME, nQt, nPreco, nAliquota, bFracionado, cSituacaoTributaria) Then
                    MsgBox "Não foi possivel imprimir o item", vbExclamation
                    Exit Function
                End If
            End If
               
        ElseIf vECF = "SWEDA MFD STxxxx" Then
           'If Not VerSeAImpressoraSweedaEstaLigada() Then
           '     MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
           '     ImprimiItemNaImpressora = False
           '     Exit Function
           ' Else

                If Not ImprimirItemCupomSweda(cCodigoProd, CNOME, nQt, nPreco, nAliquota, bFracionado, cSituacaoTributaria) Then
                    MsgBox "Não foi possivel imprimir o item", vbExclamation
                    
                    Exit Function
                End If
            'End If
        ElseIf vECF = "Corisco" Then

        End If
 
Else
   nRet = ImprimeNaoFiscal(cCodigoProd, CNOME, nQt, nPreco, nAliquota, IIf(IsNumeric(txCodCliente), Val(txCodCliente), 0), Form1.lojaAtual.Recordset!Codigo, bFracionado)
End If
ImprimiItemNaImpressora = True
Exit Function
DKFJDKJ:
MsgBox Err.Description
 
End Function

Function ImprimirItemCupomBematech(ByVal cCodigoProd, ByVal CNOME As String, ByVal nQt As String, ByVal nPreco As String, ByVal nAliquota, ByVal bFracionado, cSituacaoTributaria As String) As Boolean
On Error GoTo DKFJDKJ
Dim nRetControleCupomFiscal As Boolean
Dim vCasasDecimais As Integer
    
    If List1.ListCount = 2 Then
        
        If VerificaCupomBematechAberto Then ' existe um cupom fiscal aberto
           RetornoBematech = CancelamentoCupomBematechNoMeio
           If RetornoBematech < 1 Then
               ImprimirItemCupomBematech = False
               Exit Function
           End If
        End If
          
        nRetControleCupomFiscal = False
        
        While nRetControleCupomFiscal = False
            RetornoBematech = Bematech_FI_ProgramaTruncamento()
            RetornoBematech = Bematech_FI_AbreCupom("")
            vRetorno = VerificaRetornoImpressora("", "", "Abertura de Cupom", False)
            If vRetorno < 1 Then
                If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                    RetornoBematech = CancelamentoCupomBematechNoMeio
                    If RetornoBematech < 1 Then
                        nRetControleCupomFiscal = True
                        ImprimirItemCupomBematech = False
                        Exit Function
                    End If
                End If
            Else
               nRetControleCupomFiscal = True
            End If
        Wend
    End If

    nRetControleCupomFiscal = False
    
    TipoQuantidade = IIf(bFracionado, "F", "I")
    If TipoQuantidade = "I" Then
        txtqtde = Int(nQt)
    Else
        txtqtde = tiraVirgula(Format(nQt, "###.000"))
    End If
    
    If CCur(nAliquota) > 0 Then
        txtAliquota = tiraVirgula(IIf(Len(CStr(nAliquota)) = 1, "0" & Trim(CStr(nAliquota)), Trim(nAliquota))) & "00"
    Else
        txtAliquota = "1700"
    End If
    
    If LTrim(RTrim(cSituacaoTributaria)) = "1" Then
        If nAliquota > 0 Then
           'nAliquota = Replace(Replace(CStr(Format(nAliquota, "0.00")), ".", ""), ",", "")
           nAliquota = tiraVirgula(IIf(Len(CStr(nAliquota)) = 1, "0" & Trim(CStr(nAliquota)), Trim(nAliquota))) & "00"
        Else
           nAliquota = "1700"
        End If
    Else
        If Trim(cSituacaoTributaria) = "2" Then
           nAliquota = "II"
        ElseIf Trim(cSituacaoTributaria) = "3" Then
                nAliquota = "NN"
        ElseIf Trim(cSituacaoTributaria) = "4" Then
                   nAliquota = "FF"
        End If
    End If
    
    
    txtvalorunitario = tiraVirgula(CStr(Format(nPreco, "###,###.00")))
    
    nRetControleCupomFiscal = False
    
    While nRetControleCupomFiscal = False
         RetornoBematech = Bematech_FI_VendeItem(cCodigoProd, Left(CNOME, 20), nAliquota, TipoQuantidade, txtqtde, 2, txtvalorunitario, "$", "0")
         vRetorno = VerificaRetornoImpressora("", "", "Item do Cupom", True)
         If vRetorno < 1 Or vRetorno = 99 Then
             If MsgBox("Não foi possivel incluir o item do CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                 nRetControleCupomFiscal = True
                 ImprimirItemCupomBematech = False
                 RetornoBematech = CancelamentoCupomBematechNoMeio
                 Exit Function
             End If
         Else
             nRetControleCupomFiscal = True
         End If
    Wend

ImprimirItemCupomBematech = True

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function


Function ImprimirItemCupomDaruma(ByVal cCodigoProd, ByVal CNOME As String, ByVal nQt As String, ByVal nPreco As String, ByVal nAliquota, ByVal bFracionado, cSituacaoTributaria As String) As Boolean
On Error GoTo DKFJDKJ
If List1.ListCount = 2 Then
   If VerSeAImpressoraEstaLigada Then
      Daruma_FI_AbrePortaSerial
      StatusRel = "  "
      nRet = Daruma_FI_StatusCupomFiscal(StatusRel)
      nRetornoVerificacao = Val(Left(StatusRel, 1))
      If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
          nRetCancelamento = Daruma_CancelamentoCupomNoMeio
      End If
      iRetorno = Daruma_FI_ProgramaTruncamento()
      iRetorno = Daruma_FI_AbreCupom("")
   Else
      ImprimirItemCupomDaruma = False
      Exit Function
   End If
End If

If VerSeAImpressoraEstaLigada Then
   nPreco = Format(nPreco, "0.00")
   nQt = IIf(bFracionado, FormatarNumero(nQt), nQt)
   cFracionado = IIf(bFracionado, "F", "I")
   nPreco = FormatarNumero(nPreco)
   If Trim(cSituacaoTributaria) = "1" Then
      If nAliquota > 0 Then
         nAliquota = Replace(Replace(CStr(Format(nAliquota, "0.00")), ".", ""), ",", "")
      Else
         nAliquota = "Ta"
      End If
   Else
       If Trim(cSituacaoTributaria) = "2" Then
          nAliquota = "II"
       ElseIf Trim(cSituacaoTributaria) = "3" Then
               nAliquota = "NN"
       ElseIf Trim(cSituacaoTributaria) = "4" Then
               nAliquota = "FF"
       End If
   End If
   nRet = Daruma_FI_VendeItem(cCodigoProd, CNOME, nAliquota, cFracionado, nQt, 2, nPreco, "$", "0")
Else
   ImprimirItemCupomDaruma = False
   Exit Function
End If

ImprimirItemCupomDaruma = True

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function
Function DadosCliente(nCodigoCliente As Long, nLoja As Integer) As Collection
On Error GoTo dkjskdsjk
Dim clDadosCliente As New Collection
adoConsulta.RecordSource = "select nome,endereco,bairro,cidade,cep, cpf,rg from clientes where codigo=" & nCodigoCliente & " and loja =" & nLoja
adoConsulta.Refresh
With adoConsulta.Recordset
     If .RecordCount > 0 Then
        clDadosCliente.Add !nome
        clDadosCliente.Add !Endereco
        clDadosCliente.Add !Bairro
        clDadosCliente.Add !Cidade
        clDadosCliente.Add !CEP
        clDadosCliente.Add !CPF
        clDadosCliente.Add !RG
        
     End If
End With

Set DadosCliente = clDadosCliente

Exit Function
dkjskdsjk:
MsgBox Err.Description

End Function
Function ImprimeNaoFiscal(ByVal cCodigoProd, ByVal CNOME As String, ByVal nQt, ByVal nPreco, ByVal nAliquota, Optional nCodigoCliente As Long, Optional nLoja As Integer, Optional bFracionado As Boolean) As Boolean
On Error GoTo ksjdksjk
   
   Open vPortaImpressao For Output As #1
If List1.ListCount = 2 Then
   
   cNomeEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!nome), " ", Form1.lojaAtual.Recordset!nome)
   cEndeEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!Endereco), " ", Form1.lojaAtual.Recordset!Endereco)
   cFoneEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!Fone), " ", Form1.lojaAtual.Recordset!Fone)
   cCidadeEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!Cidade), " ", Form1.lojaAtual.Recordset!Cidade)
   cEstadoEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!estado), " ", Form1.lojaAtual.Recordset!estado)
   cCNPJEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!CNPJ), " ", Form1.lojaAtual.Recordset!CNPJ)
   cIEEmpresaAtiva = IIf(IsNull(Form1.lojaAtual.Recordset!IE), " ", Form1.lojaAtual.Recordset!IE)
    
    
      
    
   If Form1.lojaAtual.Recordset!imprimirdadosdalojanota Then
       Print #1, cNomeEmpresaAtiva
       Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
       Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
       Print #1, "CNPJ/CPF: " & cCNPJEmpresaAtiva & "  IE: " & cIEEmpresaAtiva
   End If
   If nCodigoCliente > 0 Then
      Dim clDadosCliente As New Collection
      Set clDadosCliente = DadosCliente(nCodigoCliente, nLoja)
      Print #1, "------------------------------------------------"
      Print #1, Trim(Str(nCodigoCliente)) & " " & clDadosCliente.Item(1)
      Print #1, "CPF     : " & clDadosCliente(6) & "    RG: " & clDadosCliente(7)
      Print #1, "Endereço: " & clDadosCliente(2)
      Print #1, "Bairro  : " & clDadosCliente(3) & "    Cidade: " & clDadosCliente(4)
   End If
   Print #1, "------------------------------------------------"
   Print #1, "SEQ No   : " & CheckOut.NumeroVenda + "       OPERADOR : " & CheckOut.Operador
   Print #1, "DATA     : " & Date & "  HORA: " & Time
   Print #1, "------------------------------------------------"
   Print #1, "Descricao              Qt      Preço     Total"
   Print #1, "------------------------------------------------"
End If
    Print #1, CNOME
    cLinha = ""
    strDetalhes = Padr(IIf(IsNull(cCodigoProd), " ", cCodigoProd), 20, " ")
    
    strQtd = Padr(IIf(IsNull(nQt), " ", Format(Round(nQt, 3), IIf(bFracionado, "###,##0.00", "###,##0.000"))), 3, " ")
    strValor = Padl(IIf(IsNull(nPreco), 0, Format(nPreco, "###,##0.00")), 0)
    strValorTotal = Padl(IIf(IsNull(Round((nPreco * nQt), 2)), 0, Format(Round(nPreco * nQt, 2), "###,##0.00")), 0)
    cLinha = strDetalhes & Space(27 - IIf((Len(strDetalhes) + Len(strQtd)) > 27, 27, (Len(strDetalhes) + Len(strQtd))))
    cLinha = cLinha & strQtd
    cLinha = cLinha & Space(9 - (Len(strImpresso) + Len(strValor)))
    cLinha = cLinha & strValor
    cLinha = cLinha & Space(8 - IIf(Len(strImpresso) + Len(strValorTotal) > 8, 8, Len(strImpresso) + Len(strValorTotal)))
    cLinha = cLinha & strValorTotal
    Print #1, cLinha
    Printer.EndDoc
    Close #1

Exit Function
ksjdksjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub dcTbPreco_KeyPress(KeyAscii As Integer)
On Error GoTo kdjskj

    If KeyAscii = 13 Then
       CodProd.SetFocus
    End If
    
Exit Sub
kdjskj:
MsgBox Err.Description
End Sub

Private Sub dcTbPreco_LostFocus()
On Error GoTo kdjskjd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dcTbPreco.RowSource

With rstTmp
     If .AbsolutePosition > 0 Then
        .MoveFirst
        .Find "codigo=" & dcTbPreco.BoundText
        tabelaPrecoAtiva = IIf(IsNull(!descricao), "", !descricao)
        tabelaativa = !ChaveUnica
     End If
End With

Exit Sub
kdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatBttn1_Click()
On Error GoTo fdjkdjk
    If bNotaInterrompida Then
       dadosorc.RecordSource = "select * from dadosorc where codigo=" & nCodigoNotaInterrompida
       dadosorc.Refresh
    End If
    With dadosorc.Recordset
        lbTotalitens.Caption = "Total de Itens:"
         If Not bNotaInterrompida Then
            .AddNew
            !Codigo = GerarNovoCodigoTabela(dadosorc.ConnectionString, "dadosorc")
            !Feito = "N"
            !Data = Date
            !Hora = Str(Time)
            !codmov = "2"
            !LOJA = Form1.lojaAtual.Recordset!Codigo
            !nomemov = "Saída por Venda"
            !tipomov = "S"
            !Filial = nFilial
        End If
        
        vLimiteCompraCliente = 0
        nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
        If nClientePadrao > 0 Then
            cNomeCliente = RetornaNomeCliente(nClientePadrao)
        End If
        txCodCliente.Text = IIf(nClientePadrao = 0, 0, nClientePadrao)
        If Not bNotaInterrompida Then
           !CodCliente = Trim(txCodCliente.Text)
        End If
        dcCliente.Text = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
        If Not bNotaInterrompida Then
            !Cliente = Trim(dcCliente.Text)
        Else
             dcCliente = IIf(IsNull(dadosorc.Recordset.Fields("cliente").Value), "", dadosorc.Recordset.Fields("cliente").Value)
             txCodCliente = IIf(IsNull(dadosorc.Recordset.Fields("codcliente").Value), "", dadosorc.Recordset.Fields("codcliente").Value)
             dcVendedor.BoundText = IIf(IsNull(dadosorc.Recordset.Fields("codvendedor").Value), "", dadosorc.Recordset.Fields("codvendedor").Value)
             'txCodCliente = IIf(IsNull(dadosorc.Recordset.Fields("codcliente").Value), "", dadosorc.Recordset.Fields("codcliente").Value)
        End If
        Alerta.Visible = False
        If Not bNotaInterrompida Then
           .Update
        End If
        nCodigoVenda = !Codigo
        NumeroVenda = nCodigoVenda
        nRet = IniciaNota()
        Command5.Enabled = True
        bSituacaoTransacaoTef = 0
    End With
dadosorc.RecordSource = "select * from dadosorc where codigo=" & nCodigoVenda
dadosorc.Refresh
CodProd.SetFocus
Exit Sub
fdjkdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub idproduto_Change()
On Error GoTo djkdfjk
                itenspreco.RecordSource = "SELECT tabeladepreco.descricao as Tabela, itenstabelapreco.precovenda as PrecoVenda FROM tabeladepreco INNER JOIN itenstabelapreco ON itenstabelapreco.codigo=tabeladepreco.chaveunica WHERE itenstabelapreco.codigoproduto=" & tabeladegrades.Recordset!ChaveUnica
                itenspreco.Refresh
                gradeprecos.Columns(1).NumberFormat = "0.00"
                gradeprecos.Columns(1).Width = 2000
Exit Sub
djkdfjk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub CodProd_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo JNDSJHDS
vCodTime = 0
If KeyCode <> 8 Then
   Atalhos KeyCode, Shift
End If

Exit Sub
JNDSJHDS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CodProd_LostFocus()
tempo_caixa.Enabled = False
End Sub

Private Sub Command1_Click()

If Tarja.Visible = True Then
    Exit Sub
End If

If Command1.Caption = "&Qtd. Auto" Then
   Command1.Caption = "&Qtd. Livre"
Else
   Command1.Caption = "&Qtd. Auto"
End If
CodProd.SetFocus
CodProd.SelStart = 0
CodProd.SelLength = Len(Trim(CodProd))

End Sub

Private Sub Command1_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Command2_Click()
On Error GoTo DKFJDKJ

If Tarja.Visible = True Then
    Exit Sub
End If
 
cSalvaItensorc = itensorc.RecordSource
itensorc.RecordSource = "SELECT  RTRIM(left(descricao,20)) + replicate(' ',20 - len(left(RTRIM(descricao),20)) ) + " & _
"'| QT: ' + RTRIM(CAST(CONVERT(float, quantidade) AS varchar)) +  replicate(' ',7-left(len(RTRIM(CAST(CONVERT(float, quantidade) AS varchar))),7) ) +" & _
"'| PREÇO: ' + RTRIM(CAST(CONVERT(float, preco) AS varchar)) " & _
"AS PRODUTO , " & _
"RTRIM(CAST(idunico AS varchar)) + '|' + RTRIM(descricao) + '|' + RTRIM(CAST(CONVERT(float, quantidade) AS varchar)) + '|' + RTRIM(CAST(CONVERT(float, preco) AS varchar)) + '|' + RTRIM(CAST(CONVERT(float, total) AS varchar)) AS PRODUTO2 " & _
"FROM ITENSORC WHERE CODIGO=" & NumeroVenda & " order by idunico"
itensorc.Refresh
 

If itensorc.Recordset.RecordCount = 0 Then
   itensorc.RecordSource = cSalvaItensorc
   itensorc.Refresh
   CodProd.SetFocus
   Exit Sub
End If
ITENSCANCELADO.Visible = Not ITENSCANCELADO.Visible
ITENSCANCELADO.Refresh
If ITENSCANCELADO.Visible = True Then
   ITENSCANCELADO.SetFocus
   ITENSCANCELADO = ""
Else
   itensorc.RecordSource = "select * from itensorc where codigo=" & NumeroVenda
   itensorc.Refresh
   CodProd.SetFocus
End If

Exit Sub
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()

If Tarja.Visible = True Then
    Exit Sub
End If

If Command3.Caption = "C/&Gaveta" Then
  Command3.Caption = "S/&Gaveta"
Else
  Command3.Caption = "C/&Gaveta"
End If
CodProd.SetFocus
End Sub

Private Sub Command4_KeyPress(KeyAscii As Integer)
Unload Me
End Sub

Private Sub Command3_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Command5_Click()
On Error GoTo skjdskj
    
    If Tarja.Visible = True Then
        Exit Sub
    End If
    
    If List1.ListCount <= 3 Then
        If Command5.Caption = "+" Then
           Command5.Caption = "-"
        Else
           Command5.Caption = "+"
        End If
        CabecalhoNota
        CodProd.SetFocus
    End If

Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub CabecalhoNota()
On Error GoTo skjdskj
List1.Clear
CNOME = PadC(Trim(Form1.lojaAtual.Recordset!nome), 30, " ")
AdcionarTextoListBox (CNOME)
If Command5.Caption = "+" Then
   AdcionarTextoListBox (PadC("CUPOM FISCAL", 30, " "))
Else
   AdcionarTextoListBox (PadC("CUPOM - VENDA", 30, " "))
End If
 
Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command5_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Command6_Click()
On Error GoTo dskhfdjh
    
    If Tarja.Visible = True Then
        Exit Sub
    End If

    CarregaForm = 1
    ListaProdCheckOut.CodTabelaPreco = tabelaativa
    OcultaCampos False
    ExpandeFundo True
    ListaProdCheckOut.Show 1
    ExpandeFundo False
    OcultaCampos True
    CodProd.SetFocus
    CodProd.SelLength = Len(CodProd.Text)

Exit Sub
dskhfdjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub consultar_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
consultar.Value = True
End Sub

Private Sub FlatB_Click(Index As Integer)
On Error GoTo dskhfdjh
 nRet = IniciaNota()
  CodProd.SetFocus
Exit Sub
dskhfdjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatB_GotFocus(Index As Integer)
Timer1.Enabled = False
End Sub

Private Sub FlatB_LostFocus(Index As Integer)
If FrameVendaExpandido = 1 Then
    Timer1.Enabled = True
End If
End Sub


Private Sub dbgrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
            
    If KeyCode > 40 Then
       Alerta.Visible = False
       dcCliente.Text = dcCliente & IIf(KeyCode = 190, ".", Chr(KeyCode))
       SendKeys "{end}"
       dcCliente.SetFocus
       With Cliente.Recordset
           .Find ("nome LIKE '" & dcCliente.Text & "*'")
           If .EOF Then
              MsgBox "Informação inexistente", vbCritical, "Orçamento"
              vLimiteCompraCliente = 0
           End If
       End With
    End If
    
    If KeyCode = 8 Then
       dcCliente.SetFocus
       SendKeys "{backspace}"
    End If
            
    If KeyCode = 13 Then
        Alerta.Visible = False
        If Not IsNull(Cliente.Recordset!nome) Then
            If Cliente.Recordset!Bloqueio = True Then
               MsgBox "CLIENTE BLOQUEADO - " & Trim(Cliente.Recordset!motivo)
               txCodCliente.Text = 0
               dcCliente.Text = "** Consumidor **"
               dadosorc.Recordset.Fields("codcliente").Value = "0"
               dadosorc.Recordset.Fields("cliente").Value = dcCliente.Text
               dadosorc.Recordset.UpdateBatch adAffectAllChapters
               SetarClienteCartao New Collection
               vLimiteCompraCliente = 0
               dadosorc.Recordset.Update
               dcCliente.SetFocus
               dcCliente.SelLength = Len(dcCliente)
               dbgrid4.Visible = False
               Exit Sub
            Else
                If Not IsNull(Cliente.Recordset!NASC) Then
                    If IsDate(Cliente.Recordset!NASC) Then
                        If Day(Date) = Day(Cliente.Recordset!NASC) And Month(Date) = Month(Cliente.Recordset!NASC) Then
                            frmAniversario.vNome = Cliente.Recordset!nome
                            frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                            Me.Enabled = False
                            frmAniversario.Show 1
                            Me.Enabled = True
                        End If
                    End If
                End If
                dcCliente.Text = IIf(Len(Trim(Cliente.Recordset!nome)) > 0, Cliente.Recordset!nome, "")
                txCodCliente.Text = CStr(Cliente.Recordset!Codigo)
                RealizarConsultaCartaoFidelidade
                AtualizaTabelaPadrao
                CodProd.SetFocus
                dadosorc.Recordset.Fields("codcliente").Value = Cliente.Recordset.Fields("codigo").Value
                dadosorc.Recordset.Fields("cliente").Value = Cliente.Recordset.Fields("nome").Value
                dadosorc.Recordset.UpdateBatch adAffectAllChapters
                
                dbgrid4.Visible = False
                
                
            End If
            vLimiteCompraCliente = IIf(IsNull(Cliente.Recordset!limite), 0, Cliente.Recordset!limite)
            VerDuplicatas Cliente.Recordset!Codigo
            VerOcorrenciasCliente Cliente.Recordset!idunico
        End If
    End If
    
    If KeyCode = 27 Then
        dbgrid4.Visible = False
        dcCliente.SetFocus
    End If

Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - 01GUP"
Resume Next
End Sub

Private Sub dbgrid4_LostFocus()
On Error GoTo AKJSDKSJ
Exit Sub
AKJSDKSJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcCliente_GotFocus()
On Error GoTo errobusca
            
    dcCliente.BackColor = &HC0FFFF
    dcCliente.ForeColor = &H0
    dcCliente.SelStart = 0
    dcCliente.SelLength = Len(dcCliente)
    

Exit Sub
errobusca:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Sub

Private Sub dcCliente_KeyPress(KeyAscii As Integer)
On Error GoTo errobusca
    If KeyAscii = 13 Then
        Alerta.Visible = False
        If dcCliente.Text <> "** Consumidor **" And Len(dcCliente.Text) > 0 Then
             If Cliente.Recordset.AbsolutePosition > 0 Then
                 dcCliente.Text = IIf(Len(Trim(Cliente.Recordset!nome)) > 0, CStr(Cliente.Recordset!nome), "")
                 txCodCliente.Text = CStr(Cliente.Recordset!Codigo)
                 RealizarConsultaCartaoFidelidade
                 If Not IsNull(Cliente.Recordset!NASC) Then
                     If IsDate(Cliente.Recordset!NASC) Then
                         If Day(Date) = Day(Cliente.Recordset!NASC) And Month(Date) = Month(Cliente.Recordset!NASC) Then
                            frmAniversario.vNome = Cliente.Recordset!nome
                            frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                            Me.Enabled = False
                            frmAniversario.Show 1
                            Me.Enabled = True
                         End If
                     End If
                 End If
                 vLimiteCompraCliente = IIf(IsNull(Cliente.Recordset!limite), 0, Cliente.Recordset!limite)
                 VerOcorrenciasCliente (Cliente.Recordset!Codigo)
                 dbgrid4.Visible = False
                 dbgrid4.Height = 100
                 CodProd.SetFocus
             End If
        Else
            If Len(Trim(dcCliente.Text)) = 0 Then
                 dcCliente.Text = "** Consumidor **"
                 SetarClienteCartao New Collection
                 
                 txCodCliente.Text = 0
                 vLimiteCompraCliente = 0
                 dbgrid4.Visible = False
                 dbgrid4.Height = 100
                 CodProd.SetFocus
            Else
                 CodProd.SetFocus
            End If
        End If
        If IsNull(Cliente.Recordset!Codigo) = True Then
            vLimiteCompraCliente = IIf(IsNull(Cliente.Recordset!limite), 0, Cliente.Recordset!limite)
            VerDuplicatas Cliente.Recordset!Codigo
            VerOcorrenciasCliente Cliente.Recordset!idunico
        End If
    End If
Exit Sub
errobusca:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Sub

Private Sub dcCliente_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errobusca
            
    If Len(Trim(dbcombo1)) = 1 Then
        Cliente.Refresh
    End If
    If UCase(Chr(KeyCode)) Like "[A-Z]" Then
        dbgrid4.Visible = True
        dbgrid4.Height = 3060
        dcCliente.SetFocus
        Cliente.RecordSource = "select * from clientes where nome like '" & dcCliente.Text & "%' AND LOJA in( " & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Cliente.ConnectionString) & " ) ORDER BY NOME"
        Cliente.Refresh
    End If
    If KeyCode = vbKeyDown Then
        If dbgrid4.Visible = True Then
            dbgrid4.Height = 3060
            dbgrid4.SetFocus
        End If
    End If

Exit Sub
errobusca:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Sub
Sub AtualizaTabelaPadrao()
On Error GoTo skdjsjdk

    If IsNumeric(txCodCliente) And txCodCliente <> "0" Then
       If Not IsNull(Form1.lojaAtual.Recordset!TabelaPrecoPadraoClienteCheckOut) Then
          If Form1.lojaAtual.Recordset!TabelaPrecoPadraoClienteCheckOut > 0 Then
             With tabeladepreco.Recordset
                  .MoveFirst
                  .Find "codigo=" & Form1.lojaAtual.Recordset!TabelaPrecoPadraoClienteCheckOut
             End With
             tabelaativa = tabeladepreco.Recordset!ChaveUnica
             Exit Sub
          End If
       End If
    End If
    tabeladepreco.Recordset.MoveFirst
    tabelaativa = tabeladepreco.Recordset!ChaveUnica



Exit Sub
skdjsjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcCliente_LostFocus()
On Error GoTo skdjsk
    dcCliente.BackColor = &H0
    dcCliente.ForeColor = &HFFFFFF
    
    
    
    AtualizaTabelaPadrao
    Exit Sub
skdjsk:
    MsgBox Err.Description
    Resume Next
End Sub

Private Sub dcVendedor_GotFocus()
dcVendedor.BackColor = &HC0FFFF
dcVendedor.ForeColor = &H0&
InicializarUI_DCVEndedor Form1.lojaAtual.Recordset!Codigo
End Sub

Private Sub dcVendedor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcVendedor_LostFocus()
On Error GoTo skdjskdj

dcVendedor.BackColor = &H0&
dcVendedor.ForeColor = &HFFFFFF
CodProd.SetFocus

dadosorc.Recordset.Fields("codvendedor").Value = dcVendedor.BoundText
dadosorc.Recordset.Fields("vendedor").Value = dcVendedor
dadosorc.Recordset.UpdateBatch adAffectAllChapters


Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
    On Error GoTo sdkdfkj
    BlockInput (False)
    If CarregaForm = 0 Then
    
        If Not Checkout_InicializarCamposRegistros() Then Exit Sub
        
        
        Me.Caption = "CheckOut"
        FrameVendaExpandido = 0
        If Form1.lojaAtual.Recordset.AbsolutePosition > 0 Then
           empresa1 = Form1.lojaAtual.Recordset!nome
           empresa2 = Form1.lojaAtual.Recordset!nome
        End If
        tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & RetornaCodigoLojaMatriz
        tabeladepreco.Refresh
         
        abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & IIf(Len(Trim(cCodCaixa)) <= 0, "0", cCodCaixa) & " and loja=" & RetornaCodigoLojaMatriz
        abrir.Refresh
        
        
        If abrir.Recordset.RecordCount = 0 Then
            MsgBox "O operador de caixa não possui nenhum caixa aberto.", vbCritical, "Automação - DinnamuS"
            BloqueiaCampos (False)
            CarregaForm = 1
            Exit Sub
        Else
            If IIf(IsNull(abrir.Recordset.Fields("caixaoff").Value), False, abrir.Recordset.Fields("caixaoff").Value) Then
               MsgBox "O Caixa selecionado é um CAIXA OFFLINE. ACESSO SOMENTE NO PDV", vbExclamation
               BloqueiaCampos (False)
               CarregaForm = 1
               Exit Sub
            End If
            BloqueiaCampos (True)
            vCodigoControleCX = abrir.Recordset!controlecx
            HabilitarTEF = IIf(IsNull(abrir.Recordset!AbilitarTEF), False, abrir.Recordset!AbilitarTEF)
            nFilial = IIf(IsNull(abrir.Recordset!Filial), 0, abrir.Recordset!Filial)
            bAcionarGavata = IIf(IsNull(abrir.Recordset!gaveta), False, abrir.Recordset!gaveta)
            
        End If
        If HabilitarTEF Then
           admTEF.Enabled = True
        End If
        
        If Not InicializarUI(Form1.lojaAtual.Recordset!Codigo) Then
            MsgBox "Não foi possível inicializar a UI", vbInformation
            Unload Me
        End If
        
        
        dcVendedor.BoundText = CodUsuarioCaixaVenda
        
        If tabeladepreco.Recordset.RecordCount = 0 Then
           MsgBox "Não existe tabela de Preço.", vbCritical
           Unload Me
           Exit Sub
        Else
           tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
           tabelaativa = tabeladepreco.Recordset!ChaveUnica
           dcTbPreco.BoundText = tabeladepreco.Recordset!Codigo
        End If
    
        vPortaImpressao = GetImpressoraOrcamento2()
        If Len(Trim(vPortaImpressao)) <= 0 Then
            vPortaImpressao = "LPT1"
        End If
    
        If Len(Trim(Form1.lbNomeUsuario)) = 0 Then
           Operador = "Dinnamus"
        Else
           Operador = vNomeUsuario
        End If
        
        
        
        dadosorc.Refresh
        itensorc.Refresh
        
        CarregaForm = 1
        
        
        Dim clNotaInterrompida As New Collection
        Set clNotaInterrompida = Checkout_VerificarSeExisteNotaInterrompida()
        If clNotaInterrompida.Count > 0 Then
            MsgBox "Foi identificado uma nota interrompida. O sistema recarregara os itens novamente...aguarde", vbExclamation
            bNotaInterrompida = True
            nCodigoNotaInterrompida = CDbl(clNotaInterrompida("Nota"))
            FlatBttn1_Click
            If Not CheckOut_RecarregarNotaInterrompida(clNotaInterrompida) Then
                MsgBox "Não foi possível recarregar a nota interrompida", vbExclamation
                NovaVenda
            End If
        Else
            FlatBttn1_Click
        End If
        
        
        
    End If
Exit Sub
sdkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    vCodTime = 0
    Atalhos KeyCode, Shift
End Sub

Private Sub Form_Load()
On Error GoTo skjskdjk

    Form1.Caption = Me.Caption
    Form1.Refresh
    
    trans = 255
    
    If App.PrevInstance = False Then
        CarregaForm = 0
        vCodTime = 0
        nQtLivreX = 0
    Else
        MsgBox "Este módulo já esta em uso.", vbExclamation, "DinnamuS - Vendas"
        End
    End If

    'If Not IsNull(Form1.lojaAtual.Recordset!caminhologo) Then
    '   If Len(Trim(Form1.lojaAtual.Recordset!caminhologo)) > 0 Then
    '      frmImagem.Visible = True
    '      imgLogoLoja.Picture = LoadPicture(Form1.lojaAtual.Recordset!caminhologo)
    '   End If
    'End If
    If Not dDao.AbrirConexaoUniversal(True) Then
        MsgBox "Não foi possível iniciar a conexão", vbInformation
        
        End
    End If
    
    

Exit Sub
skjskdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Option1_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Option2_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Form_Resize()
On Error GoTo SKJDSKJK

FrImpressora.Height = CheckOut.Height - 80

'BTVendas.Top = CheckOut.Height - 400
'BTVendas.Left = CheckOut.Width - BTVendas.Width
'BTOperac.Top = CheckOut.Height - 400
'BTOperac.Left = BTVendas.Left - BTOperac.Width
'BTCaixa.Top = CheckOut.Height - 400
'bTCaixa.Left = BTOperac.Left - BTCaixa.Width


'Frame3.Top = CheckOut.Height - 1750
'Frame3.Left = CheckOut.Width - Frame3.Width
'Frame4.Top = CheckOut.Height - 1750
'Frame4.Left = BTCaixa.Left
'Frame5.Top = CheckOut.Height - 1750
'Frame5.Left = CheckOut.Width - Frame5.Width
'HoraExt.Left = CheckOut.Width - 1200
'DataExt.Left = CheckOut.Width - 4750

Exit Sub
SKJDSKJK:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo skdjskj
If vECF = "SWEDA MFD STxxxx" Then
    ECF_FechaPortaSerial
End If
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub ITENSCANCELADO_KeyPress(KeyAscii As Integer)
On Error GoTo SKJDSKJK

If KeyAscii = 13 Then
    If Len(Trim(ITENSCANCELADO)) > 0 And Not IsNull(ITENSCANCELADO.SelectedItem) Then
        aMatriz = Split(ITENSCANCELADO.BoundText, "|")
        nItemASerCancelado = ITENSCANCELADO.SelectedItem
        nCodigo = aMatriz(0)
        CNOME = aMatriz(1)
        nQt = aMatriz(2)
        nPreco = aMatriz(3)
        nTotal = aMatriz(4)
        
        If MsgBox("Confirma o cancelamento do item << " & aMatriz(1) & " >> ?", vbInformation + vbYesNo, "Cancelamento de Item") = vbYes Then
           LiberarComSenha.vLiberaExclusaoItem = "I"
           LiberarComSenha.lbMensagem = "Informe a sigla e senha de um usuário para Excluir o Ítem da Venda."
           LiberarComSenha.lbMensagem.Visible = True
           cLiberadoExclusao = ""
           LiberarComSenha.Show 1
           If cLiberadoExclusao <> "" Then
              Excluir_item nCodigo, CNOME, CDbl(nTotal), CDbl(nPreco), nQt, nItemASerCancelado
              AdcionarTextoListBox "********************** ITEM CANCELADO *********************"
              AdcionarTextoListBox PadC(CNOME & " - RS " & nTotal, 30, " ")
           Else
              MsgBox "Você não possui PERMISSÃO para efetuar esta operação ", vbExclamation, "DinnamuS"
           End If
        End If
        List1.Selected(List1.ListCount - 1) = True
    End If
    ITENSCANCELADO.Visible = False
    CodProd.SetFocus
End If

Exit Sub
SKJDSKJK:
MsgBox Err.Description
Resume Next
End Sub
Private Sub Excluir_item(ByVal nCodigo, ByVal CNOME, ByVal nTotal As Double, ByVal nPreco As Double, ByVal nQt As Double, ByVal nItemASerCancelado)
On Error GoTo akjsakjs

itensorc.RecordSource = "select * from itensorc where idunico=" & nCodigo
itensorc.Refresh
With itensorc.Recordset
     If .RecordCount > 0 Then
        .Delete
        If Not Image2.Visible Then
            If Command5.Caption = "-" Then
               Open vPortaImpressao For Output As #1
               cLinha = Trim(CStr(nPreco)) + "     x     " + Trim(CStr(nQt)) + "    =   " + Trim(Str(Round(Format(nPreco * nQt, "###0.00"), 2)))
               Print #1, "************** ITEM CANCELADO ****************"
               Print #1, CNOME
               Print #1, cLinha
               Print #1, "**********************************************"
               Printer.EndDoc
               Close #1
            Else
               nRet = ExcluirItemFiscal(nItemASerCancelado)
            End If
        End If
        Total = Round(Val(Total) - (nTotal), 2)
     End If
End With


Exit Sub
akjsakjs:
MsgBox Err.Description
Resume Next

End Sub
Function ExcluirItemFiscal(ByVal nItemASerCancelado) As Integer
On Error GoTo skdjskdjsk
   
    If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
        Dim vCancelaItemCupomFiscal As Boolean
        vCancelaItemCupomFiscal = False
        While vCancelaItemCupomFiscal = False
            RetornoBematech = Bematech_FI_CancelaItemGenerico(nItemASerCancelado)
            vRetorno = VerificaRetornoImpressora("", "", "Cancelamento de Item", False)
            If vRetorno < 1 Then
                If MsgBox("Não foi possivel CANCELAR O ITEM do Cupom Fiscal. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                    RetornoBematech = CancelamentoCupomBematechNoMeio
                    If RetornoBematech < 1 Then
                        vCancelaItemCupomFiscal = True
                        ExcluirItemFiscal = 0
                        Exit Function
                    End If
                End If
            Else
               vCancelaItemCupomFiscal = True
            End If
        Wend
    
    ElseIf vECF = "Daruma" Then
           
        If VerSeAImpressoraEstaLigada Then
            nRet = Daruma_FI_CancelaItemGenerico(nItemASerCancelado)
            If nRet <> 1 Then
                ExcluirItemFiscal = 0
            Else
                ExcluirItemFiscal = 1
            End If
        Else
            ExcluirItemFiscal = 0
        End If
           
    ElseIf vECF = "SWEDA MFD STxxxx" Then
       If VerSeAImpressoraSweedaEstaLigada Then
            nRet = ECF_CancelaItemGenerico(nItemASerCancelado)
            If nRet <> 1 Then
                ExcluirItemFiscal = 0
            Else
                ExcluirItemFiscal = 1
            End If
        Else
            ExcluirItemFiscal = 0
        End If
    ElseIf vECF = "Corisco" Then
    
    End If
        
Exit Function
skdjskdjsk:
MsgBox Err.Description
Resume Next
End Function

Private Sub Label9_Click()

End Sub

Private Sub List1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
    If KeyCode <> 27 And KeyCode <> 123 Then
        List1.SetFocus
    End If
    
End Sub

Private Sub nome_produto_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjskdjak
    
    If KeyAscii = 13 Then
        Produtos.RecordSource = "select itensgradeproduto.codbarraint  from itensgradeproduto inner join cadproduto on cadproduto.chaveunica=itensgradeproduto.codigo where cadproduto.nome='" & Trim(nome_produto) & "'"
        Produtos.Refresh
        If Produtos.Recordset.RecordCount > 0 Then
            CodProd = Produtos.Recordset!codbarraint
        Else
            MsgBox "Produto não localizado", vbInformation, "DinnamuS"
        End If
        CodProd.SetFocus
        SendKeys "{enter}"
        nome_produto.Visible = False
    ElseIf KeyAscii = 27 Then
           CodProd.SetFocus
           nome_produto.Visible = False
    End If

Exit Sub
sdkjskdjak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub nome_produto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
       CodProd.SetFocus
       nome_produto.Visible = False
End If
End Sub

Private Sub Preco_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub preco_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub Form_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub produto_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Produto_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub qtd_GotFocus()
If Command1.Caption = "&Qtd. Auto" Then
    If qtd.Locked = True Then
        CodProd.SetFocus
    End If
End If
End Sub

Private Sub qtd_KeyPress(KeyAscii As Integer)
If KeyAscii > 58 Then
    Exit Sub
ElseIf KeyAscii = 13 Then
   If Len(Trim(qtd)) > 0 And IsNumeric(qtd) Then
        If Len(CStr(qtd)) < 6 Then
            qtd.Locked = True
            CodProd_KeyPress (13)
        Else
            MsgBox "Valor Inválido!", vbExclamation, "Automação DinnamuS"
            qtd.Text = ""
            qtd.SetFocus
        End If
   End If
ElseIf KeyAscii = 44 Then
    KeyAscii = 0
End If
End Sub

Private Sub qtd_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Subtotal_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Subtotal_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub tempo_caixa_Timer()
On Error GoTo kjfdkjfdsk

    If vCodTime = 10 Then
        If List1.ListCount = 2 And Len(Trim(CodProd)) = 0 And CodProd.Locked = False Then
           caixalivre.vOperador = Operador
           caixalivre.Show 1
           vCodTime = 0
        Else
            vCodTime = 0
        End If
    Else
        vCodTime = vCodTime + 1
    End If
    DataExt = Date
    HoraExt = Time

Exit Sub
kjfdkjfdsk:
MsgBox Err.Description
Resume Next
End Sub



Private Sub Total_GotFocus()
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub

Private Sub Total_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub
Function FormaDePagamento()
On Error GoTo fkfgjk
    
    OcultaCampos False
    ExpandeFundo True
    DoEvents
    bVendaFinalizada = False
    
    FormaPagtoCheckout.Show 1
     
    If bVendaFinalizada Then
        CheckOut.txCodCliente = "0"
        CheckOut.AtualizaTabelaPadrao
        CheckOut.Total = 0
        CheckOut.List1.Clear
        CheckOut.CabecalhoNota
        ' CheckOut.tabelaativa = CheckOut.tabeladepreco.Recordset!chaveunica
        CheckOut.BTControle_Click (0)
        CheckOut.BloqueiaCampos True
        CheckOut.dcVendedor.BoundText = CodUsuarioCaixaVenda
        Set cRetornoCartaoFidelidade = New Collection
        
    End If
    ExpandeFundo False
    OcultaCampos True
    bVendaFinalizada = False

Exit Function
fkfgjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub txCodCliente_GotFocus()
txCodCliente.BackColor = &HC0FFFF
txCodCliente.ForeColor = &H0
End Sub

Private Sub txCodCliente_KeyPress(KeyAscii As Integer)
On Error GoTo djkgfjk
If KeyAscii = 13 Then
    If Trim(txCodCliente.Text) = "0" Or Len(txCodCliente.Text) <= 0 Then
        dcCliente.SetFocus
        dcCliente.SelLength = Len(dcCliente)
    Else
        RealizarConsultaCartaoFidelidade
        CodProd.SetFocus
    End If
End If
Exit Sub
djkgfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txCodCliente_LostFocus()
On Error GoTo djkgfjk
    If Not IsNumeric(txCodCliente) Then
       txCodCliente = "0"
       dcCliente.Text = "** Consumidor **"
       Set cRetornoCartaoFidelidade = New Collection
    End If

    If dadosorc.Recordset Is Nothing Then Exit Sub
    If dadosorc.Recordset.AbsolutePosition + 1 > 0 Then
        Alerta.Visible = False
        If Len(txCodCliente.Text) > 0 And txCodCliente <> "0" Then
            Cliente.RecordSource = "select * from clientes where codigo=" & Val(txCodCliente.Text) & " AND LOJA in(" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            Cliente.Refresh
            dbgrid4.Visible = False
            dbgrid4.Height = 100
            If Cliente.Recordset.RecordCount = 0 Then
                MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                txCodCliente.Text = 0
                dadosorc.Recordset.Fields("codcliente").Value = "0"
                dadosorc.Recordset.Fields("cliente").Value = "** Consumidor **"
                dadosorc.Recordset.UpdateBatch adAffectAllChapters
                vLimiteCompraCliente = 0
                dcCliente.Text = "** Consumidor **"
                SetarClienteCartao New Collection
                CodProd.SetFocus
            Else
                If Cliente.Recordset!Bloqueio = True Then
                    MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                    txCodCliente.Text = 0
                    dcCliente.Text = "** Consumidor **"
                    SetarClienteCartao New Collection
                    vLimiteCompraCliente = 0
                    dadosorc.Recordset.Update
                    txCodCliente.SetFocus
                    Exit Sub
                Else
                    If Not IsNull(Cliente.Recordset!NASC) Then
                        If IsDate(Cliente.Recordset!NASC) Then
                            If Day(Date) = Day(Cliente.Recordset!NASC) And Month(Date) = Month(Cliente.Recordset!NASC) Then
                               frmAniversario.vNome = Cliente.Recordset!nome
                               frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                               Me.Enabled = False
                               frmAniversario.Show 1
                               Me.Enabled = True
                            End If
                        End If
                    End If
                    dcCliente = IIf(IsNull(Cliente.Recordset!nome), "", Cliente.Recordset!nome)
                    dadosorc.Recordset.Fields("codcliente").Value = Cliente.Recordset.Fields("codigo").Value
                    dadosorc.Recordset.Fields("cliente").Value = Cliente.Recordset.Fields("nome").Value
                    dadosorc.Recordset.UpdateBatch adAffectAllChapters
                    
                    AtualizaTabelaPadrao
                    dadosorc.Recordset.Update
                End If
                vLimiteCompraCliente = IIf(IsNull(Cliente.Recordset!limite), 0, Cliente.Recordset!limite)
                VerDuplicatas Cliente.Recordset!Codigo
                VerOcorrenciasCliente Cliente.Recordset!idunico
            End If
        End If
    End If
    txCodCliente.BackColor = &H0
    txCodCliente.ForeColor = &HFFFFFF
Exit Sub
djkgfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub vender_GotFocus()
vender.Value = True
If Me.Enabled = True Then
    CodProd.SetFocus
End If
End Sub
Function RegistraItemVenda(ByVal codigoproduto, ByVal DescricaoProd As String, ByVal CorProd As String, ByVal TamanhoProd As String, ByVal UltimoPreco As Currency, ByVal Tributacao As String, ByVal CodAliquota As String, ByVal QuantidadeProd As Currency, ByVal PrecoVenda As Currency, ByVal Referencia As String, ByVal Unidades As String)
On Error GoTo djkgfjk
itensorc.RecordSource = "select * from itensorc where codigo=" & NumeroVenda
itensorc.Refresh
With itensorc.Recordset
  .AddNew
  !idunico = GerarNovoCodigoTabela(dadosorc.ConnectionString, "itensorc")
  !Codigo = NumeroVenda
  !CodProd = codigoproduto
  !nomecor = CorProd
  !codtam = TamanhoProd
  !descricao = DescricaoProd
  !custo = UltimoPreco
  !st = Tributacao
  !ICMS = CodAliquota
  !Quantidade = QuantidadeProd
  !Preco = PrecoVenda
  !Total = CStr(PrecoVenda * QuantidadeProd)
  !ref = Referencia
  !Unidade = Unidades
  .Update
  itensorc.RecordSource = "SELECT DISTINCT * FROM itensorc WHERE codigo=" & NumeroVenda
  itensorc.Refresh
  lbTotalitens.Caption = "Total de Itens: " & CStr(itensorc.Recordset.RecordCount)
End With
Exit Function
djkgfjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub estorno_Click()
On Error GoTo eorirk
nRet = VerificaAcesso("extornar")
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Exit Sub
                
            End If

       nRet = InputBox("Digite o numero do Documento para Estornar", "Estorno de Documento")
        
        If Len(Trim(nRet)) = 0 Then
           ConsultaOrc.opcao = "CK"
           codorc = ""
           ConsultaOrc.Show 1
           If Len(Trim(codorc)) > 0 Then
              nRet = Val(codorc)
           Else
              Exit Sub
           End If
           
        End If
        
        If Len(nRet) > 0 Then
           DatPrimaryRS.RecordSource = "select * from dadosorc where codigo=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
           DatPrimaryRS.Refresh
           If DatPrimaryRS.Recordset.RecordCount > 0 Then
           cRet = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
             If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo + vbQuestion, "Estorno") = vbNo Then
                    Exit Sub
             End If
              Cancelamento.Refresh
              With Cancelamento.Recordset
                    .AddNew
                    !Codigo = GerarNovoCodigoTabela(dadosorc.ConnectionString, "cancelamento")
                    !codigocotacao = DatPrimaryRS.Recordset!Codigo
                    !vendedor = DatPrimaryRS.Recordset!vendedor
                    !Usuario = vNomeUsuario
                    !motivo = cRet
                    !Data = Date
                    !Hora = Time
                    !valor = DatPrimaryRS.Recordset!valor
                    .Update
              End With
              
              
              nRet = Auditar("VENDA", "EXTORNOU VENDA Nº " & NumeroVenda & " no valor de " & DatPrimaryRS.Recordset!valor & " -DATA " & MaskEdBox1)
             Dim nFilialNota As Integer
             nFilialNota = IIf(IsNull(DatPrimaryRS.Recordset!Filial), 0, DatPrimaryRS.Recordset!Filial)
             FormaPagtoCheckout.Refresh
             FormaPagtoCheckout.itensmoviestoque.Refresh
             If FormaPagtoCheckout.dadosmov.Recordset Is Nothing Then
                FormaPagtoCheckout.dadosmov.Refresh
             End If
              With FormaPagtoCheckout.dadosmov.Recordset
                   .AddNew
                   !Codigo = GerarNovoCodigoTabela(dadosorc.ConnectionString, "dadosmoviestoque")
                   !codmov = "11"
                   !nomemov = "Entrada por Estorno"
                   !tipomov = "E"
                   !Data = Date
                   !Feito = "S"
                   !LOJA = Form1.lojaAtual.Recordset!Codigo
                   .Update
                   nCodigoMovEstoque = !Codigo
            End With
            If FormaPagtoCheckout.itensadevolver.Recordset Is Nothing Then
                FormaPagtoCheckout.itensadevolver.Refresh
            End If
            
            FormaPagtoCheckout.itensadevolver.RecordSource = "select * from itensdevolvidos where codigo=" & DatPrimaryRS.Recordset!Codigo
            FormaPagtoCheckout.itensadevolver.Refresh
            If FormaPagtoCheckout.itensadevolver.Recordset.RecordCount > 0 Then
              With FormaPagtoCheckout.dadosmov.Recordset
                   .AddNew
                   !codmov = "14"
                   !Codigo = GerarNovoCodigoTabela(dadosorc.ConnectionString, "dadosmoviestoque")
                   !nomemov = "Estorno de Troca"
                   !tipomov = "S"
                   !Data = Date
                   '!valor = totalmov
                   !Feito = "S"
                   !LOJA = Form1.lojaAtual.Recordset!Codigo
                   !codigovenda = DatPrimaryRS.Recordset!Codigo
                   .Update
                   nCodigoMovEstorno = !Codigo
            End With
            
            End If
            
            itensorc.RecordSource = "select * from itensorc where codigo=" & DatPrimaryRS.Recordset!Codigo
            itensorc.Refresh
            With itensorc.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                   AbrirConexaoUniversal True
                   While Not .EOF
                              nQuantMov = !Quantidade
                              nCodprodMov = !CodProd
                              nCodprod = !CodProd
                              cDescricao = !descricao
                              nQuant = !Quantidade
                              nPreco = !Preco
                              nTotal = !Total
                              cCodCor = !codcor
                              CCodTam = !codtam
                              cNomeCor = !nomecor
                              cUnidade = !Unidade
                              FormaPagtoCheckout.tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                              FormaPagtoCheckout.tabeladegrades.Refresh
                              With FormaPagtoCheckout.tabeladegrades.Recordset
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      If IsNull(!estoqueinicial) = True Then
                                        !estoqueinicial = nQuantMov
                                      Else
                                         !estoqueinicial = !estoqueinicial + nQuantMov
                                     End If
                                      .Update
                                      
                                      Atendimento_BaixaEstoque_Filial CDbl(nCodprod), CCur(nQuant), "E", nFilialNota, Form1.lojaAtual.Recordset!Codigo
                                      
                                      With FormaPagtoCheckout.itensmoviestoque.Recordset
                                          .AddNew
                                          !ChaveUnica = GerarNovoCodigoTabela(dadosorc.ConnectionString, "itensmovestoque")
                                          !Codigo = nCodigoMovEstoque
                                          !CodProd = nCodprod
                                          !descricao = cDescricao
                                          !codmov = "11"
                                          !nomemov = "Entrada por Estorno"
                                          !tipomov = "E"
                                          !Data = Date
                                          !Quantidade = nQuant
                                          !Preco = nPreco
                                          !Total = nTotal
                                          !LOJA = Form1.lojaAtual.Recordset!Codigo
                                          .Update
                                      End With
                                End If
                             End With
                            .MoveNext
                    Wend
                End If
           End With
           ' Em caso de extorno do trocas
           
            With FormaPagtoCheckout.itensadevolver.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                   While Not .EOF
                              nQuantMov = !Quantidade
                              nCodprodMov = !CodProd
                              nCodprod = !CodProd
                              cDescricao = !descricao
                              nQuant = !Quantidade
                              nPreco = !Preco
                              nTotal = !Total
                              cCodCor = !codcor
                              CCodTam = !codtam
                              cNomeCor = !nomecor
                              cUnidade = !Unidade
                              FormaPagtoCheckout.tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                              FormaPagtoCheckout.tabeladegrades.Refresh
                              With FormaPagtoCheckout.tabeladegrades.Recordset
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      If IsNull(!estoqueinicial) = True Then
                                        !estoqueinicial = -nQuantMov
                                      Else
                                         !estoqueinicial = !estoqueinicial - nQuantMov
                                     End If
                                      .Update
                                      
                                      Atendimento_BaixaEstoque_Filial CDbl(nCodprod), CCur(nQuant), "S", nFilialNota, Form1.lojaAtual.Recordset!Codigo
                                      
                                      With FormaPagtoCheckout.itensmoviestoque.Recordset
                                          .AddNew
                                          !ChaveUnica = GerarNovoCodigoTabela(dadosorc.ConnectionString, "itensmovestoque")
                                          !Codigo = nCodigoMovEstorno
                                          !CodProd = nCodprod
                                          !descricao = cDescricao
                                          !codmov = "14"
                                          !nomemov = "Estorno de Troca"
                                          !tipomov = "S"
                                          !Data = Date
                                          !Quantidade = nQuant
                                          !Preco = nPreco
                                          !Total = nTotal
                                          !LOJA = Form1.lojaAtual.Recordset!Codigo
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
           FechaConexaoUniversal , True
           
           FormaPagtoCheckout.DATA8.RecordSource = "select titulo,LOJA from areceber where titulo='" & DatPrimaryRS.Recordset!Codigo & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
           FormaPagtoCheckout.DATA8.Refresh
           With FormaPagtoCheckout.DATA8.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           FormaPagtoCheckout.data6.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & DatPrimaryRS.Recordset!Codigo & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
           FormaPagtoCheckout.data6.Refresh
           With FormaPagtoCheckout.data6.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           FormaPagtoCheckout.CHEQUES.RecordSource = "select numero,LOJA from cheques where numero='" & DatPrimaryRS.Recordset!Codigo & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           FormaPagtoCheckout.CHEQUES.Refresh
           With FormaPagtoCheckout.CHEQUES.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
          
           FormaPagtoCheckout.dadoscartao.RecordSource = "select DOC,LOJA FROM VENDASCARTAO WHERE DOC='" & DatPrimaryRS.Recordset!Codigo & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           FormaPagtoCheckout.dadoscartao.Refresh
           With FormaPagtoCheckout.dadoscartao.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           DatPrimaryRS.Recordset.Delete
      
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
  Else
    MsgBox "Informação digitada não foi encontrada", vbInformation
  End If
  DatPrimaryRS.RecordSource = "select * from dadosorc where codigo=null"
  DatPrimaryRS.Refresh
  MsgBox "Nota Extornada com Sucesso", vbInformation
  

   
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub


Function NomeUsuario(nCodigoUsuario As Integer) As String
On Error GoTo skdjskdj


adoConsulta.RecordSource = "select nome from usuario where codigo=" & nCodigoUsuario
adoConsulta.Refresh

If adoConsulta.Recordset.RecordCount > 0 Then NomeUsuario = adoConsulta.Recordset!nome

Exit Function
skdjskdj:
MsgBox Err.Description

End Function
 


Function AcionaGP_ModoADm() As Boolean
On Error GoTo dkfjdkfj
   If bSituacaoTransacaoTef = 2 Then
        MsgBox "Não é possivel Acionar a Administração TEF neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "Caso deseje utilizar este recurso, CANCELE A VENDA. !!!!", vbExclamation
        dbgrid3.SetFocus
        SendKeys "{END}"
        Exit Function
   End If
   
   CarregaForm = 1
   EntrandoEmVendaTEF = 1
   BloqueiaCampos (False)
   Me.Enabled = False
   admTEF.Enabled = False
   
   nRet = AcionaAdministracao("CheckOut")
   
   EntrandoEmVendaTEF = 0
   admTEF.Enabled = True
   Me.Enabled = True
   BloqueiaCampos (True)
   admTEF.SetFocus
Exit Function
dkfjdkfj:
MsgBox Err.Description
Resume Next


End Function



Function InicializarUI(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk

If Not InicializarUI_DCVEndedor(nLoja) Then Exit Function

If Not InicializarUI_DCVTabela(RetornaCodigoLojaMatriz) Then Exit Function

InicializarUI = True


Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Function InicializarUI_DCVEndedor(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk


Set dcVendedor.RowSource = dDao.GerarResultSet("select codigo,nome from vendedor where loja=" & nLoja)
dcVendedor.BoundColumn = "codigo"
dcVendedor.ListField = "nome"

InicializarUI_DCVEndedor = True

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Function InicializarUI_DCVTabela(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk

Set dcTbPreco.RowSource = dDao.GerarResultSet("select chaveunica,codigo,descricao from tabeladepreco where loja=" & nLoja)
dcTbPreco.BoundColumn = "codigo"
dcTbPreco.ListField = "descricao"

InicializarUI_DCVTabela = True

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function


Function ConsultarCartaoFidelidade(Optional cForcaConsultarCartao As String) As Collection
On Error GoTo skdjskjk
Dim cCodigoConsultar As String

If Len(Trim(cForcaConsultarCartao)) = 0 Then
    If cRetornoCartaoFidelidade.Count = 0 Then
       cCodigoConsultar = ""
       SetarClienteCartao New Collection
    Else
       cCodigoConsultar = cRetornoCartaoFidelidade("CartaoFidelidade")
    End If
Else
    cCodigoConsultar = cForcaConsultarCartao
End If
Set cRetornoCartaoFidelidade = cCartaoDinnamuS.ConsultarCliente(Form1.lojaAtual.Recordset!Codigo, CodUsuario, vTipoUsuario, IIf(IsNull(Form1.lojaAtual.Recordset!nomecartaofidelidade), "CARTÃO FIDELIDADE", Form1.lojaAtual.Recordset!nomecartaofidelidade), cCodigoConsultar)

Set ConsultarCartaoFidelidade = cRetornoCartaoFidelidade

Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Function TratarRetornoCartaoFidelidade(clDadosRetorno As Collection) As Boolean
On Error GoTo skdjskjk


If clDadosRetorno.Count > 0 Then
    txCodCliente = clDadosRetorno("Codigo")
    dcCliente = clDadosRetorno("Nome")
    
    If dadosorc.Recordset.AbsolutePosition > 0 Then
        dadosorc.Recordset.Fields("codcliente").Value = txCodCliente
        dadosorc.Recordset.Fields("cliente").Value = dcCliente
        dadosorc.Recordset.UpdateBatch adAffectAllChapters
    End If
Else
    If dadosorc.Recordset.AbsolutePosition > 0 Then
        dadosorc.Recordset.Fields("codcliente").Value = "0"
        dadosorc.Recordset.Fields("cliente").Value = "** Consumidor **"
        dadosorc.Recordset.UpdateBatch adAffectAllChapters
    End If

End If
'clRetornoCartaoFidelidade.Add "Resgate", "Tipo"
'clRetornoCartaoFidelidade.Add cCliente.codigo, "Codigo"
'clRetornoCartaoFidelidade.Add cCliente.CartaoFidelidade, "CartaoFidelidade"
'clRetornoCartaoFidelidade.Add CCur(txtValorResgate), "ValorResgate"

TratarRetornoCartaoFidelidade = True

Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Function SetarClienteCartao(clCliente As Collection) As Boolean
On Error GoTo skfjskjk

Set cRetornoCartaoFidelidade = clCliente

cCartaoDinnamuS.set_clRetornoConsultar cRetornoCartaoFidelidade

Exit Function
skfjskjk:
MsgBox Err.Description
End Function

Function ConsultarCartaoFidelidadePeloCodigo(nCodigoCliente As Long, nCodigoLoja As Integer) As Boolean
On Error GoTo skdjksj
Dim cCartaoFidelidade As String
Dim rstDadosCartao As New ADODB.Recordset

Set rstDadosCartao = dDao.GerarResultSet("select isnull(cartaofidelidade,'') cartaofidelidade from clientes where codigo=" & nCodigoCliente & " and loja=" & nCodigoLoja)
With rstDadosCartao
     If .RecordCount > 0 Then
        cCartaoFidelidade = .Fields("cartaofidelidade").Value
     End If
End With

If Len(Trim(cCartaoFidelidade)) > 0 Then
    TratarRetornoCartaoFidelidade ConsultarCartaoFidelidade(cCartaoFidelidade)
End If

ConsultarCartaoFidelidadePeloCodigo = True

Exit Function
skdjksj:
MsgBox Err.Description
End Function

Function RealizarConsultaCartaoFidelidade()
On Error GoTo skdjskj

Exit Function
    If csRetornoCartaoFidelidade.Count > 0 Then
        If cRetornoCartaoFidelidade("Codigo") <> txCodCliente Then
           If txCodCliente = "0" Then
              SetarClienteCartao New Collection
           Else
              ConsultarCartaoFidelidadePeloCodigo txCodCliente, Form1.lojaAtual.Recordset!Codigo
           End If
        End If
    Else
        ConsultarCartaoFidelidadePeloCodigo txCodCliente, Form1.lojaAtual.Recordset!Codigo
    End If
    
    
Exit Function
skdjskj:
MsgBox Err.Description


End Function


Function CapturarPrecoAvulso() As Currency
On Error GoTo dsdjsk
 
 Dim clRetorno As New Collection
 Dim nValorCapturado As Currency
 Set cCapturarPrecoAvulso = New Metodos_Aux.CapturaValores
 
 cCapturarPrecoAvulso.Iniciar "Informe o Preço do Produto", Me.Height / 2, Me.Width / 2
 
 cCapturarPrecoAvulso.AddCampo "Valor do Produto:", "", "##,##0.00", 0, eValor
 
 Set clRetorno = cCapturarPrecoAvulso.Exibir()
 
 If clRetorno.Count > 0 Then
    nValorCapturado = clRetorno(1)
 End If
 
 CapturarPrecoAvulso = nValorCapturado
 
 Exit Function
dsdjsk:
 MsgBox Err.Description
End Function


Function ImprimirItemCupomSweda(ByVal cCodigoProd, ByVal CNOME As String, ByVal nQt As String, ByVal nPreco As String, ByVal nAliquota, ByVal bFracionado, cSituacaoTributaria As String) As Boolean
On Error GoTo DKFJDKJ

Dim nRetornoVerificacao  As Integer
Dim nRetCancelamento As Integer

If itensorc.Recordset.RecordCount = 0 Then
   'If VerSeAImpressoraSweedaEstaLigada Then

      If Not bAbrirPortaSweda Then
          
         ECF_AbrePortaSerial

         bAbrirPortaSweda = True
      End If
      StatusRel = "  "
      
      nRet = ECF_StatusCupomFiscal(StatusRel)
      
      nRetornoVerificacao = Val(Left(StatusRel, 1))
      If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
          'nRetCancelamento = ECF_CancelaCupomMFD("", "", "")
      End If
       If bFracionado Then
        iRetorno = ECF_ProgramaArredondamento()
      Else
        iRetorno = ECF_ProgramaTruncamento()
      End If
      iRetorno = ECF_AbreCupom("")
   'Else
   '   ImprimirItemCupomSweda = False
   '   Exit Function
   'End If
End If

'If VerSeAImpressoraSweedaEstaLigada Then
   nPreco = Replace(Format(nPreco, "0.00"), ".", ",")
   'nQt = IIf(bFracionado, Format(nQt, "####0.000"), nQt)
   cFracionado = IIf(bFracionado, "F", "I")
   'nPreco = FormatarNumero(nPreco)
   If Trim(cSituacaoTributaria) = "1" Then
      If nAliquota > 0 Then
         nAliquota = Replace(Replace(CStr(Format(nAliquota, "0.00")), ".", ""), ",", "")
      Else
         nAliquota = "Ta"
      End If
   Else
       If Trim(cSituacaoTributaria) = "2" Then
          nAliquota = "II"
       ElseIf Trim(cSituacaoTributaria) = "3" Then
               nAliquota = "NN"
       ElseIf Trim(cSituacaoTributaria) = "4" Then
               nAliquota = "FF"
       End If
   End If
   'If bFracionado Then
   '   nRet = ECF_VendeItemTresDecimais(cCodigoProd, CNOME, nAliquota, nQt, nPreco, "$", "0")
   'Else
     nQt = IIf(bFracionado, Replace(Replace(Format(nQt, "####0.000"), ",", ""), ".", ""), nQt)
     nRet = ECF_VendeItem(cCodigoProd, CNOME, nAliquota, cFracionado, nQt, 2, nPreco, "$", "0")
   'End If
'Else
 '  ImprimirItemCupomSweda = False
 '  Exit Function
'End If

ImprimirItemCupomSweda = True

Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function




Function PegarPreco(nIG_ChaveUnica As Long, nCodigoTabela As Integer) As Currency
On Error GoTo kfjdkjsk

Dim nPreco As Currency
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select itenstabelapreco.precovenda from itenstabelapreco inner join tabeladepreco on tabeladepreco.chaveunica=itenstabelapreco.codigo  where itenstabelapreco.codigoproduto=" & nIG_ChaveUnica & " and tabeladepreco.codigo=" & nCodigoTabela)
With rstTmp
    If .RecordCount > 0 Then
       nPreco = .Fields("precovenda").Value
    End If
End With

PegarPreco = nPreco

Exit Function
kfjdkjsk:
MsgBox Err.Description
End Function

Function CheckOut_RecarregarNotaInterrompida(clDadosNota As Collection) As Boolean
On Error GoTo sdkjdkj

Dim nCodigoNota As Long, cTipoNota As String
Dim rstItens As ADODB.Recordset

nCodigoNota = clDadosNota("Nota")

cTipoNota = clDadosNota("TipoNota")

Set rstItens = dDao.GerarResultSet("select codprod ref, quantidade, preco from itensorc where codigo=" & nCodigoNota & " order by idunico")

bNotaInterrompida = True

With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              CodProd = .Fields("ref").Value
              qtd = .Fields("quantidade").Value
              Preco = .Fields("Preco").Value
              CodProd_KeyPress 13
              .MoveNext
        Wend
     End If
End With
If cTipoNota = "0" Then
  Image2.Visible = True
ElseIf cTipoNota = "1" Then
     Command5.Caption = "-"
ElseIf cTipoNota = "2" Then
    Command5.Caption = "+"
End If

itensorc.RecordSource = "select * from itensorc where codigo=" & nCodigoNota
itensorc.Refresh


bNotaInterrompida = False

CheckOut_RecarregarNotaInterrompida = True

Exit Function
sdkjdkj:
MsgBox Err.Description
End Function


