VERSION 5.00
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form off_CheckOut 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Check-Out DinnamuS"
   ClientHeight    =   8970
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
   ForeColor       =   &H00000000&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   8970
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataListLib.DataCombo ITENSCANCELADO 
      Bindings        =   "CheckOut_off.frx":0000
      Height          =   375
      Left            =   1605
      TabIndex        =   24
      Top             =   1815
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
      Height          =   1380
      Left            =   -15
      TabIndex        =   39
      Top             =   4455
      Visible         =   0   'False
      Width           =   12015
      Begin VB.Frame Frame4 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1125
         Left            =   2130
         TabIndex        =   46
         Top             =   345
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
            Picture         =   "CheckOut_off.frx":0017
            Style           =   1  'Graphical
            TabIndex        =   66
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
            Picture         =   "CheckOut_off.frx":08E5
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
            Index           =   7
            Left            =   120
            Picture         =   "CheckOut_off.frx":3A4D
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
            Index           =   5
            Left            =   1560
            Picture         =   "CheckOut_off.frx":6D58
            Style           =   1  'Graphical
            TabIndex        =   48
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
            Picture         =   "CheckOut_off.frx":A083
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   120
            Width           =   1200
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   4080
         TabIndex        =   59
         Top             =   360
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
            Picture         =   "CheckOut_off.frx":D0F2
            Style           =   1  'Graphical
            TabIndex        =   62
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
            Picture         =   "CheckOut_off.frx":1044E
            Style           =   1  'Graphical
            TabIndex        =   61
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
            Picture         =   "CheckOut_off.frx":1350C
            Style           =   1  'Graphical
            TabIndex        =   60
            Top             =   120
            Width           =   1200
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   3960
         TabIndex        =   40
         Top             =   360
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
            Picture         =   "CheckOut_off.frx":1674A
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
            Index           =   2
            Left            =   1680
            Picture         =   "CheckOut_off.frx":19808
            Style           =   1  'Graphical
            TabIndex        =   42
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
            Picture         =   "CheckOut_off.frx":1CD14
            Style           =   1  'Graphical
            TabIndex        =   41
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
            Picture         =   "CheckOut_off.frx":1FE14
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   3240
         TabIndex        =   51
         Top             =   360
         Visible         =   0   'False
         Width           =   5895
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
            Left            =   4440
            Picture         =   "CheckOut_off.frx":2293D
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
            Index           =   9
            Left            =   1560
            Picture         =   "CheckOut_off.frx":25A42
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
            Index           =   8
            Left            =   120
            Picture         =   "CheckOut_off.frx":28D17
            Style           =   1  'Graphical
            TabIndex        =   53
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
            Picture         =   "CheckOut_off.frx":2C092
            Style           =   1  'Graphical
            TabIndex        =   52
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
         TabIndex        =   45
         Top             =   0
         Width           =   3135
      End
      Begin VB.Image Image5 
         Height          =   300
         Left            =   15
         Picture         =   "CheckOut_off.frx":2F3BC
         Stretch         =   -1  'True
         Top             =   0
         Width           =   12225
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
      ItemData        =   "CheckOut_off.frx":31252
      Left            =   1245
      List            =   "CheckOut_off.frx":31254
      TabIndex        =   31
      Top             =   7410
      Width           =   9825
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Caption         =   "Frame7"
      Height          =   510
      Left            =   675
      TabIndex        =   64
      Top             =   8145
      Width           =   345
      Begin VB.Image Image2 
         Appearance      =   0  'Flat
         Height          =   240
         Left            =   45
         Picture         =   "CheckOut_off.frx":31256
         Stretch         =   -1  'True
         Top             =   180
         Visible         =   0   'False
         Width           =   225
      End
   End
   Begin VB.Frame FrImpressora 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   480
      TabIndex        =   23
      Top             =   7770
      Width           =   11115
      Begin DevPowerFlatBttn.FlatBttn BTCaixa 
         Height          =   315
         Left            =   7575
         TabIndex        =   35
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
         TabIndex        =   36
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
         TabIndex        =   37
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
         TabIndex        =   38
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
         TabIndex        =   69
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
         TabIndex        =   34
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
         TabIndex        =   33
         Top             =   450
         Width           =   2205
      End
      Begin VB.Image Image4 
         Height          =   945
         Left            =   -30
         Picture         =   "CheckOut_off.frx":32F50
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
      TabIndex        =   32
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
      Left            =   60
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   2175
      Width           =   11850
   End
   Begin DevPowerFlatBttn.FlatBttn Command1 
      Height          =   315
      Left            =   6000
      TabIndex        =   25
      Top             =   1845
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
      Left            =   10800
      TabIndex        =   22
      Top             =   585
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
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Height          =   585
      Left            =   0
      TabIndex        =   15
      Top             =   900
      Width           =   11985
      Begin VB.CommandButton cmdTbPreco 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Tb.Preço"
         Height          =   270
         Left            =   6645
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   -30
         Width           =   1275
      End
      Begin VB.CommandButton cmdVendedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Vendedor"
         Height          =   270
         Left            =   4440
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   -30
         Width           =   1275
      End
      Begin VB.TextBox dcCliente 
         BackColor       =   &H00FFFFFF&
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
         Height          =   360
         Left            =   9225
         TabIndex        =   57
         Top             =   225
         Width           =   2670
      End
      Begin VB.TextBox txCodCliente 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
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
         Height          =   360
         Left            =   8745
         TabIndex        =   56
         Top             =   225
         Width           =   465
      End
      Begin MSDataListLib.DataCombo dcVendedor 
         Height          =   315
         Left            =   4440
         TabIndex        =   67
         Top             =   240
         Width           =   2190
         _ExtentX        =   3863
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcTbPreco 
         Height          =   315
         Left            =   6660
         TabIndex        =   71
         Top             =   240
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Caixa:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2775
         TabIndex        =   76
         Top             =   0
         Width           =   660
      End
      Begin VB.Label lblCaixa 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2775
         TabIndex        =   75
         Top             =   240
         Width           =   1635
      End
      Begin VB.Image Alerta 
         Height          =   240
         Left            =   11655
         Picture         =   "CheckOut_off.frx":38A23
         Top             =   45
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label blCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente (F9):           - "
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   8685
         TabIndex        =   58
         Top             =   0
         Width           =   2220
      End
      Begin VB.Label Operador 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   300
         Left            =   1290
         TabIndex        =   19
         Top             =   240
         Width           =   1470
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Operador:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1290
         TabIndex        =   18
         Top             =   -15
         Width           =   1065
      End
      Begin VB.Label NumeroVenda 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   150
         TabIndex        =   17
         Top             =   240
         Width           =   1125
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Venda :"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   16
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
      Left            =   60
      TabIndex        =   0
      Top             =   1815
      Width           =   1530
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
      Height          =   840
      Left            =   2280
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   3300
      Width           =   1455
   End
   Begin MSMask.MaskEdBox Preco 
      Height          =   840
      Left            =   90
      TabIndex        =   3
      Top             =   3300
      Width           =   2115
      _ExtentX        =   3731
      _ExtentY        =   1482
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
      Height          =   840
      Left            =   3840
      TabIndex        =   7
      Top             =   3300
      Width           =   2715
      _ExtentX        =   4789
      _ExtentY        =   1482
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
      Height          =   840
      Left            =   6780
      TabIndex        =   10
      Top             =   3285
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   1482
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
   Begin MSMask.MaskEdBox DataExt 
      DragMode        =   1  'Automatic
      Height          =   255
      Left            =   7200
      TabIndex        =   20
      Top             =   585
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
   Begin VB.Timer tempo_caixa 
      Interval        =   1000
      Left            =   -240
      Top             =   4800
   End
   Begin DevPowerFlatBttn.FlatBttn Command6 
      Height          =   315
      Left            =   6990
      TabIndex        =   26
      Top             =   1845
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
      Left            =   8205
      TabIndex        =   27
      Top             =   1845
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
      Left            =   10770
      TabIndex        =   28
      Top             =   1830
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
      Left            =   11640
      TabIndex        =   29
      Top             =   1830
      Width           =   255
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
      Bindings        =   "CheckOut_off.frx":3A71D
      Height          =   360
      Left            =   1695
      TabIndex        =   30
      Top             =   2430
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
      Left            =   1515
      TabIndex        =   12
      Top             =   1815
      Width           =   10360
      Begin VB.OptionButton consultar 
         BackColor       =   &H00000000&
         Caption         =   "&Consultar"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   14
         Top             =   60
         Width           =   1455
      End
      Begin VB.OptionButton vender 
         BackColor       =   &H00000000&
         Caption         =   "&Vender"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   105
         TabIndex        =   13
         Top             =   60
         Value           =   -1  'True
         Width           =   1455
      End
      Begin DevPowerFlatBttn.FlatBttn Command3 
         Height          =   315
         Left            =   8160
         TabIndex        =   63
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
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&p"
      Height          =   240
      Left            =   2010
      TabIndex        =   65
      Top             =   8055
      Width           =   225
   End
   Begin VB.Label txtModo 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   180
      Left            =   135
      TabIndex        =   74
      Top             =   690
      Width           =   945
   End
   Begin VB.Label Label10 
      BackColor       =   &H00000000&
      Caption         =   "Label10"
      Height          =   1245
      Left            =   -15
      TabIndex        =   73
      Top             =   7710
      Width           =   12030
   End
   Begin VB.Label empresa1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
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
      Left            =   3825
      TabIndex        =   21
      Top             =   150
      Width           =   8130
   End
   Begin VB.Label Label9 
      BackColor       =   &H00000000&
      Caption         =   "Label9"
      Height          =   900
      Left            =   3615
      TabIndex        =   72
      Top             =   0
      Width           =   8385
   End
   Begin VB.Image Image3 
      Height          =   960
      Left            =   0
      Picture         =   "CheckOut_off.frx":3A734
      Stretch         =   -1  'True
      Top             =   -60
      Width           =   3615
   End
   Begin VB.Image Image1 
      Height          =   240
      Left            =   780
      Picture         =   "CheckOut_off.frx":40908
      Top             =   7785
      Visible         =   0   'False
      Width           =   240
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
      Left            =   3870
      TabIndex        =   8
      Top             =   2820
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
      Left            =   8925
      TabIndex        =   9
      Top             =   2805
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
      Left            =   2520
      TabIndex        =   6
      Top             =   2835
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
      Left            =   150
      TabIndex        =   4
      Top             =   2820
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
      Left            =   75
      TabIndex        =   2
      Top             =   1470
      Width           =   2010
   End
End
Attribute VB_Name = "off_CheckOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoUsuario As Integer
Public cNomeOperadorCaixa As String
Public nCodigoCaixa As Integer
Public nLoja As Integer
Public nTabelaPreco As Integer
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
        If BTVendas.Checked = False Then
            BTVendas.Checked = True
            BTVendas_Click
        Else
            BTVendas.Checked = False
            BTVendas_Click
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
                    
          'TratarRetornoCartaoFidelidade ConsultarCartaoFidelidade()
          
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
            'Command5_Click
        End If
    ElseIf KeyCode = 109 Then
        If Command5.Caption = "-" Then
            'Command5_Click
        End If
    End If


Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CodProd_KeyPress(KeyAscii As Integer)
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
       'Command1_Click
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
      'cCodigoPLU = TratarCodigoEANBalanca(CodProd)
      'Produtos.RecordSource = "select cadproduto.chaveunica, cadproduto.Codigo, cadproduto.ref, isnull(cadproduto.produtousaqtetiquetabalanca,0) produtousaqt, itensgradeproduto.codbarraint from itensgradeproduto inner join cadproduto on cadproduto.chaveunica=itensgradeproduto.codigo where cadproduto.loja=" & Form1.lojaAtual.Recordset!codigo & " and (CASE WHEN LEN(LTRIM(RTRIM(ISNULL(cadproduto.ref,''))))=0 THEN cadproduto.codigo else cadproduto.ref end)  =" & cCodigoPLU
      'Produtos.Refresh
      'With Produtos.Recordset
      '     If .RecordCount > 0 Then 'e codigo da balanca
      '        Dim clDadosProdutoBalanca As New Collection
      '        Set clDadosProdutoBalanca = Tratar_QT_ou_Valor_EANBalanca(CodProd, !produtousaqt)
      '
      ''        If clDadosProdutoBalanca(1) = "Peso" Or clDadosProdutoBalanca(1) = "Quantidade" Then
      '           nQtPesoBalanca = CCur(clDadosProdutoBalanca(2))
      '           nValorBalanca = 0
      '        ElseIf clDadosProdutoBalanca(1) = "Valor" Then
      '           nQtPesoBalanca = 0
      '           nValorBalanca = clDadosProdutoBalanca(2)
      '
      '        Else
      '
      '        End If
      '
      '
      '        cSalvaCodBarra = CodProd
      '
      '        CodProd = Produtos.Recordset!codigo
      '        GoTo ConsultaPelaBalanca:
      '     End If
      'End With
   End If
    
   If Len(Trim(CodProd)) = 0 And CCur(IIf(Len(Trim(Total)) = 0, 0, Total)) > 0 And Not bVendaFinalizada Then
        
       'BloqueiaCampos False
       'DoEvents
       'nRet = FormaDePagamento()
       'BloqueiaCampos True
       'Exit Sub
   End If
   
   If Trim(CodProd) Like "*#*" Then
      Dim pProduto As New Produto
      Set pProduto = Checkout_LocalizarProduto(CodProd, nLoja, dcTbPreco.BoundText, True)
      
   End If
   
End If
Exit Sub
gsdahsgd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo SDJSKJK

If Not InicializarUI(nLoja) Then
   MsgBox "Não foi possivel inicializar a UI", vbExclamation
   Unload Me
   End
End If


Exit Sub
SDJSKJK:
MsgBox Err.Description

End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    vCodTime = 0
    Atalhos KeyCode, Shift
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
    'NovaVenda
ElseIf Index = 2 Then
    'ApagarVenda
ElseIf Index = 3 Then
    If MsgBox("Você deseja sair do módulo de Check-Out ?", vbInformation + vbYesNo, "DinnamuS - Vendas") = vbYes Then
        If List1.ListCount > 2 Then
           If MsgBox("Existem uma nota em aberto. Caso voce feche o CHECKOUT , ela sera cancelada. " & vbCrLf & "Deseja Confirma esta operação ?", vbYesNo + vbExclamation, "DinnamuS") = vbYes Then
              'ApagarVenda
              If List1.ListCount <= 2 Then
                'Unload caixalivre
                Unload Me
                End
              End If
           Else
              Exit Sub
           End If
        Else
            Unload Me
            End
        End If
    End If
ElseIf Index = 4 Then
    If List1.ListCount > 2 Then
        MsgBox "Existe uma nota Aberta. Termine esta operação de venda para se poder Trocar de Usuário.", vbInformation, "Automação - DinnamuS"
    Else
        'vTroca_Usuario = False
        'LiberarComSenha.vTrocaUsuario = "S"
        'Me.Enabled = False
        'LiberarComSenha.Label3 = "Troca de Usuário"
        'LiberarComSenha.lbMensagem = "Informe a sigla e senha de um usuário para efetuar a Troca Rápida."
        'LiberarComSenha.lbMensagem.Visible = True
        'LiberarComSenha.Show 1
        'Me.Enabled = True
        'If vTroca_Usuario = True Then
        '    BloqueiaCampos (True)
        '
        '    MensagemTEF.TITULO = "Automação DinnamuS"
        '    MensagemTEF.mensagem = "Efetuando a troca de Usuário. " + vbCr + vbLf + "Aguarde alguns segundos."
        '    MensagemTEF.duracao = 4
        '    MensagemTEF.VIP = "S"
        '    Me.Enabled = False
        '    MensagemTEF.Show 1
        '    Me.Enabled = True
        '    CarregaForm = 0
        '    Form_Activate
        'End If
    End If
    CodProd.SetFocus
    
ElseIf Index = 5 Then
    
    'Me.Enabled = False
    'caixa.Show 1
    'Me.Enabled = True
    'CodProd.SetFocus

ElseIf Index = 6 Then
   
    'nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota")
    'If Val(nRet) <= 0 Then
    '    ConsultaOrc.opcao.Text = "CK"
    '    ConsultaOrc.Show 1
    '    If Len(Trim(codorc)) > 0 Then
    '        nRet = Val(codorc)
    '    End If
    'End If
    'If Val(nRet) > 0 Then
    '    If MsgBox("Deseja reimprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão DA NOTA") = vbYes Then
    '       ImprimeOrcamentoModoTexto (CDbl(nRet))
    '    End If
    'End If
    CodProd.SetFocus
    
ElseIf Index = 7 Then
    
    'Me.Enabled = False
    'estorno_Click
    'Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 8 Then
    
    'CarregaForm = 0
    'Me.Enabled = False
    'abrircaixa.Show 1
    'If Len(Trim(CODCAIXA)) > 0 And CODCAIXA <> 0 Then
    '    BloqueiaCampos (False)
    '    LiberarComSenha.Carrega_Informacoes_ECF (CodOperadorCaixa)
    'End If
    'Me.Enabled = True
    CodProd.SetFocus
    
ElseIf Index = 9 Then
    
    'Form1.LeituraX
    'Me.Caption = "CheckOut"
    CodProd.SetFocus

ElseIf Index = 10 Then
    
    'Form1.reducaoZ
    'Me.Caption = "CheckOut"
    CodProd.SetFocus

ElseIf Index = 11 Then
    
    'Me.Enabled = False
    'ConsultaCaixa.Show 1
    'Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 12 Then

    'If Trim(txCodCliente.Text) <> "0" And Len(Trim(txCodCliente.Text)) > 0 And Trim(dcCliente.Text) <> "** Consumidor **" And Len(Trim(dcCliente.Text)) > 0 Then
    '    adoConsulta.RecordSource = "select * from areceber where codcliente=" & txCodCliente.Text & " and loja=" & Form1.lojaAtual.Recordset!codigo & " and situacao <>'Q'"
    '    adoConsulta.Refresh
    '    If adoConsulta.Recordset.RecordCount > 0 Then
    '        Cliente.RecordSource = "select * from clientes where codigo=" & txCodCliente & " and loja=" & Form1.lojaAtual.Recordset!codigo
    '        Cliente.Refresh
    '        ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(Cliente.Recordset!salarioatual), 0, Cliente.Recordset!salarioatual)
    '        ConsultaDuplicatas.txtFields(2).Text = txCodCliente.Text
    '        ConsultaDuplicatas.nome = dcCliente.Text
    '        Me.Enabled = False
    '        ConsultaDuplicatas.Show 1
    '        Me.Enabled = True
    '    Else
    '        MsgBox "O Cliente não possui conta em aberto.", vbInformation, "Automação DinnamuS"
    '    End If
    'Else
    '    MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
    'End If
    CodProd.SetFocus


ElseIf Index = 13 Then
    
    'Me.Enabled = False
    'PagarDoc.nFilial = nFilial
    'PagarDoc.cControleCaixa = vCodigoControleCX
    'PagarDoc.nCodigoOpCaixa = CodOperadorCaixa
    'PagarDoc.nCodigoObjetoCaixa = cCodCaixa
    'PagarDoc.Show 1
    'Me.Enabled = True
    CodProd.SetFocus

ElseIf Index = 14 Then
    
    'If Len(Trim(dcCliente.Text)) > 0 And Trim(dcCliente.Text) <> "** Consumidor **" Then
    '    If Len(Trim(txCodCliente.Text)) > 0 And Trim(txCodCliente.Text) <> 0 Then
    '        frmDetalhesClientes.vNomeCliente = dcCliente.Text
    '        frmDetalhesClientes.vCodCliente = txCodCliente.Text
    '        Me.Enabled = False
    '        frmDetalhesClientes.Show 1
    '        Me.Enabled = True
    '    Else
    '        MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
    '    End If
    'Else
    '    MsgBox "Escolha um Cliente para para poder realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
    'End If
    
    CodProd.SetFocus

End If

Exit Sub
dskhfdjh:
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

Function InicializarUI(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk

If Not InicializarUI_DCVEndedor(nLoja) Then Exit Function

If Not InicializarUI_DCVTabela(nLoja) Then Exit Function

If CheckOut_Off_ModoTrabalho Then
   txtModo = "OFF-LINE"
Else
   txtModo = "ON-LINE"
End If

If Not UI_SetarCombos() Then Exit Function

If Not UI_CarregarDadosCliente(nLoja) Then Exit Function

InicializarUI = True


Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Function UI_CarregarDadosCliente(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjskjdk
Dim rstTmpLoja As New ADODB.Recordset
Dim nCodigoClientePadrao As Integer
Dim cNomeClientePadrao As String
Set rstTmpLoja = Checkout_CarregarDadosLoja(nCodigoLoja)
With rstTmpLoja
     If .AbsolutePosition > 0 Then
        If Not IsNull(!ClientePadrao) Then
            Dim rstDadosCliente As New ADODB.Recordset
            Set rstDadosCliente = Checkout_CarregarDadosCliente(nCodigoLoja, !ClientePadrao)
            With rstDadosCliente
                 If .RecordCount > 0 Then
                     nCodigoClientePadrao = !codigo
                     cNomeClientePadrao = !nome
                 End If
            End With
        End If
     End If
     If nCodigoClientePadrao > 0 Then
        txCodCliente = nCodigoClientePadrao
        dcCliente = cNomeClientePadrao
     Else
        txCodCliente = "0"
        dcCliente = "** Consumidor **"
     End If
     
     UI_CarregarDadosCliente = True
End With
Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Function InicializarUI_DCVEndedor(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk


Set dcVendedor.RowSource = Checkout_Off_GerarResultSet("select codigo,nome from vendedor where loja=" & nLoja)
dcVendedor.BoundColumn = "codigo"
dcVendedor.ListField = "nome"

InicializarUI_DCVEndedor = True

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Function InicializarUI_DCVTabela(nLoja As Integer) As Boolean
On Error GoTo skdjskjdk

Set dcTbPreco.RowSource = Checkout_Off_GerarResultSet("select chaveunica,codigo,descricao from tabeladepreco where loja=" & nLoja)
dcTbPreco.BoundColumn = "codigo"
dcTbPreco.ListField = "descricao"

InicializarUI_DCVTabela = True

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Function UI_SetarCombos() As Boolean
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dcTbPreco.RowSource

With rstTmp
     If .RecordCount > 0 Then
        dcTbPreco.BoundText = .Fields("Codigo").Value
     Else
        Exit Function
     End If
End With

UI_SetarCombos = True



Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Function VerificarSeOperadorPossueCaixaAberto(nCodigoUsuarioAtual As Integer, nLojaAtual As Integer) As Boolean
On Error GoTo skdjskjdk

Dim rstDadosCaixa As New ADODB.Recordset

Set rstDadosCaixa = Checkout_CarregarDadosCaixa(nLojaAtual, , nCodigoUsuarioAtual)

With rstDadosCaixa
     If .RecordCount > 0 Then
        VerificarSeOperadorPossueCaixaAberto = True
     End If
End With

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

