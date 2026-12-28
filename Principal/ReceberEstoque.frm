VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form ReceberEstoqueMatriz 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receber Transferência de Estoque"
   ClientHeight    =   5865
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11640
   Icon            =   "ReceberEstoque.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   11640
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin TabDlg.SSTab SSTab1 
      Height          =   5625
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   9922
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   14544110
      TabCaption(0)   =   "Arquivos de Dados"
      TabPicture(0)   =   "ReceberEstoque.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "produtos"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "grade"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "subgrupos"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cores"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "tabgrade"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "dadosmovest"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "File1"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "itenstabpreco"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "ITENSMOVREC"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "DADOSREC"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "grupos"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "ItensGrade"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Frame1"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Frame2"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "FlatBttn1"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Frame8"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Command2"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Command3"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Command4"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Command5"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "status_processo"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Command6"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).ControlCount=   22
      TabCaption(1)   =   "Verificação das Transferências"
      TabPicture(1)   =   "ReceberEstoque.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "btReceberTransf"
      Tab(1).Control(1)=   "TransfVerificar"
      Tab(1).Control(2)=   "Command1"
      Tab(1).Control(3)=   "Frame3"
      Tab(1).Control(4)=   "Label6"
      Tab(1).Control(5)=   "Label5"
      Tab(1).ControlCount=   6
      Begin VB.CommandButton Command6 
         Caption         =   "&Imprimir Comprovante Rec."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Left            =   210
         TabIndex        =   35
         Top             =   4860
         Width           =   3165
      End
      Begin VB.TextBox status_processo 
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1110
         Left            =   6270
         TabIndex        =   34
         Top             =   4350
         Width           =   5025
      End
      Begin VB.CommandButton btReceberTransf 
         BackColor       =   &H00DDECEE&
         Caption         =   "Receber Transferência(s) na Loja >>"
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
         Left            =   -68460
         MaskColor       =   &H00DDECEE&
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   690
         Width           =   4380
      End
      Begin VB.ListBox TransfVerificar 
         Height          =   1230
         ItemData        =   "ReceberEstoque.frx":1D32
         Left            =   -74655
         List            =   "ReceberEstoque.frx":1D34
         TabIndex        =   26
         Top             =   675
         Width           =   5580
      End
      Begin VB.CommandButton Command5 
         Caption         =   "<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3555
         TabIndex        =   23
         Top             =   3825
         Width           =   600
      End
      Begin VB.CommandButton Command4 
         Caption         =   ">"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3555
         TabIndex        =   22
         Top             =   3435
         Width           =   600
      End
      Begin VB.CommandButton Command3 
         Caption         =   "<<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3555
         TabIndex        =   21
         Top             =   3045
         Width           =   600
      End
      Begin VB.CommandButton Command2 
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3570
         TabIndex        =   20
         Top             =   2655
         Width           =   600
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00DDECEE&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1665
         Left            =   4185
         TabIndex        =   18
         Top             =   2610
         Width           =   7095
         Begin VB.ListBox SELECIONADAS 
            Appearance      =   0  'Flat
            BackColor       =   &H00DDECEE&
            Height          =   1200
            ItemData        =   "ReceberEstoque.frx":1D36
            Left            =   60
            List            =   "ReceberEstoque.frx":1D38
            TabIndex        =   24
            Top             =   315
            Width           =   6915
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Transferência(s) SELECIONADA(S)"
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
            Left            =   120
            TabIndex        =   19
            Top             =   15
            Width           =   3285
         End
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H0000FFFF&
         Caption         =   "&Confirma Dados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   -71160
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   6015
         Width           =   1875
      End
      Begin VB.CommandButton FlatBttn1 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Verificar Transf >>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1125
         Left            =   3540
         Picture         =   "ReceberEstoque.frx":1D3A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   4350
         Width           =   2700
      End
      Begin VB.Frame Frame2 
         Caption         =   "Arquivos Localizados na Pasta"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5160
         Left            =   3390
         TabIndex        =   5
         Top             =   435
         Width           =   7965
         Begin VB.Frame Frame5 
            BackColor       =   &H00DDECEE&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1995
            Left            =   4335
            TabIndex        =   10
            Top             =   120
            Width           =   3540
            Begin VB.TextBox codigotransf 
               Height          =   330
               Left            =   1845
               TabIndex        =   13
               Top             =   375
               Width           =   1515
            End
            Begin VB.TextBox status 
               BackColor       =   &H0000FFFF&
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
               Height          =   330
               Left            =   195
               TabIndex        =   12
               Top             =   1470
               Width           =   3150
            End
            Begin VB.TextBox datatransf 
               Height          =   330
               Left            =   1845
               TabIndex        =   11
               Top             =   705
               Width           =   1515
            End
            Begin VB.Label Label1 
               BackColor       =   &H00DDECEE&
               Caption         =   "Transferência Nº "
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
               Left            =   195
               TabIndex        =   17
               Top             =   375
               Width           =   1875
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H00000000&
               Caption         =   "S T A T U S"
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   195
               TabIndex        =   16
               Top             =   1230
               Width           =   3135
            End
            Begin VB.Label Label3 
               BackColor       =   &H00DDECEE&
               Caption         =   "Enviada Dia "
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
               TabIndex        =   15
               Top             =   690
               Width           =   1335
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H0000FFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Situação da Transferência"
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
               Left            =   120
               TabIndex        =   14
               Top             =   30
               Width           =   3285
            End
         End
         Begin VB.FileListBox File2 
            BackColor       =   &H00DDECEE&
            Height          =   1845
            Left            =   135
            Pattern         =   "TRXE*.ZIP"
            TabIndex        =   8
            Top             =   255
            Width           =   4155
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Localização dos Arquivos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4350
         Left            =   210
         TabIndex        =   2
         Top             =   435
         Width           =   3165
         Begin VB.DirListBox Dir1 
            BackColor       =   &H00DDECEE&
            Height          =   3465
            Left            =   150
            TabIndex        =   4
            Top             =   735
            Width           =   2835
         End
         Begin VB.DriveListBox Drive1 
            BackColor       =   &H00DDECEE&
            Height          =   315
            Left            =   150
            TabIndex        =   3
            Top             =   420
            Width           =   2880
         End
         Begin MSAdodcLib.Adodc dadosrec2 
            Height          =   345
            Left            =   720
            Top             =   1830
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
            Connect         =   "FILE NAME=cnxdinnamus.cnx"
            OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
            OLEDBFile       =   "receber.udl"
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   "select * from DADOSRECEBIDOS where codigo=null"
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
      Begin MSAdodcLib.Adodc ItensGrade 
         Height          =   345
         Left            =   1695
         Top             =   3525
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from ItensGradeProduto where codigo=null"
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
      Begin MSAdodcLib.Adodc grupos 
         Height          =   345
         Left            =   1830
         Top             =   2490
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from grupo where codigo=null"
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
      Begin MSAdodcLib.Adodc DADOSREC 
         Height          =   345
         Left            =   1815
         Top             =   2550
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   "receber.udl"
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from DADOSRECEBIDOS where codigo=null"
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
      Begin MSAdodcLib.Adodc ITENSMOVREC 
         Height          =   345
         Left            =   1440
         Top             =   2400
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from ITENSMOVREC where codigo=null"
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
      Begin MSAdodcLib.Adodc itenstabpreco 
         Height          =   345
         Left            =   615
         Top             =   2475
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from itenstabelapreco where codigo= null"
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
      Begin VB.FileListBox File1 
         Height          =   2235
         Left            =   510
         Pattern         =   "*.DIN"
         TabIndex        =   9
         Top             =   1305
         Visible         =   0   'False
         Width           =   2475
      End
      Begin MSAdodcLib.Adodc dadosmovest 
         Height          =   540
         Left            =   675
         Top             =   1215
         Visible         =   0   'False
         Width           =   1965
         _ExtentX        =   3466
         _ExtentY        =   953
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
         RecordSource    =   "select * from dadosmoviestoque WHERE CODIGO = NULL order by codigo"
         Caption         =   "dadosMov"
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
      Begin MSAdodcLib.Adodc tabgrade 
         Height          =   345
         Left            =   1725
         Top             =   2280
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from itenstabgrade where codigo=null"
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
      Begin MSAdodcLib.Adodc cores 
         Height          =   345
         Left            =   1830
         Top             =   2190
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from cores where codigo=null"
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
      Begin MSAdodcLib.Adodc subgrupos 
         Height          =   345
         Left            =   1995
         Top             =   2535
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from subgrupo where codigo=null"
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
      Begin MSAdodcLib.Adodc grade 
         Height          =   345
         Left            =   900
         Top             =   2145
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from grade where codigo=null"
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
      Begin MSAdodcLib.Adodc produtos 
         Height          =   345
         Left            =   2010
         Top             =   2400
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
         Height          =   3615
         Left            =   -74670
         TabIndex        =   27
         Top             =   1875
         Width           =   11025
         Begin VB.CommandButton btConfirmaTrans 
            BackColor       =   &H00DDECEE&
            Caption         =   "Confirmar Informações da Transferência"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   150
            MaskColor       =   &H00DDECEE&
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   2505
            Width           =   6855
         End
         Begin MSDataGridLib.DataGrid gridconfirmacao 
            Bindings        =   "ReceberEstoque.frx":2604
            Height          =   1650
            Left            =   135
            TabIndex        =   28
            Top             =   375
            Width           =   10815
            _ExtentX        =   19076
            _ExtentY        =   2910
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
               DataField       =   "CODIGO"
               Caption         =   "Código"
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
               DataField       =   "DESCRICAO"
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
               DataField       =   "Tamanho"
               Caption         =   "Tam"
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
            BeginProperty Column04 
               DataField       =   "qttransferida"
               Caption         =   "Qtd. Transferida"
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
               DataField       =   "qtrecebida"
               Caption         =   "Qtd Verificada"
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
                  Locked          =   -1  'True
                  ColumnWidth     =   840,189
               EndProperty
               BeginProperty Column01 
                  Locked          =   -1  'True
                  ColumnWidth     =   4770,142
               EndProperty
               BeginProperty Column02 
                  Locked          =   -1  'True
                  ColumnWidth     =   734,74
               EndProperty
               BeginProperty Column03 
                  Locked          =   -1  'True
                  ColumnWidth     =   1409,953
               EndProperty
               BeginProperty Column04 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   1305,071
               EndProperty
               BeginProperty Column05 
                  Alignment       =   2
                  ColumnWidth     =   1080
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid gridPrecos 
            Height          =   1500
            Left            =   7050
            TabIndex        =   33
            Top             =   2025
            Width           =   3900
            _ExtentX        =   6879
            _ExtentY        =   2646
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
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "TABELA"
               Caption         =   "Tabela"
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
               DataField       =   "PRECO"
               Caption         =   "Preço"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#0.00"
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
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  Locked          =   -1  'True
               EndProperty
            EndProperty
         End
         Begin VB.Label TITULOGRIDCONF 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            Caption         =   "ITENS DA TRANSFERÊNCIA"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   135
            TabIndex        =   29
            Top             =   15
            Width           =   10815
         End
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00DDECEE&
         Caption         =   "TRANSFERÊNCIA(s)"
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
         Left            =   -74625
         TabIndex        =   31
         Top             =   420
         Width           =   5550
      End
      Begin VB.Label Label5 
         Height          =   270
         Left            =   -74820
         TabIndex        =   25
         Top             =   630
         Width           =   1215
      End
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn2 
      Height          =   270
      Left            =   4800
      TabIndex        =   0
      Top             =   4395
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   476
      AutoSize        =   0   'False
      Caption         =   "&Fechar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   1
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
   End
   Begin MSAdodcLib.Adodc tabelaativa 
      Height          =   345
      Left            =   8385
      Top             =   2925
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from tabeladepreco"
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
   Begin MSAdodcLib.Adodc itensmovest 
      Height          =   540
      Left            =   2790
      Top             =   3165
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   953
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
      RecordSource    =   "select * from itensmovestoque where codigo=null"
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
   Begin MSAdodcLib.Adodc adoGeral 
      Height          =   345
      Left            =   8565
      Top             =   5325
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from tabeladepreco"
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
Attribute VB_Name = "ReceberEstoqueMatriz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'|#|YNTSAU|#|0|#||#||#|40|#|0|#||#|N|#|DESENVOLVEDOR|#||#|PARAIBANA - MATRIZ|#|1|#|Gerente|#|ReceberEstoqueMatriz@.\TRXE_AUTO|#|0
Public PastaAutomatica As String
Private fGestorSpid As New FUNCOES_EXTRAS.BloquearSPID
Private dDaoDinnamus As New DAO_DinnamuS.conexao
Public bAtualizaTabelaDePrecoProdutosExistentes As Boolean
Public nLojaAtual_Transferencias As Integer
Public nFilial_Transferencias As Integer
Dim bIngnora As Boolean
Sub RemoveTodos()
On Error GoTo kdjdksjk

 
         SELECIONADAS.Clear
 

Exit Sub
kdjdksjk:
MsgBox Err.Description

End Sub
Sub RemoveItem()
On Error GoTo dksjdksjk

If SELECIONADAS.ListCount > 0 And SELECIONADAS.ListIndex > -1 Then
   SELECIONADAS.RemoveItem (SELECIONADAS.ListIndex)
End If


Exit Sub
dksjdksjk:
MsgBox Err.Description

End Sub
Sub AdicionaItem(cItem As String)
On Error GoTo sjdhsjdhj

cItem = Replace(cItem, "\\", "\")

Dim bAchou As Boolean
For i = 0 To SELECIONADAS.ListCount
    If SELECIONADAS.List(i) = cItem Then
        
        bAchou = True
        Exit For
    End If
Next
If Not bAchou Then
   If StatusTransferencia(cItem) Then
      SELECIONADAS.AddItem (cItem)
   End If
End If


Exit Sub
sjdhsjdhj:
MsgBox Err.Description




End Sub
Sub SelecionaTodos()
On Error GoTo dsdsad

 
   For i = 0 To File2.ListCount - 1
       AdicionaItem (Dir1.Path & "\" & File2.List(i))
   Next
   
 


Exit Sub
dsdsad:
MsgBox Err.Description

End Sub

Private Sub btConfirmaTrans_Click()
On Error GoTo skdjskj

If Len(Trim(RetornaNumeroTransferencia(TransfVerificar))) > 0 Then
    If Not btConfirmaTrans.Caption Like "*FAZER NOVA*" Then
       If MsgBox("CONFIRMA AS QUANTIDADES RECEBIDAS " & String(2, vbCrLf) & "DA TRANSFERÊNCIA Nº ( " & RetornaNumeroTransferencia(TransfVerificar) & " ) ?", vbInformation + vbYesNo, "VERIFICAÇÃO DAS QUANTIDADES") = vbYes Then
          ConfirmacaoQuantidadeTransferencia CDbl(RetornaNumeroTransferencia(TransfVerificar)), 1
       End If
    Else
       If MsgBox("CONFIRMA UMA NOVA VERIFICAÇÃO DOS DADOS " & String(2, vbCrLf) & "DA TRANSFERÊNCIA Nº ( " & RetornaNumeroTransferencia(TransfVerificar) & " ) ?", vbInformation + vbYesNo, "NOVA VERIFICAÇÃO DAS QUANTIDADES") = vbYes Then
          ConfirmacaoQuantidadeTransferencia CDbl(RetornaNumeroTransferencia(TransfVerificar)), 2
       End If
    End If
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
Function ConfirmacaoQuantidadeTransferencia(nNumeroTransferencia As Double, nTipo As Integer)
On Error GoTo dhsdjshj

Dim tmp_conn As New ADODB.Connection

tmp_conn.CursorLocation = adUseClient
 
tmp_conn.Open DADOSREC.ConnectionString
tmp_conn.BeginTrans
Dim cTipoConfirmacao As String


tmp_conn.Execute ("update itensmovrec_aux set confirmado=" & nTipo & " where codigotransf =" & nNumeroTransferencia)

If tmp_conn.Errors.Count > 0 Then
   If nTipo = 1 Then
      MsgBox "NÃO FOI POSSIVEL CONFIRMAR OS DADOS. " & String(2, VBCCRLF) & "FAVOR VERIFICAR OS DADOS E TENTAR NOVAMENTE", vbInformation + vbYesNo, "CONFIRMAÇÃO"
   ElseIf nTipo = 2 Then
      MsgBox "NÃO FOI RE-ABRIR A TRANSFERENCIA. " & String(2, VBCCRLF) & "FAVOR TENTAR NOVAMENTE", vbInformation + vbYesNo, "RE-FAZER VERIFICAÇÃO"
   End If
   tmp_conn.RollbackTrans
   tmp_conn.Close
   Exit Function
Else
   tmp_conn.CommitTrans
   tmp_conn.Close
   If nTipo = 1 Then
      TransfVerificar.List(TransfVerificar.ListIndex) = Replace(TransfVerificar.List(TransfVerificar.ListIndex), "VERIFICAÇÃO PENDENTE", "OK - VERIFICADA !")
   ElseIf nTipo = 2 Then
      TransfVerificar.List(TransfVerificar.ListIndex) = Replace(TransfVerificar.List(TransfVerificar.ListIndex), "OK - VERIFICADA !", "VERIFICAÇÃO PENDENTE")
   End If
   ListaItensDaTransferencia CStr(nNumeroTransferencia), RetornaSituacaoTransferencia(TransfVerificar)
   
   'AUDITAR CONFIRMAÇÃO

   If nTipo = 1 Then
      nRet = Auditar("TRANSF.QT.CONF", "TRANSF Nº " & nNumeroTransferencia)
      MsgBox "AS QUANTIDADES DA TRANSFERÊNCIA Nº ( " & RetornaNumeroTransferencia(TransfVerificar) & " )" & String(2, vbCrLf) & "FOI(RAM) VERIFICADAS COM SUCESSO !!!!", vbInformation, "CONFIRMAÇÃO DAS QUANTIDADES"
   ElseIf nTipo = 2 Then
      nRet = Auditar("TRANSF.QT.REFAZER VERIFICAÇÃO", "TRANSF Nº " & nNumeroTransferencia)
      MsgBox "A TRANSFERÊNCIA Nº ( " & RetornaNumeroTransferencia(TransfVerificar) & " )" & String(2, vbCrLf) & "ESTA DISPONIVEL PARA NOVA VERIFICAÇÃO!!!!", vbInformation, "RE-FAZER VERIFICAÇÃO"
   End If
End If



Exit Function
dhsdjshj:
MsgBox Err.Description

End Function

Private Sub btReceberTransf_Click()
 On Error GoTo dfjhdfjdfh
 
 If MsgBox(PadC("ATENÇÃO", 20, "*") & String(2, vbCrLf) & "ATUALIZAR O PREÇO DE VENDA DOS PRODUTOS JA CADASTRADOS EM SUA LOJA" & vbCrLf & vbCrLf & "COM O PREÇO DO DEPOSITO" & String(4, vbCrLf) & "DESEJA UTILIZAR O PREÇOS DO DEPOSITO NOS PRODUTOS QUE JA ESTÃO EM SUA LOJA ?", vbInformation + vbYesNo, "ATENÇÃO - RECEBIMENTO DE PREÇOS DO DEPOSITO") = vbYes Then
    bAtualizaTabelaDePrecoProdutosExistentes = True
Else
    bAtualizaTabelaDePrecoProdutosExistentes = False
 End If
 Dim bNaoIniciaRecepcao As Boolean
 Dim clListaTransferencia As New Collection
 Dim clListaRetorno As New Collection
 For i = 0 To TransfVerificar.ListCount - 1
      If RetornaSituacaoTransferencia(TransfVerificar.List(i)) = 2 Then
         clListaTransferencia.Add RetornaNumeroTransferencia(TransfVerificar.List(i))
      End If
 
 Next
 
 If clListaTransferencia.Count > 0 Then
    Dim cNumeroTransferenciaRecebida  As String
    Dim cSituacaoRecebimento As String
    Set clListaRetorno = IniciaRecepcao(clListaTransferencia, Form1.lojaAtual.Recordset!Codigo, File1.Path)
    If clListaRetorno.Count = clListaTransferencia.Count Then
    For j = 1 To clListaTransferencia.Count
       For i = 0 To TransfVerificar.ListCount - 1
           'OK - VERIFICADA !
           If TransfVerificar.List(i) Like "*" & clListaTransferencia(j) & "*" Then
              cNumeroTransferenciaRecebida = Left(clListaRetorno(j), Len(clListaRetorno(j)) - 1)
              cSituacaoRecebimento = Right(clListaRetorno(j), 1)
              TransfVerificar.List(i) = Replace(TransfVerificar.List(i), "OK - VERIFICADA !", "RECEBIDA " & IIf(cSituacaoRecebimento = "T", "TOTAL", "PARCIAL"))
           End If
       Next
     Next
       ListaItensDaTransferencia RetornaNumeroTransferencia(TransfVerificar), RetornaSituacaoTransferencia(TransfVerificar)
    End If
 Else
    MsgBox "Nao existem transferencias verificadas para serem RECEBIDAS", vbInformation, "Problemas do recebimento"
 End If
 
 
 
 Exit Sub
dfjhdfjdfh:
 MsgBox Err.Description
 
End Sub

Private Sub Command2_Click()
SelecionaTodos
End Sub

Private Sub Command3_Click()
RemoveTodos
End Sub

Private Sub Command4_Click()
If Len(Trim(File2)) > 0 Then
    AdicionaItem (File2.Path & "\" & File2)
End If
End Sub

Private Sub Command5_Click()
RemoveItem
End Sub

Private Sub Command8_Click()
If MsgBox("CONFIRMA AS QUANTIDADES INFORMADAS NA " & String(2, vbCrLf) & "TRANSFERENCIA Nº " & Trim(Right(TransfVerificar, Len(TransfVerificar) - Len("TRANSFERÊNCIA"))) & " ?" & vbCrLf & String(16, "="), vbInformation + vbYesNo, "CONFIRMAÇÃO") = vbYes Then
    ConfirmaTransferencia (Trim((Right(TransfVerificar, Len(TransfVerificar) - Len("TRANSFERÊNCIA")))))
End If
End Sub
Sub ConfirmaTransferencia(nCodigoTransferencia As String)
On Error GoTo jfhdjfh

TransfVerificar.Selected(TransfVerificar.ListIndex) = True

Dim conn As New ADODB.Connection

conn.Open DADOSREC.ConnectionString

conn.Execute "update itensmovrec_aux set confirmado=1 where codigotransf=" & nCodigoTransferencia

conn.Close

MsgBox "TRANSFERENCIA Nº" & nCodigoTransferencia & String(2, vbCrLf) & "CONFIRMADA COM SUCESSO !!!" & String(9, "="), vbInformation, "CONFIRMÇÃO QUANTIDADES"



Exit Sub
jfhdjfh:
MsgBox Err.Description

End Sub
Function VerificaSituacaoConfirmacao(nCodigoTrans As String) As String
On Error GoTo jfhdjfh

'TransfVerificar.Selected(TransfVerificar.ListIndex) = True

Dim RST_TMP As New ADODB.Recordset

Set RST_TMP = dDaoDinnamus.GerarResultSet("select CONFIRMADO from itensmovrec_aux   where codigotransf=" & nCodigoTrans)
If RST_TMP.RecordCount = 0 Then
   VerificaSituacaoConfirmacao = "2"
Else
   VerificaSituacaoConfirmacao = IIf(IsNull(RST_TMP!confirmado), "2", RST_TMP!confirmado)
End If

 


Exit Function
jfhdjfh:
MsgBox Err.Description

End Function

Private Sub Command9_Click()

End Sub

Private Sub Command6_Click()
        ImprimirComprovanteRecTrx.Show 1
End Sub

Private Sub Dir1_Change()
On Error GoTo skjsdkj

File1.Path = Dir1.Path
File2.Path = Dir1.Path

Exit Sub
skjsdkj:

MsgBox Err.Description

Dir1.Path = "c:\"
Drive1.Drive = "C:\"



End Sub
Function ObterTipoTransf(nDadosTransf As Integer) As Integer
On Error GoTo skdjsk

Dim rstTMp As New ADODB.Recordset

Set rstTMp = MontaRecordSetApartirDoArquivoXML("dadostrans", CStr(nDadosTransf))

With rstTMp
    If .RecordCount > 0 Then
        .MoveFirst
        ObterTipoTransf = rstTMp.Fields("TipoTransf").Value
    End If
End With


Exit Function
skdjsk:
MsgBox Err.Description
End Function
Function IniciaRecepcao(aListaTransferencias As Collection, nLojaRec As Integer, cCaminho As String) As Collection
On Error GoTo djsdkjsk
Dim bRetorno As Boolean
Dim conn_Universal As New ADODB.Connection
Dim nTipoTrans  As Integer
Dim clRetorno As New Collection



conn_Universal.CursorLocation = adUseClient
conn_Universal.Open "FILE NAME=cnxdinnamus.cnx"
conn_Universal.IsolationLevel = adXactReadUncommitted

conn_Universal.BeginTrans

If Not fGestorSpid.Iniciar() Then
   MsgBox "Não foi possível iniciar o gerenciador de spid", vbInformation
   Exit Function
End If

Dim nSpid As Integer
For i = 1 To aListaTransferencias.Count

   nTipoTrans = ObterTipoTransf(aListaTransferencias(i))
   nSpid = fGestorSpid.SpidAtual(conn_Universal)
   If Not fGestorSpid.BloquearSPID(nSpid) Then
      MsgBox "Não foi possível bloquear o spid", vbExclamation
      Exit Function
   End If
   
   bRetorno = SincronizarCadastroBasicos(conn_Universal, aListaTransferencias(i), nLojaRec)
   
   fGestorSpid.LiberarSpid

   If Not bRetorno Then
      GoTo erros
   End If
   
   aRetornoRecebimento = GravaDadosDoRecebimento(conn_Universal, aListaTransferencias(i), nLojaRec)
   
   If UBound(aRetornoRecebimento) < 0 Then
      GoTo erros
   Else
      If Not aRetornoRecebimento(0) Then
         GoTo erros
      End If
   End If
   If nTipoTrans = 0 Or nTipoTrans = 1 Then
        If Not MovimentacaoEstoque(conn_Universal, aListaTransferencias(i), Form1.lojaAtual.Recordset!Codigo, RetornaLocalEstoque_Transferencia(aListaTransferencias(i))) Then
           GoTo erros
        End If
   End If
   If aRetornoRecebimento(1) = 1 Then
       If Not GerarNumeroConfirmacaoTotal(aListaTransferencias(i), cCaminho) Then
          GoTo erros
       Else
           clRetorno.Add (aListaTransferencias(i) & "T")
           conn_Universal.Execute ("update itensmovrec_aux set confirmado=3 where codigotransf =" & aListaTransferencias(i))
       End If
       
   Else
      If Not GerarNumeroConfirmacaoParcial(conn_Universal, aListaTransferencias(i), cCaminho) Then
             GoTo erros
      Else
            clRetorno.Add (aListaTransferencias(i) & "P")
            conn_Universal.Execute ("update itensmovrec_aux set confirmado=4 where codigotransf =" & aListaTransferencias(i))
      End If
   End If
   
   
   
Next


If conn_Universal.Errors.Count > 0 Then
erros:
   conn_Universal.RollbackTrans
    
   MsgBox "Ocorreu(ram) erros durante o recebimento da(s) transferencia(s)", vbInformation, "FALHA NO RECEBIMENTO"
Else
   conn_Universal.CommitTrans
   MsgBox "Transferencia(s) recebida(s) com sucesso", vbInformation, "RECEBIMENTO OK"
End If

conn_Universal.Close

Set conn_Universal = Nothing

Set IniciaRecepcao = clRetorno

fGestorSpid.Terminar


Exit Function
djsdkjsk:
MsgBox Err.Description

End Function
Function GerarNumeroConfirmacaoTotal(cNumeroTransferencia As String, cCaminho As String) As Boolean
On Error GoTo dkfjdkfjd



Dim cNomeArquivoCNF As String
Dim cStringCNF As String
cStringCNF = "CNFT" & Hex("1" & cNumeroTransferencia & "9")
cNomeArquivoCNF = cCaminho & "\RETORNO" & cNumeroTransferencia & ".DIN"



If GravarDetalheRecebimento(cStringCNF, date, Time, Form1.lbNomeUsuario, "", cCaminho, CDbl(cNumeroTransferencia)) Then
   GerarNumeroConfirmacaoTotal = True
End If

Exit Function
dkfjdkfjd:
MsgBox Err.Description

End Function
Function GerarNumeroConfirmacaoParcial(cnConexao As ADODB.Connection, cNumeroTransferencia As String, cCaminho As String) As Boolean
On Error GoTo dkfjdkfjd


Dim tmp_ItensRecebido  As New ADODB.Recordset

Dim cNomeArquivoCNF As String

Dim cStringCNF As String
Dim cCRC As String
Dim cCodigoRetorno As String

cCodigoRetorno = "CNFP" & Hex("1" & cNumeroTransferencia & "9") & vbCrLf

cNomeArquivoCNF = cCaminho & "\RETORNO" & cNumeroTransferencia & ".DIN"


Set tmp_ItensRecebido = cnConexao.Execute("select * from itensmovrec_aux where codigotransf=" & cNumeroTransferencia)

cStringCNF = Recordset_Para_XML_Via_DOM(tmp_ItensRecebido)

cCRC = CRC_DinnamuS(cStringCNF, True)

If GravaArquivoComConteudo(cNomeArquivoCNF, cStringCNF) And _
   GravarDetalheRecebimento(cCodigoRetorno, date, Time, Form1.lbNomeUsuario, cCRC, cCaminho, CInt(cNumeroTransferencia)) Then
   
   GerarNumeroConfirmacaoParcial = True
   
End If

 
Exit Function
dkfjdkfjd:
MsgBox Err.Description

End Function
Function GravarDetalheRecebimento(cCodigoCNF As String, dData As Date, chora As String, cUsuarioRecebedor As String, cCRC As String, cCaminho As String, nCodigoTransferencia As Double) As Boolean
On Error GoTo sjdskjdks

Dim tmp_rstTmp As New ADODB.Recordset
Dim cStringConteudoArquivo As String
Dim cNomeArquivoDetalhe As String
cNomeArquivoDetalhe = cCaminho & "\RETORNO_DETALHE" & nCodigoTransferencia & ".DIN"

tmp_rstTmp.Fields.Append "CodigoConfirmacao", adVarChar, 20
tmp_rstTmp.Fields.Append "DataRecebimento", adDBDate
tmp_rstTmp.Fields.Append "HoraRecebimento", adVarChar, 10
tmp_rstTmp.Fields.Append "UsuarioRecebedor", adVarChar, 30
tmp_rstTmp.Fields.Append "CRC", adVarChar, 10

tmp_rstTmp.Open "", , adOpenStatic, adLockBatchOptimistic

tmp_rstTmp.AddNew
tmp_rstTmp!CodigoConfirmacao = cCodigoCNF
tmp_rstTmp!datarecebimento = dData
tmp_rstTmp!horarecebimento = chora
tmp_rstTmp!usuariorecebedor = cUsuarioRecebedor
tmp_rstTmp!CRC = cCRC

cStringConteudoArquivo = Recordset_Para_XML_Via_DOM(tmp_rstTmp)

If GravaArquivoComConteudo(cNomeArquivoDetalhe, cStringConteudoArquivo) Then
   GravarDetalheRecebimento = True
End If
tmp_rstTmp.Close


Exit Function
sjdskjdks:
MsgBox Err.Description


End Function
Function GravaDadosDoRecebimento(cnConexao As ADODB.Connection, cNumeroTransferencia As String, nLojaDestino As Integer) As Variant
On Error GoTo dkfjdkfj

Dim nSituacao As Integer
Dim cStringSQL As String
Dim nCodigoRecebimento As Double
Dim cStringDadosRec As String
Dim tmp_DadosTransf As New ADODB.Recordset
 
Dim tmp_ItensRecebido As New ADODB.Recordset
Dim nTotalQt As Double
Set tmp_DadosTransf = MontaRecordSetApartirDoArquivoXML("DADOSTRANS", CStr(cNumeroTransferencia))
 
'1 - RECEBIDA TOTAL
'2 - RECEBIDA PARCIALMENTE
 
nCodigoRecebimento = tmp_DadosTransf!Codigo 'cnConexao.Execute("select dadosrecebidos.codigo from dadosrecebidos where codigotransf=" & tmp_DadosTransf!Codigo)!Codigo

Set tmp_ItensRecebido = cnConexao.Execute("select * from itensmovrec_aux where codigotransf=" & cNumeroTransferencia)
With tmp_ItensRecebido
     If .RecordCount > 0 Then
        .MoveFirst
        nSituacao = 1
        nTotalQt = 0
        While Not .EOF
                 If !QtTransferida <> !QtRecebida Then
                    nSituacao = 2
                 End If
                 .MoveNext
         
        Wend
        cStringSQL = "insert into dadosrecebidos (codigo,data,feito,loja,resposavel,motorista,carro,lojaorigem,codigotransf,datatransf) values (" & tmp_DadosTransf!Codigo & ",'" & _
                     Format(date & " " & Time, "mm/dd/yy hh:MM:ss") & "','S'," & nLojaDestino & ",'" & IIf(IsNull(tmp_DadosTransf!resposavel), "", tmp_DadosTransf!resposavel) & "','" & _
                     IIf(IsNull(tmp_DadosTransf!Motorista), "", tmp_DadosTransf!Motorista) & "','" & IIf(IsNull(tmp_DadosTransf!Carro), "", tmp_DadosTransf!Carro) & "'," & _
                     tmp_DadosTransf!Loja & "," & tmp_DadosTransf!Codigo & ",'" & Format(tmp_DadosTransf!Data, "mm/dd/yy") & "')"
 
 
        cnConexao.Execute cStringSQL
        .MoveFirst
        While Not .EOF
                 cnConexao.Execute " Insert into   itensmovrec (codigo, codprod, quantidade, loja) values (" & _
                                   nCodigoRecebimento & "," & !chaveunicaprod & "," & !QtRecebida & "," & nLojaDestino & ")"
                                   
                 .MoveNext
        Wend
     End If
End With

 
'DADOSREC.Recordset!Situacao = nSituacao
'DADOSREC.Recordset.Update

 
tmp_ItensRecebido.Close
GravaDadosDoRecebimento = Array(True, nSituacao)
Exit Function
dkfjdkfj:
MsgBox Err.Description
'  'RETIRAR
 

End Function
Function SincronizarCadastroBasicos(conn_Universal As ADODB.Connection, nCodigoTransferencia As Double, nLojaRec As Integer, Optional frmForm As Form) As Boolean
On Error GoTo fdfjhdjhf

Dim clTabelasBasicas As New Collection
clTabelasBasicas.Add "Lojas.Lojas.Codigo"
clTabelasBasicas.Add "Grupo.Grupo.ChaveUnica"
clTabelasBasicas.Add "SubGrupo.SubGrupo.ChaveUnica"
clTabelasBasicas.Add "Cores.Cores.IdUnico"
clTabelasBasicas.Add "Fornecedores.Fornecedores.IdUnico"
clTabelasBasicas.Add "Fabricantes.Fabricante.Codigo"
clTabelasBasicas.Add "Grade.Grade.chaveunica"
clTabelasBasicas.Add "TabGrade.ItensTabGrade.chaveunica"
clTabelasBasicas.Add "Produto.Cadproduto.Chaveunica"
clTabelasBasicas.Add "Itensgrade.ItensgradeProduto.Chaveunica"
clTabelasBasicas.Add "TabelaDePreco.TabelaDePreco.Chaveunica"
clTabelasBasicas.Add "ItensTabeladePreco.ItensTabelaPreco.ChaveUnica"
clTabelasBasicas.Add "FORNECEPRODUTOS.FORNECEPRODUTO.ChaveUnica"
clTabelasBasicas.Add "Filial.Filial.CodigoFilial"
clTabelasBasicas.Add "EstoqueFilial.EstoqueFilial.Id"


Dim cNomeArquivo As String

Dim cNomeTabela As String
Dim cNomeCampo As String

Dim cChaveConsulta As String
Dim cStringSQL As String
Dim tmp_rst_Origem As New ADODB.Recordset
Dim tmp_rst_Destino As New ADODB.Recordset
Dim bCampoChaveUnica As Boolean
 
 
For i = 1 To clTabelasBasicas.Count
    'obtem a informação transferida
    aDadosTabela = Split(clTabelasBasicas(i), ".")
    cNomeTabela = aDadosTabela(1)
    cNomeCampo = aDadosTabela(2)
    cNomeArquivo = aDadosTabela(0)
    Dim cNomeChaveUnica As String
    Dim cValorChaveUnica As Double
    Set tmp_rst_Origem = MontaRecordSetApartirDoArquivoXML(cNomeArquivo, CStr(nCodigoTransferencia))
    With tmp_rst_Origem
         If .RecordCount > 0 Then
            .MoveFirst
            
            cStringSQL = "SET IDENTITY_INSERT " & cNomeTabela & " ON"
            conn_Universal.Execute cStringSQL, , adCmdText
    
            While Not .EOF
                       
                      'For j = 0 To tmp_rst_Origem.Fields.Count - 1
                      '    If tmp_rst_Origem.Fields(j).Properties(5).Value = True Then
                             cNomeChaveUnica = cNomeCampo
                             cValorChaveUnica = tmp_rst_Origem.Fields(cNomeCampo).Value
                      '       Exit For
                      '    End If
                      'Next
                      If Len(Trim(cNomeChaveUnica)) = 0 Then
                         MsgBox "Foi encontrado uma inconsistencia na tabela " & cNomeTabela & String(2, vbCrLf) & "Favor solicitar um sincronismo para o deposito" & String(2, vbCrLf) & "Esta Transferência não será recebida, enquanto a pendencia não for resolvida", vbInformation
                         SincronizarCadastroBasicos = False
                         Exit Function
                      End If
                      
                      cStringSQL = "select * from " & cNomeTabela & " where " & cNomeChaveUnica & "=" & cValorChaveUnica
                      
                      If conn_Universal.Execute(cStringSQL).RecordCount = 0 Then
                         'conn_Universal.Execute " alter table " & cNomeTabela & " disable trigger all"
                         cString = MontaStringInsert(tmp_rst_Origem, cNomeTabela, nLojaRec, conn_Universal, 0)
                         'conn_Universal.Execute " alter table " & cNomeTabela & " enable trigger all"
                      Else
                         
                         'If UCase(cNomeTabela) <> UCase("EstoqueFilial") Then
                            If Not bAtualizaTabelaDePrecoProdutosExistentes Then
                               If UCase(cNomeTabela) <> UCase("ItensTabelaPreco") Then
                                  cString = MontaStringUpdate(tmp_rst_Origem, cNomeTabela, conn_Universal, cNomeChaveUnica)
                               End If
                            Else
                               cString = MontaStringUpdate(tmp_rst_Origem, cNomeTabela, conn_Universal, cNomeChaveUnica)
                            End If
                         'End If
                      End If
                      If Len(Trim(cString)) > 0 Then
                         conn_Universal.Execute cString
                         cString = ""
                      End If
                      cNomeChaveUnica = ""
                       
                      .MoveNext
            Wend
            cStringSQL = "SET IDENTITY_INSERT " & cNomeTabela & " OFF"
            conn_Universal.Execute (cStringSQL)
         End If
         
    End With
    
Next




SincronizarCadastroBasicos = True



Exit Function
fdfjhdjhf:
MsgBox "Informe esta Mensagem ao Suporte DTI" & String(2, vbCrLf) & Err.Description & vbCrLf & cString, vbInformation, "Suporte DTI"

  
End Function


Private Sub Drive1_Change()
On Error GoTo skjsdkj

Dir1.Path = Drive1.Drive

Exit Sub
skjsdkj:
MsgBox Err.Description
Dir1.Path = "c:\"
Drive1.Drive = "C:\"


End Sub
Function VerificarExistenciaCampoNoBancoDestino(cNomeCampo As String, cNomeTabela As String, cnConexao As ADODB.Connection) As Boolean
On Error GoTo dskfdfkjj


Dim cStringSQL As String
cStringSQL = "SELECT  distinct 1" & _
             "FROM         syscolumns INNER JOIN  sysobjects ON syscolumns.id = sysobjects.id " & _
             "where  sysobjects.name='" & cNomeTabela & "' and syscolumns.name='" & cNomeCampo & "'"
             
If cnConexao.Execute(cStringSQL).RecordCount = 1 Then
   VerificarExistenciaCampoNoBancoDestino = True
End If






Exit Function
dskfdfkjj:
MsgBox Err.Description



End Function
Function MontaStringInsert(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, nLojaRecepcao As Integer, cnConecao As ADODB.Connection, nCodigoFilial As Integer) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String

cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To rstOrigemDosDados.Fields.Count - 1
     
     If LCase(cNomeTabelaInsert) = "estoquefilial" Then
        If rstOrigemDosDados.Fields("codigofilial").Value <> nFilial_Transferencias Then
            cStringInsert1 = "INSERT INTO EstoqueFilial" & _
                  "(id, CodigoLoja, CodigoFilial, CodigoProduto, Estoque, ultimamodificacao)" & _
                    "VALUES(" & rstOrigemDosDados.Fields("id").Value & _
                    "," & rstOrigemDosDados.Fields("CodigoLoja").Value & _
                    "," & rstOrigemDosDados.Fields("Codigofilial").Value & _
                    "," & rstOrigemDosDados.Fields("CodigoProduto").Value & _
                    "," & Replace(rstOrigemDosDados.Fields("Estoque").Value, ",", ".") & _
                    ",'" & Format(rstOrigemDosDados.Fields("ultimamodificacao").Value, "mm/dd/yy hh:mm:ss") & "')"
        Else
        cStringInsert1 = "INSERT INTO EstoqueFilial" & _
                  "(id, CodigoLoja, CodigoFilial, CodigoProduto, ultimamodificacao,estoque)" & _
                    "VALUES(" & rstOrigemDosDados.Fields("id").Value & _
                    "," & rstOrigemDosDados.Fields("CodigoLoja").Value & _
                    "," & rstOrigemDosDados.Fields("Codigofilial").Value & _
                    "," & rstOrigemDosDados.Fields("CodigoProduto").Value & _
                    ",'" & Format(rstOrigemDosDados.Fields("ultimamodificacao").Value, "mm/dd/yy hh:mm:ss") & "',0)"
        End If
        
        MontaStringInsert = cStringInsert1
        
        Exit Function
     End If
     
     If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
           cStringInsert2 = cStringInsert2 & rstOrigemDosDados.Fields(i).name
           
           If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
              rstOrigemDosDados.Fields(i).Type = adChar Or _
              rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
              rstOrigemDosDados.Fields(i).Type = adDate Or _
              rstOrigemDosDados.Fields(i).Type = adDBDate Or _
              rstOrigemDosDados.Fields(i).Type = adDBTime Or _
              rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
              rstOrigemDosDados.Fields(i).Type = adDBTime Or _
              rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
              If rstOrigemDosDados.Fields(i).Type = 135 Then
                 If Len(Trim(rstOrigemDosDados.Fields(i).Value)) <= 8 Then
                    cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
                 Else
                    cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy hh:mm:ss") & "'"
                 End If
              Else
                 cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
              End If
           Else
              If UCase(rstOrigemDosDados.Fields(i).name) = "LOJA" Or UCase(rstOrigemDosDados.Fields(i).name) = "CODIGOLOJA" Then
                 cCampo = IIf(IsNull(rstOrigemDosDados.Fields(i).Value), "null", rstOrigemDosDados.Fields(i).Value) ''nLojaRecepcao
              Else
                    If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                       cCampo = "Null"
                    Else
                       If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                          cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                       Else
                          If rstOrigemDosDados.Fields(i).Type = adCurrency Or rstOrigemDosDados.Fields(i).Type = adDouble Or rstOrigemDosDados.Fields(i).Type = adDecimal Then  'troca a (,) pelo (.)
                             cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                          Else
                             cCampo = IIf(IsNull(rstOrigemDosDados.Fields(i).Value), "", rstOrigemDosDados.Fields(i).Value)
                          End If
                       End If
                    End If
                 
              End If
           End If
           
           cStringInsert3 = cStringInsert3 & cCampo
           If i < rstOrigemDosDados.Fields.Count - 1 Then ' colocar o separadores
               cStringInsert2 = cStringInsert2 & ","
               cStringInsert3 = cStringInsert3 & ","
           End If
     End If
                     
           

Next

If Right(Trim(cStringInsert2), 1) = "," Then
  cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
End If
If Right(Trim(cStringInsert3), 1) = "," Then
  cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
End If

MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

Exit Function

dsdskds:
MsgBox Err.Description
 

End Function
Function MontaStringUpdate(rstOrigemDosDados As ADODB.Recordset, cNomeTabelaInsert As String, cnConecao As ADODB.Connection, Optional cNomeChaveUnica As String, Optional nValorChaveUnica As Double) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim cCampo As String

'If cNomeTabelaInsert = "Filial" Then MsgBox "pare"

For i = 0 To rstOrigemDosDados.Fields.Count - 1
   If TrataExcessaoCampo(rstOrigemDosDados.Fields(i), cNomeTabelaInsert, cnConecao) Then
        cStringInsert2 = rstOrigemDosDados.Fields(i).name
        If UCase(rstOrigemDosDados.Fields(i).name) = UCase(cNomeChaveUnica) Then  ' Campo auto-incrementavel
            
           cNomeChaveUnica = rstOrigemDosDados.Fields(i).name
           nValorChaveUnica = rstOrigemDosDados.Fields(cNomeChaveUnica).Value
        Else
        
          If LCase(cNomeTabelaInsert) = "estoquefilial" Then
             If rstOrigemDosDados.Fields("codigofilial").Value <> nFilial_Transferencias Then
                MontaStringUpdate = "update estoquefilial set estoque=" & rstOrigemDosDados.Fields("estoque").Value & ",ultimamodificacao='" & Format(rstOrigemDosDados.Fields("ultimamodificacao").Value, "mm/dd/yy hh:mm:ss") & "' where " & cNomeChaveUnica & "=" & nValorChaveUnica
             Else
                MontaStringUpdate = ""
             End If
             
             'MsgBox MontaStringUpdate
             
             Exit Function
          End If
          If UCase(rstOrigemDosDados.Fields(i).name) <> "LOJA" And UCase(rstOrigemDosDados.Fields(i).name) <> "CODIGOLOJA" And UCase(rstOrigemDosDados.Fields(i).name) <> "CODIGOFILIAL" Then
               If rstOrigemDosDados.Fields(i).Type = adVarChar Or _
                  rstOrigemDosDados.Fields(i).Type = adChar Or _
                  rstOrigemDosDados.Fields(i).Type = adVarWChar Or _
                  rstOrigemDosDados.Fields(i).Type = adDate Or _
                  rstOrigemDosDados.Fields(i).Type = adDBDate Or _
                  rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.Fields(i).Type = adLongVarChar Or _
                  rstOrigemDosDados.Fields(i).Type = adDBTime Or _
                  rstOrigemDosDados.Fields(i).Type = 135 Then  '135 data
                  If rstOrigemDosDados.Fields(i).Type = 135 Then
                     If Len(Trim(rstOrigemDosDados.Fields(i).Value)) <= 8 Then
                        cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy") & "'"
                     Else
                        cCampo = "'" & Format(rstOrigemDosDados.Fields(i).Value, "mm/dd/yy hh:mm:ss") & "'"
                     End If
                  Else
                     cCampo = "'" & rstOrigemDosDados.Fields(i).Value & "'"
                  End If
               Else
                 
                       If IsNull(rstOrigemDosDados.Fields(i).Value) Then
                          cCampo = "Null"
                       Else
                          If rstOrigemDosDados.Fields(i).Type = adBoolean Then
                             cCampo = IIf(rstOrigemDosDados.Fields(i).Value = True, 1, 0)
                          ElseIf rstOrigemDosDados.Fields(i).Type = adCurrency Or rstOrigemDosDados.Fields(i).Type = adDouble Then
                                cCampo = Replace(rstOrigemDosDados.Fields(i).Value, ",", ".")
                          Else
                              cCampo = rstOrigemDosDados.Fields(i).Value
                          End If
                       End If
                
               End If
                           
               'cStringInsert3 = cStringInsert3 & cCampo
                cStringInsert1 = cStringInsert1 & cStringInsert2 & "=" & cCampo & IIf(i <> rstOrigemDosDados.Fields.Count - 1, ",", "") ' colocar o separadores
         End If
       End If
   End If
           

Next

If Right(Trim(cStringInsert1), 1) = "," Then
  cStringInsert1 = Left(cStringInsert1, Len(cStringInsert1) - 1)
End If


MontaStringUpdate = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "=" & nValorChaveUnica




Exit Function

dsdskds:
MsgBox Err.Description
 

End Function

Function FiltrarArquivos()
On Error GoTo dfkjdjk






Exit Function
dfkjdjk:
MsgBox Err.Description

End Function

Private Sub File2_Click()
StatusTransferencia
End Sub

Private Sub File2_GotFocus()
StatusTransferencia
End Sub

Private Sub File2_KeyPress(KeyAscii As Integer)
StatusTransferencia
End Sub
Function ExtraiDadosTransferencia(cNomeDoArquivo As String) As Variant
On Error GoTo sdfkjdkj

Dim dDataTransferencia As Date
Dim nCodigoTransferencia As String
Dim nPos As Integer
cNomeDoArquivo = IIf(InStr(cNomeDoArquivo, "\") > 0, Dir(cNomeDoArquivo), cNomeDoArquivo)
nPos = InStrRev(cNomeDoArquivo, "_")

dDataTransf = Mid(cNomeDoArquivo, nPos + 1, 8)
dDataTransferencia = Mid(dDataTransf, 1, 2) & "/" & Mid(dDataTransf, 3, 2) & "/" & Mid(dDataTransf, 5, 4)
nCodigoTransferencia = Mid(cNomeDoArquivo, InStr(cNomeDoArquivo, "_") + 1, InStrRev(cNomeDoArquivo, "_") - InStr(cNomeDoArquivo, "_") - 1)
'nCodigoTransferencia = Left(nCodigoTransferencia, Len(nCodigoTransferencia) - 8)
ExtraiDadosTransferencia = Array(nCodigoTransferencia, dDataTransferencia)
 

Exit Function
sdfkjdkj:
MsgBox Err.Description


End Function

Public Function StatusTransferencia(Optional ByVal cNomeArquivoTransf As String, Optional frmForm As Form) As Boolean
On Error GoTo dkjdfjk
Dim vDadosTransf As Variant
If Len(Trim(cNomeArquivoTransf)) > 0 Then
    cNomeDoArquivo = cNomeArquivoTransf
Else
    cNomeDoArquivo = File2.List(File2.ListIndex)
End If
If Len(Trim(cNomeDoArquivo)) <> 0 Then


 
vDadosTransf = ExtraiDadosTransferencia(CStr(cNomeDoArquivo))
If frmForm Is Nothing Then
   datatransf = vDadosTransf(1)
   codigotransf = vDadosTransf(0)
   DADOSREC.RecordSource = "select codigotransf,data from dadosrecebidos where codigotransf=" & codigotransf
Else
   frmForm.datatransf = vDadosTransf(1)
   frmForm.codigotransf = vDadosTransf(0)
   DADOSREC.RecordSource = "select codigotransf,data from dadosrecebidos where codigotransf=" & frmForm.codigotransf
End If

DADOSREC.Refresh
If DADOSREC.Recordset.RecordCount = 0 Then
   If frmForm Is Nothing Then
      status = "PENDENTE-NÃO RECEBIDA"
      StatusTransferencia = True
   Else
      frmForm.status = "PENDENTE-NÃO RECEBIDA"
      StatusTransferencia = True
   End If
Else
    If frmForm Is Nothing Then
       status = "RECEBIDA EM " & DADOSREC.Recordset!Data
    Else
       frmForm.status = "RECEBIDA EM " & DADOSREC.Recordset!Data
    End If
    StatusTransferencia = False
End If
End If
Exit Function
dkjdfjk:
MsgBox Err.Description & " - StatusTransferencia"


End Function

Private Sub File2_KeyUp(KeyCode As Integer, Shift As Integer)
StatusTransferencia
End Sub

Private Sub File2_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
StatusTransferencia
End Sub
Function DescompactarTRXE(cNomeArquivo As String) As Boolean
On Error GoTo skdjskjdk

DescompactarTRXE = ExtractZipArquivo(cNomeArquivo, CurDir)

'DescompactarTRXE = True

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Function IniciarProcedimentoDeVerificacao(nCodigoTransf As String, dDataTransf As Date, cNomeArquivo As String) As Boolean
On Error GoTo sdsdjhsj
Dim bRetornoVerificacao, bRetornoValidacao

If Not DescompactarTRXE(cNomeArquivo) Then Exit Function

bRetornoVerificacao = VerificaAExistenciaDosArquivos(nCodigoTransf, dDataTransf)

If UBound(bRetornoVerificacao) + 1 = 1 Then
    
   MsgBox "O(S) ARQUIVO(S) ABAIXO : " & String(2, vbCrLf) & Trim(bRetornoVerificacao(0)) & String(1, vbCrLf) & "NÃO FOI(RAM) ENCONTRADO(S). FAVOR SOLICITAR O RE-ENVIO DA TRANSFERÊNCIA", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransf
   IniciarProcedimentoDeRecepcao = False
   Exit Function
Else
   ibRetornoValidacao = ValidarArquivos(bRetornoVerificacao(1), CDbl(nCodigoTransf))
   If Not ibRetornoValidacao Then
      IniciarProcedimentoDeRecepcao = False
      Exit Function
   End If
End If


IniciarProcedimentoDeVerificacao = True


Exit Function
sdsdjhsj:
MsgBox Err.Description
 
End Function
Function ValidarArquivos(aNomeDosArquivos As Variant, nCodigoTransferencia As Double) As Boolean
On Error GoTo dsjdjsjhj

Dim aCRCArquivos
Dim cNomeArquivoCRC As String
cNomeArquivoCRC = CStr(aNomeDosArquivos(UBound(aNomeDosArquivos)))

'aCRCArquivos = Ler_MestreCRC_RetornoCRCArquivos(cNomeArquivoCRC)

'Dim cRetornoValidacaoOutrosArquivos As String
'If aCRCArquivos(0) = 0 Then
'   MsgBox "O ARQUIVO MESTRE ESTÁ: " & String(2, vbCrLf) & "CORROMPIDO" & vbCrLf & String(9, "=") & String(2, vbCrLf) & "FAVOR SOLICITAR O RE-ENVIO DA TRANSFERÊNCIA", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransferencia
'   ValidarArquivos = False
'   Exit Function
'Else
    'valida os outros arquivos
    'cRetornoValidacaoOutrosArquivos = ValidaOutrosArquivos(aCRCArquivos)
    'If cRetornoValidacaoOutrosArquivos <> "" Then
    '    MsgBox "O(s) ARQUIVO(s)  " & String(2, vbCrLf) & cRetornoValidacaoOutrosArquivos & String(2, vbCrLf) & " ESTÁ(ÃO) CORROMPIDO(s)" & vbCrLf & String(17, "=") & String(2, vbCrLf) & "FAVOR SOLICITAR O RE-ENVIO DA TRANSFERÊNCIA", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransferencia
    '    ValidarArquivos = False
    '    Exit Function
    'Else
        'VERIFICA SE A TRANSFERENCIA E PARA A LOJA ATUAL
        aRetornoVerificacaoTransf = VerificarSeTransferenciaEParaALojaAtual(CStr(nCodigoTransferencia))
        If Not aRetornoVerificacaoTransf(0) Then
           MsgBox "A TRANSFERÊNCIA Nº ( " & nCodigoTransferencia & " )" & String(2, vbCrLf) & " NÃO FOI ENVIADA PARA ESTA LOJA" & vbCrLf & String(22, "=") & String(2, vbCrLf) & "FAVOR ENVIAR TRANSFERENCIA PARA  " & String(2, vbCrLf) & "( " & UCase(aRetornoVerificacaoTransf(1)) & " )", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransferencia
           ValidarArquivos = False
         Exit Function
        End If
    'End If
'End If

ValidarArquivos = True

Exit Function
dsjdjsjhj:
MsgBox Err.Description

End Function
Function VerificarSeTransferenciaEParaALojaAtual(nCodigoTransferencia As String) As Variant
On Error GoTo DKFJDKFJDK


Dim cNomeLojaDestino As String
Dim nCodigoLojaDestino As Integer
Dim nCodigoFilialPadrao As Integer
Dim bSituacao As Boolean
Dim TMP_RECORDSET_LOJA As New ADODB.Recordset
Set TMP_RECORDSET_LOJA = MontaRecordSetApartirDoArquivoXML("DADOSTRANS", nCodigoTransferencia)

With TMP_RECORDSET_LOJA
     If .RecordCount > 0 Then
        nCodigoLojaDestino = !LojaDestino
     End If
End With

'MsgBox "Loja Destino : " & nCodigoLojaDestino & " - Filial Recepcao : " & nFilial_Transferencias

If nCodigoLojaDestino <> nFilial_Transferencias Then
    
   Dim cNomeFilialCerta As String
   
   cNomeLojaDestino = dDaoDinnamus.GerarResultSet("select nomefilial from filial where codigofilial=" & nFilial_Transferencias).Fields("NomeFilial").Value
   
Else
   bSituacao = True
End If

VerificarSeTransferenciaEParaALojaAtual = Array(bSituacao, cNomeLojaDestino)


Exit Function
DKFJDKFJDK:
MsgBox Err.Description
 
End Function
Function ValidaOutrosArquivos(aListaDeArquivos As Variant) As String
On Error GoTo sdksdksjk

Dim cNomeArquivo As String
Dim cCRCdoArquivo As String
Dim aDadosArquivo
Dim cRetornoFuncao As String
Me.enabled = False
DoEvents
For i = 0 To UBound(aListaDeArquivos) - 1
     aDadosArquivo = Split(aListaDeArquivos(i), "=")
     cNomeArquivo = aDadosArquivo(0)
     cCRCdoArquivo = aDadosArquivo(1)
     
     status_processo = "Validando CRC :" & cNomeArquivo
     If cCRCdoArquivo <> CRC_DinnamuS(LerArquivo(Replace(Dir1.Path & "\" & cNomeArquivo, "\\", "\")), True) Then
         cRetornoFuncao = cRetornoFuncao & "-" & cNomeArquivo & vbCrLf
     End If
     
Next
Me.enabled = True

ValidaOutrosArquivos = cRetornoFuncao

Exit Function
sdksdksjk:
MsgBox Err.Description

End Function
Function Ler_MestreCRC_RetornoCRCArquivos(cNomeArquivoCRC As String) As Variant
On Error GoTo jkfdhfjhdj
Dim cConteudoDoMestreCRC As String
Dim cCRCMestre As String
Dim aCRCMestre
Dim cConteudoASerTestado As String

Dim aListaDeCRCTransferencia As Variant

cConteudoDoMestreCRC = LerArquivo(Replace(Dir1.Path & "\" & cNomeArquivoCRC, "\\", "\"))
If Len(Trim(cConteudoDoMestreCRC)) <= 5 Then
    Ler_MestreCRC_RetornoCRCArquivos = Array(0)
    Exit Function
End If
aListaDeCRCTransferencia = Split(cConteudoDoMestreCRC, Chr(10) + Chr(13))
cCRCMestre = ""
cConteudoASerTestado = ""
For i = 0 To UBound(aListaDeCRCTransferencia) - 1
    If i = 0 Then
       cCRCMestre = aListaDeCRCTransferencia(i)
    Else
       cConteudoASerTestado = cConteudoASerTestado & aListaDeCRCTransferencia(i) & vbCrLf
    End If
Next

aCRCMestre = Split(cCRCMestre, "=")
If aCRCMestre(1) <> CRC_DinnamuS(cConteudoASerTestado, True) Then
   'arquivo mestre corrompido
   Ler_MestreCRC_RetornoCRCArquivos = Array(0)
Else
   Ler_MestreCRC_RetornoCRCArquivos = Split(cConteudoASerTestado, vbCrLf)
End If



Exit Function
jkfdhfjhdj:
MsgBox Err.Description

End Function

Function VerificaAExistenciaDosArquivos(cCodigoTransf As String, dDataTransf As Date) As Variant
On Error GoTo dhsdjsdhjs

Dim cMensagem As String
Dim cRet1 As String, cRet2 As String, cRet3 As String, cRet4 As String, cRet5 As String, cRet6 As String
Dim cRet7 As String, cRet8 As String, cRet9 As String, cRet10 As String, cRet11 As String, cRet12 As String, cRet13 As String, cRet14 As String, cRet15 As String, cRet16 As String, cRet17 As String

cRet1 = ProcuraArquivos(File2, "DADOSTRANS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet1 = "N" Then
   cMensagem = cMensagem + "-DADOSTRANS " & vbCrLf
End If

cRet2 = ProcuraArquivos(File2, "CORES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet2 = "N" Then
   cMensagem = cMensagem + "-CORES " & vbCrLf
End If

cRet3 = ProcuraArquivos(File2, "GRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet3 = "N" Then
   cMensagem = cMensagem + "-GRADE " & vbCrLf
End If

cRet4 = ProcuraArquivos(File2, "GRUPO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet4 = "N" Then
   cMensagem = cMensagem + "-GRUPO " & vbCrLf
End If

cRet5 = ProcuraArquivos(File2, "ITENSGRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet5 = "N" Then
   cMensagem = cMensagem + "-ITENSGRADE " & vbCrLf
End If

cRet6 = ProcuraArquivos(File2, "FORNECEDORES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet6 = "N" Then
   cMensagem = cMensagem + "-FORNECEDORES " & vbCrLf
End If

cRet7 = ProcuraArquivos(File2, "PRODUTO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet7 = "N" Then
   cMensagem = cMensagem + "-PRODUTOS" & vbCrLf
End If

cRet8 = ProcuraArquivos(File2, "SUBGRUPO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet8 = "N" Then
   cMensagem = cMensagem + "-SUBGRUPO " & vbCrLf
End If

cRet9 = ProcuraArquivos(File2, "TABGRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet9 = "N" Then
   cMensagem = cMensagem + "-TABGRADE " & vbCrLf
End If

cRet10 = ProcuraArquivos(File2, "FABRICANTES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet10 = "N" Then
   cMensagem = cMensagem + "-FABRICANTES " & vbCrLf
End If

cRet11 = ProcuraArquivos(File2, "FORNECEPRODUTOS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet11 = "N" Then
   cMensagem = cMensagem + "-FORNECEPRODUTOS " & vbCrLf
End If

cRet12 = ProcuraArquivos(File2, "TABELADEPRECO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet12 = "N" Then
   cMensagem = cMensagem + "-TABELADEPRECO " & vbCrLf
End If

cRet13 = ProcuraArquivos(File2, "ITENSTABELADEPRECO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet13 = "N" Then
   cMensagem = cMensagem + "-ITENSTABELADEPRECO " & vbCrLf
End If

cRet14 = ProcuraArquivos(File2, "LOJAS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet14 = "N" Then
   cMensagem = cMensagem + "-LOJAS " & vbCrLf
End If

cRet15 = "S" 'ProcuraArquivos(File2, "MESTRE_CRC" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
'If cRet15 = "N" Then
'   cMensagem = cMensagem + "-MESTRE_CRC " & vbCrLf
'End If

cRet16 = ProcuraArquivos(File2, "FILIAL" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet16 = "N" Then
   cMensagem = cMensagem + "-FILIAL " & vbCrLf
End If

cRet17 = ProcuraArquivos(File2, "ESTOQUEFILIAL" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet17 = "N" Then
   cMensagem = cMensagem + "-ESTOQUEFILIAL " & vbCrLf
End If



'VerificaAExistenciaDosArquivos =
If Len(Trim(cMensagem)) > 0 Then
    VerificaAExistenciaDosArquivos = Array(cMensagem)
Else
    Dim aNomesDosArquivos
    aNomesDosArquivos = Array(cRet1, cRet2, cRet3, cRet4, cRet5, cRet6, cRet7, cRet8, cRet9, cRet10, cRet11, cRet12, cRet13, cRet14, cRet16, cRet17, cRet15)
    VerificaAExistenciaDosArquivos = Array(cMensagem, aNomesDosArquivos)
End If


Exit Function
dhsdjsdhjs:
MsgBox Err.Description


End Function

Function ExibeItensDaTransferencia(nCodigoTransferencia As String)
On Error GoTo sksdjdkj


Dim cSituacaoTransferencia As String

Dim cRetorno As String
LimpaDadosTemporariosConfirmacao nCodigoTransferencia
cRetorno = VerificaSituacaoConfirmacao(nCodigoTransferencia)
If cRetorno = "1" Then
   cSituacaoTransferencia = "OK - VERIFICADA !"
ElseIf cRetorno = "2" Then
   cSituacaoTransferencia = "VERIFICAÇÃO PENDENTE "
ElseIf cRetorno = "3" Then
   cSituacaoTransferencia = "RECEBIDA TOTAL"
ElseIf cRetorno = "4" Then
   cSituacaoTransferencia = "RECEBIDA PARCIAL"
End If
TransfVerificar.AddItem ("TRANSFERÊNCIA ( " & nCodigoTransferencia & " ) - " & cSituacaoTransferencia)





Exit Function
sksdjdkj:
MsgBox Err.Description


End Function

Private Sub FlatBttn1_Click()
On Error GoTo fdkdfjk

TransfVerificar.Clear
Dim aRetornoDadosTransferencia
Dim cCodigoTransferencia As String
Dim nNumeroDeTransferenciaOK As Integer
Dim cNomeArquivo As String
nNumeroDeTransferenciaOK = 0
For ji = 0 To SELECIONADAS.ListCount - 1
    aRetornoDadosTransferencia = ExtraiDadosTransferencia(SELECIONADAS.List(ji))
    cNomeArquivo = SELECIONADAS.List(ji)
    If IniciarProcedimentoDeVerificacao(CStr(aRetornoDadosTransferencia(0)), CDate(aRetornoDadosTransferencia(1)), SELECIONADAS.List(ji)) Then
        'INICIA PROCEDIMENTO DE TRANSFERENCIA
        nNumeroDeTransferenciaOK = nNumeroDeTransferenciaOK + 1
        ExibeItensDaTransferencia (aRetornoDadosTransferencia(0))
        
    Else
       'TRANSFERENCIA NÃO RECEBIDA
    End If

Next
If nNumeroDeTransferenciaOK > 0 Then
   SSTab1.Tab = 1
   bIngnora = True
   TransfVerificar.SetFocus
  SendKeys "{DOWN}"
End If

Exit Sub

' limpar esse lixo abaixo

nArquivos = 0


 
cMensagem = ""




Dim cNomeArquivoDadosPrincipal As String
Dim cNomeArquivoItensMov As String

cNomeArquivoDadosPrincipal = NomeCompletoDoArquivo(File1, "DADOSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))
cNomeArquivoItensMov = NomeCompletoDoArquivo(File1, "ITENSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))


nPosPonto = Rat(cNomeArquivoDadosPrincipal, ".")
dDadosTrans = Mid(cNomeArquivoDadosPrincipal, 11, nPosPonto - 11)

dDataTransMissao = CDate(Mid(Right(dDadosTrans, 8), 1, 2) & "/" & Mid(Right(dDadosTrans, 8), 3, 2) & "/" & Mid(Right(dDadosTrans, 8), 5, 4))


nCodTransmissao = Left(dDadosTrans, Len(dDadosTrans) - 8)

DADOSREC.RecordSource = "select * from dadosrecebidos where codigotransf = " & nCodTransmissao & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and feito='S'"
DADOSREC.Refresh
If DADOSREC.Recordset.RecordCount > 0 Then
   MsgBox "Transferencia ja foi recebida !!!!", vbInformation, "Mensagem do Receptor"
   Exit Sub
End If

cLinha1 = "CODIGO : " & nCodTransmissao & Chr(13) & Chr(10)
cLinha2 = "DATA   : " & dDataTransMissao & Chr(13) & Chr(10)

With DADOSREC.Recordset
     .AddNew
     !codigotransf = nCodTransmissao
     !datatransf = dDataTransMissao
     !Data = date
     !feito = "S"
     !Loja = Form1.lojaAtual.Recordset!Codigo
     .Update
End With


recMov.text = (cLinha1 & cLinha2)

nTemProdutoNovo = LerArquivoDeDados(cNomeArquivoDadosPrincipal)

If Len(cMensagem) > 0 And nTemProdutoNovo = 1 Then
    MsgBox Trim(cMensagem) + Chr(13) + Chr(10) + "Isto IMPOSSIBILITA a continuidade do procedimento. FAVOR REFAZER A TRANSMISSÃO", vbInformation, "Mensagem do Receptor"
    DADOSREC.Recordset.Delete
    Exit Sub
End If



 LerArquivoDeItem (cNomeArquivoItensMov)

If nTemProdutoNovo = 1 Then
   nRet = LerCadastrosNovos()
End If




'MovimentacaoEstoque
SSTab1.Tab = 1


recMov.SetFocus
SSTab1.Tab = 1

Exit Sub
fdkdfjk:
MsgBox Err.Description & " FlatBttn1_Click"


End Sub
Function RetornaNomeMovimentacao(cnConexao As ADODB.Connection, nCodigoMov As Integer) As Variant
On Error GoTo DKFJDKJ



RetornaNomeMovimentacao = Split(cnConexao.Execute("select tipo + '_' + descricao as mov from tipomovestoque where codigo=" & nCodigoMov)!mov, "_")


Exit Function
DKFJDKJ:
MsgBox Err.Description


End Function
Public Function CriaDetalheMovimentacao(cnConexao As ADODB.Connection, nCodigoMovimentacao As Integer, nCodigoTransferencias As Double, nLojaRec As Integer, nLocalEstoque As Integer) As Double
On Error GoTo dfkdjfkdj
Dim nCodigoMovimentacaoRetorno As Double
Dim cStringSQL As String
  
   
'Cria a detalhe da movimentação
Dim nChavePrimaria As Double

nChavePrimaria = GerarNovoCodigoTabela(cnConexao.ConnectionString, "dadosmoviestoque")

aRetonoDadosTipoMov = RetornaNomeMovimentacao(cnConexao, nCodigoMovimentacao)
cStringSQL = "insert into dadosmoviestoque (codigo,feito,codmov,tipomov,nomemov,loja,data,codigotransferencia,codigofilial) " & _
                  "values (" & nChavePrimaria & ",'S'," & nCodigoMovimentacao & ",'" & aRetonoDadosTipoMov(0) & "','" & aRetonoDadosTipoMov(1) & _
                  "'," & nLojaRec & ",'" & Format(date, "mm/dd/yy") & "'," & nCodigoTransferencias & "," & nLocalEstoque & ")"
cnConexao.Execute cStringSQL

 
'cStringSQL = "select codigo from dadosmoviestoque where codigotransferencia=" & nCodigoTransferencias & " and codmov=" & nCodigoMovimentacao

CriaDetalheMovimentacao = nChavePrimaria  'cnConexao.Execute(cStringSQL)!codigo

 

Exit Function
dfkdjfkdj:
MsgBox Err.Description
 
End Function
Function MovimentacaoEstoque(cnConexao As ADODB.Connection, cNumeroTransferencia As String, nLojaDestino As Integer, nLocalEstoque As Integer) As Boolean
On Error GoTo dldfjk

   
 Dim nNumeroRecebimento As Double
 Dim nCodigoMovimentacao As Double
 Dim nCodigoMovimentacaoZerarNegativo As Double
 Dim nEstoque As Currency
 Dim tmp_itensrecebidos As ADODB.Recordset
 Dim tmp_estoque As ADODB.Recordset
 Dim nIME_Chaveunica As Double
 nNumeroRecebimento = cnConexao.Execute("select codigo from dadosrecebidos where codigotransf=" & cNumeroTransferencia)!Codigo
 
 nCodigoMovimentacao = CriaDetalheMovimentacao(cnConexao, 16, CDbl(cNumeroTransferencia), nLojaDestino, nLocalEstoque)
 If nCodigoMovimentacao = 0 Then
    Exit Function
 End If
 
 Set tmp_itensrecebidos = cnConexao.Execute("select codprod,quantidade from itensmovrec where codigo=" & nNumeroRecebimento)
 
 With tmp_itensrecebidos
      If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
               
               nEstoqueAtual = cnConexao.Execute("select case when estoqueinicial is null then 0 else estoqueinicial end estoqueinicial from itensgradeproduto where chaveunica=" & !codprod)!estoqueinicial
               
               
                If nEstoqueAtual < 0 And Form1.lojaAtual.Recordset!ZeraEstoqueNegativo = 1 Then
                   If Not ZerarEstoqueProduto(cnConexao, !codprod, CCur(nEstoqueAtual), CInt(nCodigoMovimentacao), nLojaDestino, CInt(cNumeroTransferencia)) Then
                      Exit Function
                   End If
                End If
                nIME_Chaveunica = GerarNovoCodigoTabela(cnConexao.ConnectionString, "itensmovestoque")
                
                Dim rstTMp As New ADODB.Recordset
                Dim EstoqueAnterior As Currency
                
                Set rstTMp = cnConexao.Execute("select isnull(estoque,0) estoque from  EstoqueFilial  where CodigoProduto=" & !codprod & " and CodigoFilial=" & nLocalEstoque)
                
                If rstTMp.RecordCount > 0 Then
                    EstoqueAnterior = rstTMp.Fields("estoque").Value
                End If
                
                cnConexao.Execute "insert into itensmovestoque (estoqueanterior,chaveunica,codigo,codprod,data,quantidade,loja) values (" & EstoqueAnterior & "," & nIME_Chaveunica & "," & _
                                 nCodigoMovimentacao & "," & !codprod & ",'" & Format(date, "mm/dd/yy") & "'," & _
                                 !Quantidade & "," & Form1.lojaAtual.Recordset!Codigo & ")"
               
                cnConexao.Execute ("update itensgradeproduto set estoqueinicial=isnull(estoqueinicial,0) +" & !Quantidade & " where chaveunica=" & !codprod)
                
                cnConexao.Execute ("update EstoqueFilial set Estoque=isnull(Estoque,0) + " & !Quantidade & " where CodigoProduto=" & !codprod & " and CodigoFilial=" & nLocalEstoque)
                
               .MoveNext
         Wend
      End If
 End With
MovimentacaoEstoque = True
Exit Function
dldfjk:
MsgBox Err.Description & " MovimentacaoEstoque"

End Function
Function ZerarEstoqueProduto(cnConexao As ADODB.Connection, nCodigoProduto As Double, nQtEstoque As Currency, nCodigoTipoMovimentacao As Integer, nLojaAtual As Integer, nNumeroTransferencia As Integer) As Boolean
On Error GoTo sdhsjdhj
 
Dim nCodigoTipoMovimentacaoEstoque As Double
nCodigoTipoMovimentacaoEstoque = CriaDetalheMovimentacao(cnConexao, nCodigoTipoMovimentacao, CDbl(cNumeroTransferencia), nLojaAtual, 0)
If nCodigoTipoMovimentacaoEstoque = 0 Then
   Exit Function
End If

cnConexao.Execute "insert into itensmovestoque (codigo,codprod,data,quantidade,loja) values (" & _
                                 nCodigoTipoMovimentacaoEstoque & "," & nCodigoProduto & ",'" & Format(date, "mm/dd/yy") & "'," & _
                                 nEstoque & "," & nLojaAtual & ")"
 


ZerarEstoqueProduto = True


Exit Function
sdhsjdhj:
MsgBox Err.Description

End Function
Function ProcuraArquivos(fFile As FileListBox, cArquivo) As String
On Error GoTo sjhdsjh
          cAchou = "N"
          
          cCaminhoArquivo = Replace(CurDir & "\" & cArquivo & ".DIN", "\\", "\")
           
          DoEvents
          Me.enabled = False
          If Dir(cCaminhoArquivo) = UCase(cArquivo & ".DIN") Then
              
              ProcuraArquivos = cArquivo & ".DIN"
              status_processo = "Verificando arquivo " & cCaminhoArquivo & " - OK"
          Else
              ProcuraArquivos = "N"
              status_processo = "Verificando arquivo " & cCaminhoArquivo & " - NÃO LOCALIZADO"
          End If
          Me.enabled = True
                    
          Exit Function
sjhdsjh:
MsgBox Err.Description & " - ProcuraArquivos"
          
          
End Function

Function LerCadastrosNovos()
On Error GoTo SDJISDJK
Dim cNomeArquivoCadastro, cNomeArquivoItensGrade As String
nArquivoCad = FreeFile

cNomeArquivoCadastro = NomeCompletoDoArquivo(File1, "PRODUTO" & codigotransf & Format(datatransf, "ddmmyyyy"))
cNomeArquivoItensGrade = NomeCompletoDoArquivo(File1, "ITENSGRADE" & codigotransf & Format(datatransf, "ddmmyyyy"))

Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivoCadastro For Binary Access Read As #nArquivoCad
nArquivoItens = FreeFile

While Not EOF(nArquivoCad)
volta:
          cLinha = LerLinhas(nArquivoCad)
         
          Dim aDadosCad(1 To 17) As Variant
          nIndice = 1
          If Len(cLinha) > 0 Then
          
             If asc(cLinha) <> 0 Then
             cParte = ""
             For i = 1 To Len(cLinha) + 1
                cLetra = Mid(cLinha, i, 1)
                If cLetra <> ";" And i <= Len(cLinha) Then
                   If asc(cLetra) <> 0 Then
                      cParte = cParte + cLetra
                   End If
                Else
                   aDadosCad(nIndice) = cParte
                   cParte = ""
                   nIndice = nIndice + 1
                End If
            Next
         
            produtos.RecordSource = "select * from cadproduto where codigo=" & Val(aDadosCad(2)) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
            produtos.Refresh
            
            With produtos.Recordset
                 If produtos.Recordset.RecordCount = 0 Then
                   .AddNew
                 End If
                 !Codigo = Val(aDadosCad(2))
                 !Nome = Trim(aDadosCad(4))
                 !DATACAD = CDate(aDadosCad(8))
                 !grade = IIf(Trim(aDadosCad(9)) = "Falso", False, True)
                 !COR = IIf(Trim(aDadosCad(10)) = "Falso", False, True)
                 !Grupo = Trim(aDadosCad(12))
                 !subgrupo = Trim(aDadosCad(13))
                 ![tributaçãoicms] = Trim(aDadosCad(15))
                 !Percentualdeicms = IIf(Len(Trim(aDadosCad(16))) <= 0 Or IsNumeric(Trim(aDadosCad(16))) = False, "17", Trim(aDadosCad(16)))
                 If IsNull(Trim(aDadosCad(16))) = False And Val(Trim(aDadosCad(16))) > 0 Then
                        adoGeral.RecordSource = "SELECT * FROM aliquotas WHERE icms=" & Trim(aDadosCad(16))
                        adoGeral.Refresh
                        If adoGeral.Recordset.RecordCount > 0 Then
                            !codaliquota = adoGeral.Recordset!Codigo
                        End If
                 Else
                        adoGeral.RecordSource = "SELECT * FROM aliquotas WHERE icms=17"
                        adoGeral.Refresh
                        If adoGeral.Recordset.RecordCount > 0 Then
                            !codaliquota = adoGeral.Recordset!Codigo
                        End If
                 End If
                 !Loja = Form1.lojaAtual.Recordset!Codigo
                 !feito = 1
                 .Update
            End With
            RecCad.text = RecCad.text & Val(aDadosCad(2)) & "-" & Trim(aDadosCad(4)) & Chr(13) & Chr(10)
            
            'Ver itens da grade
            
            
            Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivoItensGrade For Binary Access Read As #nArquivoItens
            While Not EOF(nArquivoItens)
                  Dim aDadosItensGrade(1 To 10) As Variant
                  cLinha = LerLinhas(nArquivoItens)
                  nIndice = 1
                  If Len(cLinha) > 0 Then
                     If asc(cLinha) <> 0 Then
                        cParte = ""
                        For i = 1 To Len(cLinha) + 1
                            cLetra = Mid(cLinha, i, 1)
                            If cLetra <> ";" And i <= Len(cLinha) Then
                               If asc(cLetra) <> 0 Then
                                  cParte = cParte + cLetra
                               End If
                            Else
                               aDadosItensGrade(nIndice) = cParte
                               cParte = ""
                               nIndice = nIndice + 1
                            End If
                        Next
 
                        If Trim(aDadosItensGrade(1)) = Trim(Val(aDadosCad(1))) Then
                            ItensGrade.RecordSource = "select * from itensgradeproduto where chavelojaorigem =" & Int(Trim(aDadosItensGrade(10))) & "  and loja = " & Form1.lojaAtual.Recordset!Codigo
                            ItensGrade.Refresh
                            nNumeroReg = ItensGrade.Recordset.RecordCount
                            With ItensGrade.Recordset
                                
                                 If .RecordCount = 0 Then
                                    .AddNew
                                 End If
                                 !Codigo = produtos.Recordset!CHAVEUNICA
                                 !COR = Trim(aDadosItensGrade(3))
                                 !codicorprod = Trim(aDadosItensGrade(2))
                                 !Tamanho = Trim(aDadosItensGrade(4))
                                 !codbarraint = Trim(aDadosItensGrade(7))
                                 !chavelojaorigem = Int(Trim(aDadosItensGrade(10)))
                                 !Loja = Form1.lojaAtual.Recordset!Codigo
                                 !jafeito = "S"
                                 .Update
                            End With
                            
                            If nNumeroReg = 0 Then
                               With tabelaativa.Recordset
                                    .MoveFirst
                                    With itenstabpreco.Recordset
                                         .AddNew
                                         !Codigo = tabelaativa.Recordset!CHAVEUNICA
                                         !codigoproduto = ItensGrade.Recordset!CHAVEUNICA
                                         !precovenda = 0
                                         .Update
                                    End With
                               End With
                            End If
                            
                        End If
                     End If
                  End If
                  
                  
            Wend
            Close #nArquivoItens
            
            
         End If
         End If
         
         
Wend



Exit Function
SDJISDJK:
MsgBox Err.Description & "- LerCadastrosNovos"

End Function
Function LerArquivoDeDados(cNomeArquivo As String) As Integer
    On Error GoTo dfkdfjk
nArquivoDados = FreeFile



Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivo For Binary Access Read As #nArquivoDados
cLinha = LerLinhas(nArquivoDados)
 

Dim aDadosTransf(1 To 8) As Variant
nIndice = 1
If Len(cLinha) > 0 Then
   cParte = ""
   For i = 1 To Len(cLinha) + 1
       cLetra = Mid(cLinha, i, 1)
       If cLetra <> ";" And i <= Len(cLinha) Then
          cParte = cParte + cLetra
       Else
          aDadosTransf(nIndice) = cParte
          cParte = ""
          nIndice = nIndice + 1
       End If
  Next
End If

cLinhaDadosDestino = "LOJA DESTINO: " & aDadosTransf(4) & Chr(13) & Chr(10)
cLinhaDadosResponsavel = "RESPONSAVEL : " & aDadosTransf(5) & Chr(13) & Chr(10)
cLinhaDAdosMotorista = "MOTORISTA   : " & aDadosTransf(6) & Chr(13) & Chr(10)
cLinhaDadosCarro = "CARRO       : " & aDadosTransf(7) & Chr(13) & Chr(10)

With DADOSREC.Recordset
     
     !resposavel = aDadosTransf(5)
     !Motorista = aDadosTransf(6)
     !Carro = aDadosTransf(7)
     !temprodutonovo = aDadosTransf(8)
     .Update
End With


recMov.text = recMov.text + (cLinhaDadosDestino + cLinhaDadosResponsavel + cLinhaDAdosMotorista + cLinhaDadosCarro)
Close #nArquivoDados

LerArquivoDeDados = Int(aDadosTransf(8))

Exit Function
dfkdfjk:
MsgBox Err.Description & "- LerArquivoDeDados"


End Function

Function LerArquivoDeItem(cNomeArquivo As String)
On Error GoTo dfkjdfjk


nArquivoItens = FreeFile



Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivo For Binary Access Read As #nArquivoItens
recMov.text = recMov.text & "ITENS RECEBIDOS***************" & Chr(13) + Chr(10)

While Not EOF(nArquivoItens)
          cLinha = LerLinhas(nArquivoItens)
          Dim aDadosItens(1 To 8) As Variant
          nIndice = 1
          If Len(cLinha) > 0 Then
          
             If asc(cLinha) <> 0 Then
             cParte = ""
             For i = 1 To Len(cLinha) + 1
                cLetra = Mid(cLinha, i, 1)
                If cLetra <> ";" And i <= Len(cLinha) Then
                   If asc(cLetra) <> 0 Then
                      cParte = cParte + cLetra
                   End If
                Else
                   aDadosItens(nIndice) = cParte
                   cParte = ""
                   nIndice = nIndice + 1
                End If
            Next
       
                
                With ITENSMOVREC.Recordset
                    
                     .AddNew
                     
                     !Codigo = DADOSREC.Recordset!Codigo
                     !codigopai = aDadosItens(1)
                     !descricao = aDadosItens(2)
                     !Loja = Form1.lojaAtual.Recordset!Codigo
                     !codcor = aDadosItens(3)
                     !codtam = aDadosItens(4)
                     If Len(Trim(aDadosItens(5))) > 0 Then
                        !Quantidade = CCur(aDadosItens(5))
                     End If
                     If Len(Trim(aDadosItens(6))) > 0 Then
                        !Preco = CCur(aDadosItens(6))
                     End If
                     If Len(aDadosItens(7)) > 0 Then
                        !Total = CCur(aDadosItens(7))
                     End If
                     !chavelojaorigem = Int(aDadosItens(8))
                     .Update
                End With
                recMov.text = recMov.text & cLinha & Chr(10) & Chr(13)
                
                End If
          End If
Wend
Close #nArquivoItens

Exit Function
dfkjdfjk:

MsgBox Err.Description & " - LerArquivoDeItem"

End Function

Function NomeCompletoDoArquivo(fFile As FileListBox, cArquivo) As String
On Error GoTo skjdfjksd
          cAchou = ""
          For i = 0 To fFile.ListCount - 1
              If fFile.List(i) Like cArquivo & "*" Then
                 cAchou = "S"
                 NomeCompletoDoArquivo = fFile.List(i)
                 Exit Function
              End If
          Next
          NomeCompletoDoArquivo = cAchou
          Exit Function
skjdfjksd:
          MsgBox Err.Description & " - NomeCompletoDoArquivo"
          
End Function


Private Sub FlatBttn5_Click()
On Error GoTo skjsdkj
Dim aGrupo, aSubGrupo, aGrade, aTabGrade, aCores, aProdutos, aItensGrade  As Integer


If UCase(Dir(Dir1.Path & "\PRODUTO.din")) <> "PRODUTO.DIN" Then
   MsgBox "O Arquivo PRODUTO.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aProdutos = FreeFile
   Open Dir1.Path & "\produto.din" For Binary Access Read As #aProdutos
End If
 
If UCase(Dir(Dir1.Path & "\fornecedor.din")) <> "FORNECEDOR.DIN" Then
   MsgBox "O Arquivo FORNECEDOR.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
End If
If UCase(Dir(Dir1.Path & "\fornecproduto.din")) <> "FORNECPRODUTO.DIN" Then
   MsgBox "O Arquivo FORNECPRODUTO.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
End If
If UCase(Dir(Dir1.Path & "\ITENSGRADE.din")) <> "ITENSGRADE.DIN" Then
   MsgBox "O Arquivo ITENSGRADE.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aItensGrade = FreeFile
   Open Dir1.Path & "\itensgrade.din" For Binary Access Read As #aItensGrade
End If
If UCase(Dir(Dir1.Path & "\GRUPO.din")) <> "GRUPO.DIN" Then
   MsgBox "O Arquivo GRUPO.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
    aGrupo = FreeFile
   Open Dir1.Path & "\grupo.din" For Binary Access Read As #aGrupo
End If
If UCase(Dir(Dir1.Path & "\SUBGRUPO.din")) <> "SUBGRUPO.DIN" Then
   MsgBox "O Arquivo SUBGRUPO.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aSubGrupo = FreeFile
   Open Dir1.Path & "\subgrupo.din" For Binary Access Read As #aSubGrupo
End If

If UCase(Dir(Dir1.Path & "\GRADE.din")) <> "GRADE.DIN" Then
   MsgBox "O Arquivo GRADE.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aGrade = FreeFile
   Open Dir1.Path & "\grade.din" For Binary Access Read As #aGrade
End If


If UCase(Dir(Dir1.Path & "\TABGRADE.din")) <> "TABGRADE.DIN" Then
   MsgBox "O Arquivo TABGRADE.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aTabGrade = FreeFile
   Open Dir1.Path & "\tabgrade.din" For Binary Access Read As #aTabGrade
End If

If UCase(Dir(Dir1.Path & "\CORES.din")) <> "CORES.DIN" Then
   MsgBox "O Arquivo CORES.DIN necessário para a recepção estA faltando. Favor Repetir o processo de Exportação", vbInformation, "Falha na Recepção"
   Exit Sub
Else
   aCores = FreeFile
   Open Dir1.Path & "\cores.din" For Binary Access Read As #aCores
   
End If

'Converter Grupos e Subgrupo

grupos.Refresh


      
      
              While Not EOF(aGrupo)
                        Dim cLinha As String
                        cLinha = LerLinhas(aGrupo)
                        Dim aDadosGrupo(1 To 4) As Variant
                        nIndice = 1
                        If Len(cLinha) > 0 Then
                           
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosGrupo(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           If asc(aDadosGrupo(1)) > 0 Then
                              grupos.Recordset.AddNew
                              grupos.Recordset!Codigo = aDadosGrupo(1)
                              grupos.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                              grupos.Recordset!chaveligacao = aDadosGrupo(4)
                              grupos.Recordset!descricao = Trim(aDadosGrupo(3))
                              grupos.Recordset.Update
                           End If
                         End If
              Wend
      
'Subgrupo
      
              While Not EOF(aSubGrupo)
                        
                        cLinha = LerLinhas(aSubGrupo)
                        Dim aDadosSubGrupo(1 To 4) As Variant
                        nIndice = 1
                        If Len(cLinha) > 0 Then
                            
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosGrupo(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           DoEvents
                           '1 - Codigo do Grupo
                           '2 - Codigo do Sub Grupo
                           '3 - Descricao
                           '4 - Chave Unica
                           subgrupos.Refresh
                        
                           If asc(aDadosGrupo(1)) > 0 Then
                              grupos.RecordSource = "select * from grupo where chaveligacao=" & Val(aDadosGrupo(1))
                              grupos.Refresh
                              If grupos.Recordset.RecordCount > 0 Then
                                 subgrupos.Recordset.AddNew
                                 subgrupos.Recordset!Codigo = Trim(aDadosGrupo(2))
                                 subgrupos.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                                 subgrupos.Recordset!CODGRUPO = grupos.Recordset!CHAVEUNICA
                                 subgrupos.Recordset!chaveligacao = aDadosGrupo(4)
                                 subgrupos.Recordset!descricao = Trim(aDadosGrupo(3))
                                 subgrupos.Recordset.Update
                              End If
                           End If
                        End If
              Wend
      
      
      'Grade
      grade.Refresh
      
               While Not EOF(aGrade)
                        
                        cLinha = LerLinhas(aGrade)
                        Dim aDadosGrade(1 To 4) As Variant
                        nIndice = 1
                        If Len(cLinha) > 1 Then
                            
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosGrade(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           
                           '1 - Codigo da Grade
                           '2 - Loja
                           '3 - Descricao
                           '4 - Chave Unica
                           
                           grade.Recordset.AddNew
                           grade.Recordset!Codigo = aDadosGrade(1)
                           grade.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                           grade.Recordset!chaveligacao = aDadosGrade(4)
                           grade.Recordset!descricao = Trim(aDadosGrade(3))
                           grade.Recordset.Update
                         End If
              Wend
      
      
            'Write #nGrade, grades.Recordset!codigo & " ; " & nLojaDestino & " ; " & grades.Recordset!descricao & " ; " & nCodigoGradeDestino
            'Write #nTabGrade, nCodigoGradeDestino & " ; " & !sequencia & " ; " & !tamanho
                                       
                        
'Tab de Grades
      
      
                        '1 - Codigo da Grade
                        '2 - sequencia
                        '3 - tamanho
      
      
              While Not EOF(aTabGrade)
              
                        
                        cLinha = LerLinhas(aTabGrade)
                         
                        nIndice = 1
                        If Len(cLinha) > 1 Then
                            
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosGrade(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           
                           
                           tabgrade.Refresh
                        
                           If asc(aDadosGrade(1)) > 0 Then
                              grade.RecordSource = "select * from grade where chaveligacao=" & Val(aDadosGrade(1))
                              grade.Refresh
                              If grade.Recordset.RecordCount > 0 Then
                                 tabgrade.Recordset.AddNew
                                 tabgrade.Recordset!Codigo = grade.Recordset!CHAVEUNICA
                                 tabgrade.Recordset!sequencia = aDadosGrade(2)
                                 tabgrade.Recordset!Tamanho = aDadosGrade(3)
                                 tabgrade.Recordset!feito = "S"
                                 tabgrade.Recordset.Update
                              End If
                           End If
                        End If
              Wend
            
      
'Cores

              '   Write #nCores, !codigo & " ; " & nLojaDestino & " ; "; !descricao

               cores.Refresh
      
               While Not EOF(aCores)
                        
                        cLinha = LerLinhas(aCores)
                        Dim aDadosCores(3) As Variant
                        nIndice = 1
                        If Len(cLinha) > 1 Then
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosCores(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           cores.Recordset.AddNew
                           cores.Recordset!Codigo = aDadosCores(1)
                           cores.Recordset!descricao = Trim(aDadosCores(3))
                           cores.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                           cores.Recordset.Update
                         End If
              Wend
      
      'Produtos

                    
                    '1 produtos2.Recordset!CHAVEUNICA
                    '2 xcodigo
                    '3 nCodigoLojaDestino
                    '4 xnome
                    '5 xminimo
                    '6 xcomissaoadicional
                    '7 xmargemdelucro
                    '8 xdatacad
                    '9 xgrade
                    '10 xCor
                    '11 xunidade
                    '12 xgrupo
                    '13 xsubgrupo
                    '14 xultimopreco
                    '15 xtributacao
                    '16 xAliquota
                    '17 xdetautpreco

               produtos.Refresh
      
               While Not EOF(aProdutos)
                        
                        DoEvents
                        cLinha = LerLinhas(aProdutos)
                        Dim aDadosProduto(17) As Variant
                        nIndice = 1
                        If Len(cLinha) > 1 Then
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosProduto(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           produtos.Recordset.AddNew
                           produtos.Recordset!chaveligacao = aDadosProduto(1)
                           produtos.Recordset!Codigo = Trim(aDadosProduto(2))
                           produtos.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
                           ReceberArquivos.Caption = "Processando " & Trim(aDadosProduto(4))
                           produtos.Recordset!Nome = Trim(aDadosProduto(4))
                           
                           produtos.Recordset!minimo = CCur(IIf(Len(Trim(aDadosProduto(5))) = 0, 0, aDadosProduto(5)))
                           produtos.Recordset!ComissaoAdicional = CCur(IIf(Len(Trim(aDadosProduto(6))) = 0, 0, aDadosProduto(6)))
                           
                           produtos.Recordset!margemdelucro = CCur(IIf(Len(Trim(aDadosProduto(7))) = 0, 0, aDadosProduto(7)))
                           produtos.Recordset!DATACAD = date
                           produtos.Recordset!grade = IIf(Len(Trim(aDadosProduto(9)) = 0), 0, 1)
                           produtos.Recordset!COR = IIf(Len(Trim(aDadosProduto(10)) = 0), 0, 1)
                           produtos.Recordset!Unidade = Trim(aDadosProduto(11))
                           
                           produtos.Recordset!Grupo = Trim(aDadosProduto(12))
                           produtos.Recordset!subgrupo = Trim(aDadosProduto(13))
                           
                           grupos.RecordSource = "select * from grupo where codigo=" & Val(Trim(aDadosProduto(12))) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
                           grupos.Refresh
                           If grupos.Recordset.RecordCount > 0 Then
                              nChaveGrupo = grupos.Recordset!CHAVEUNICA
                              subgrupos.RecordSource = "select * from subgrupo where codgrupo=" & nChaveGrupo & " and codigo='" & Trim(Trim(aDadosProduto(13))) & "'"
                              subgrupos.Refresh
                              If subgrupos.Recordset.RecordCount > 0 Then
                                 nIdSuGrupo = subgrupos.Recordset!CHAVEUNICA
                                 produtos.Recordset!idsubgrupo = nIdSuGrupo
                              End If
                           End If
                           produtos.Recordset!ultimopreco = CCur(IIf(Len(Trim(aDadosProduto(14))) = 0, 0, aDadosProduto(14)))
                           
                           produtos.Recordset![tributaçãoicms] = Trim(aDadosProduto(15))
                           
                           produtos.Recordset!codaliquota = Trim(aDadosProduto(16))
                           
                           
                           produtos.Recordset!feito = 1
                           produtos.Recordset.Update
                           
                           
                         End If
              Wend
      
      
      
      
      
       'Itens da Grade
       '1 produtos2.Recordset!CHAVEUNICA
       '2 codicorprod
       '3 COR
       '4 tamanho
       '5 precovenda
       '6 precocompra
       '7 CODBARRAINT
       '8 codbarraforn
       '9 referencia
              ItensGrade.Refresh
       
              While Not EOF(aItensGrade)
                        
                        cLinha = LerLinhas(aItensGrade)
                        Dim aDadosItensGrade(1 To 9) As Variant
                        nIndice = 1
                        If Len(cLinha) > 0 Then
                            
                           cParte = ""
                           For i = 1 To Len(cLinha) + 1
                               cLetra = Mid(cLinha, i, 1)
                               If cLetra <> ";" And i <= Len(cLinha) Then
                                  cParte = cParte + cLetra
                               Else
                                  aDadosItensGrade(nIndice) = cParte
                                  cParte = ""
                                  nIndice = nIndice + 1
                               End If
                           Next
                           
                          
                           
                        
                           If asc(aDadosItensGrade(1)) > 0 Then
                              produtos.RecordSource = "select * from cadproduto where chaveligacao=" & Val(aDadosItensGrade(1))
                              produtos.Refresh
                              ReceberArquivos.Caption = "Processando " & produtos.Recordset!Nome
                              If produtos.Recordset.RecordCount > 0 Then
                                 ItensGrade.Recordset.AddNew
                                 ItensGrade.Recordset!Codigo = produtos.Recordset!CHAVEUNICA
                                 ItensGrade.Recordset!codicorprod = aDadosItensGrade(2)
                                 ItensGrade.Recordset!COR = aDadosItensGrade(3)
                                 ItensGrade.Recordset!Tamanho = aDadosItensGrade(4)
                                 ItensGrade.Recordset!precovenda = CCur(IIf(Len(Trim(aDadosItensGrade(5))) = 0, 0, aDadosItensGrade(5)))
                                 
                                 ItensGrade.Recordset!precocompra = CCur(IIf(Len(Trim(aDadosItensGrade(6))) = 0, 0, aDadosItensGrade(6)))
                                 ItensGrade.Recordset!codbarraint = aDadosItensGrade(7)
                                 ItensGrade.Recordset!codbarraforn = aDadosItensGrade(8)
                                 ItensGrade.Recordset!Referencia = aDadosItensGrade(9)
                                 subgrupos.Recordset.Update
                              End If
                           End If
                        End If
              Wend
      
      
      
        MsgBox "Recepção de Dados Concluida", vbInformation, "Recepção de Dados"
      Exit Sub
     


Exit Sub
skjsdkj:
MsgBox Err.Description


End Sub
Function SeparaCampos(cLinha As String, nNumeroDeCampos As Integer) As Variant
On Error GoTo SKJSDKJSD
                           
                           SeparaCampos = aDados
Exit Function
SKJSDKJSD:
MsgBox Err.Description


End Function
Private Sub FlatBttn2_Click()
Unload Me
End Sub




Private Sub Form_Activate()
On Error GoTo dfkjdfkj

    DADOSREC.Refresh
    ITENSMOVREC.Refresh
    produtos.Refresh
    ItensGrade.Refresh
    tabelaativa.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & RetornaCodigoLojaMatriz()
    tabelaativa.Refresh
    itenstabpreco.Refresh
    SSTab1.Tab = 0
    
    'LEMBRA DE VOLTAR PARA A LOJA ATUAL
    nLojaAtual_Transferencias = Form1.lojaAtual.Recordset!Codigo
    If IsNull(Form1.lojaAtual.Recordset!filialpadrao) Then
        MsgBox "Defina um filial padrão no cadastro de lojas", vbExclamation
        Unload Me
        Exit Sub
    End If
    
    nFilial_Transferencias = IIf(IsNull(Form1.lojaAtual.Recordset!filialpadrao), 0, Form1.lojaAtual.Recordset!filialpadrao)
    
    If nFilial_Transferencias = 0 Then
        MsgBox "Não foi definido um local de estoque padrão para esta loja", vbExclamation
        Unload Me
        Exit Sub
    End If
    
    
    LimparArquivosDIN
    
    If Len(Trim(PastaAutomatica)) > 0 Then
       Dir1.Path = PastaAutomatica
       SelecionaTodos
       FlatBttn1_Click
       PastaAutomatica = ""
    End If
    
Exit Sub
dfkjdfkj:
MsgBox Err.Description

End Sub


Sub ListaPrecosDoProduto(nCodigoTransferencias As String, nChaveUnicaProduto As Double)
On Error GoTo kdsjdksj

 
Dim tmp_recordset_tabelas As New ADODB.Recordset
 
Dim tmp_recordset_precos As New ADODB.Recordset
Dim tmpRecordset As New ADODB.Recordset

Dim nPreco As Currency
Dim cNomeTabela As String
Dim nCodigoTabela As Integer
Set tmp_recordset_tabelas = MontaRecordSetApartirDoArquivoXML("TABELADEPRECO", nCodigoTransferencias)

Set tmp_recordset_precos = MontaRecordSetApartirDoArquivoXML("ITENSTABELAdePRECO", nCodigoTransferencias)

tmpRecordset.Fields.Append "Tabela", adVarChar, 100
tmpRecordset.Fields.Append "Preco", adCurrency, 5

 
tmpRecordset.Open "", , adOpenStatic, adLockBatchOptimistic
 
 
 
 With tmp_recordset_precos
      If .RecordCount > 0 Then
      .MoveFirst
      .Find ("codigoproduto=" & nChaveUnicaProduto)
      If Not .EOF Then
         While Not .EOF
               If nChaveUnicaProduto = !codigoproduto Then
                  nPreco = IIf(IsNull(!precovenda), 0, !precovenda)
                  nCodigoTabela = !Codigo
                  With tmp_recordset_tabelas
                       .MoveFirst
                       .Find ("chaveunica=" & nCodigoTabela)
                       If Not .EOF Then
                          cNomeTabela = !descricao
                       End If
                  End With
         
                  tmpRecordset.AddNew
                  tmpRecordset!tabela = cNomeTabela
                  tmpRecordset!Preco = nPreco
                End If
                .MoveNext
         Wend
         
         
      End If
      End If
 End With
Set gridPrecos.DataSource = tmpRecordset

Exit Sub
kdsjdksj:
MsgBox Err.Description
 
End Sub


Private Sub Form_Load()
dDaoDinnamus.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoDinnamus.FechaConexaoUniversal , True
End Sub

Private Sub gridconfirmacao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And gridconfirmacao.Col = 5 Then
   GravaAlteracoesGridConfirmacao
End If
End Sub
Private Sub GravaAlteracoesGridConfirmacao()
On Error GoTo SDKSKJK


   With dadosrec2.Recordset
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
SDKSKJK:
MsgBox Err.Description


End Sub
Private Sub gridconfirmacao_LostFocus()
        GravaAlteracoesGridConfirmacao
End Sub

Private Sub gridconfirmacao_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
If dadosrec2.Recordset.AbsolutePosition > 0 Then
    ListaPrecosDoProduto RetornaNumeroTransferencia(TransfVerificar), dadosrec2.Recordset!chaveunicaprod
End If
End Sub

Private Sub TransfVerificar_Click()

 
    ListaItensDaTransferencia RetornaNumeroTransferencia(TransfVerificar), RetornaSituacaoTransferencia(TransfVerificar)
 
End Sub
Function RetornaSituacaoTransferencia(cLinha As String) As Integer
'On Error GoTo SDKSKJKJ
'1-VERIFICACAO PENDENTE
'2-VERIFICACAO OK
'3-RECEBIMENTO TOTAL
'4-RECEBIMENTO PARCIAL

If InStr(cLinha, "PENDENTE") Then
    RetornaSituacaoTransferencia = 1
ElseIf InStr(cLinha, "OK") Then
      RetornaSituacaoTransferencia = 2
ElseIf InStr(cLinha, "TOTAL") Then
      RetornaSituacaoTransferencia = 3
ElseIf InStr(cLinha, "PARCIAL") Then
      RetornaSituacaoTransferencia = 4
End If

 

End Function

Function RetornaNumeroTransferencia(cLinha As String) As String
'On Error

Dim nPos1 As Integer
Dim nPos2 As Integer
Dim cNumero As String

nPos1 = InStr(cLinha, "(")

nPos2 = InStr(cLinha, ")")

cNumero = Trim(Mid(cLinha, nPos1 + 2, nPos2 - nPos1 - 2))

RetornaNumeroTransferencia = cNumero

End Function
Private Sub TransfVerificar_GotFocus()
'On Error
    'ListaItensDaTransferencia RetornaNumeroTransferencia(TransfVerificar), RetornaSituacaoTransferencia(TransfVerificar)
End Sub
  
Sub ListaItensDaTransferencia(nCodigoTransferencias As String, nSituacaoTransferencias As Integer)

On Error GoTo djskdjskjd

If nCodigoTransferencias = "" Then
   Exit Sub
End If

TITULOGRIDCONF.Caption = "ITENS DA TRANSFERÊNCIA Nº ( " & nCodigoTransferencias & " )"
If nSituacaoTransferencias = 2 Then
   btConfirmaTrans.Caption = "FAZER NOVA VERIFICAÇÃO DA TRANSFERÊNCIA Nº ( " & nCodigoTransferencias & " )"
   btConfirmaTrans.Visible = True
ElseIf nSituacaoTransferencias = 1 Then
   btConfirmaTrans.Caption = "CONFIRMA QUANTIDADES DA TRANSFERÊNCIA Nº ( " & nCodigoTransferencias & " )"
   btConfirmaTrans.Visible = True
Else
   btConfirmaTrans.Caption = ""
   btConfirmaTrans.Visible = False
End If
Dim tmp_recordset As New ADODB.Recordset
 
Dim tmp_recordset_produtos As New ADODB.Recordset


Set tmp_recordset = MontaRecordSetApartirDoArquivoXML("ITENSGRADE", nCodigoTransferencias)

Set tmp_recordset_produtos = MontaRecordSetApartirDoArquivoXML("PRODUTO", nCodigoTransferencias)


AlimentaGrid tmp_recordset, tmp_recordset_produtos, nCodigoTransferencias, nSituacaoTransferencias

Exit Sub
djskdjskjd:
MsgBox Err.Description


End Sub
Function MontaRecordSetApartirDoArquivoXML(cNomeArquivo As String, nCodigoTrans As String) As ADODB.Recordset
On Error GoTo sdkskdjk

Dim cNomeArquivoNovo As String
 
cNomeArquivoNovo = Dir(Replace(UCase(cNomeArquivo) & Trim(nCodigoTrans) & "*.DIN", "\\", "\"))
Set MontaRecordSetApartirDoArquivoXML = XML_Para_Recordset(LerArquivo2(Replace(cNomeArquivoNovo, "\\", "\")))



Exit Function
sdkskdjk:
MsgBox Err.Description



End Function
Sub LimpaDadosTemporariosConfirmacao(nCodigoTransferencia As String)

Dim tmp_conn As New ADODB.Connection
 
tmp_conn.CursorLocation = adUseClient
tmp_conn.Open dadosrec2.ConnectionString
tmp_conn.Execute "delete from itensmovrec_aux where codigotransf =" & nCodigoTransferencia
tmp_conn.Close

End Sub
Function AlimentaGrid(rstGrid As ADODB.Recordset, rstProdutos As ADODB.Recordset, nCodigoTrans As String, nSituacaoTrans As Integer)
On Error GoTo sdkjskdjs

Dim tmp_conn As New ADODB.Connection
Dim tmpRecordsetGridConfirmacao As New ADODB.Recordset
Dim cNomeProduto As String
Dim nCodigoProduto As String

tmp_conn.CursorLocation = adUseClient
tmp_conn.Open dadosrec2.ConnectionString
 
If tmp_conn.Execute("select 1 from itensmovrec_aux where codigotransf=" & nCodigoTrans).RecordCount = 0 Then
   
   
   With rstGrid
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  nCodigoProduto = !Codigo
                  rstProdutos.MoveFirst
                  rstProdutos.Find ("CHAVEUNICA=" & nCodigoProduto)
                  cNomeProduto = rstProdutos!Nome
                  tmp_conn.Execute ("insert into itensmovrec_aux ( codigotransf, chaveunicaprod, descricao, tamanho, cor,  QtTransferida, QtRecebida,codigo) values (" & _
                   nCodigoTrans & "," & !CHAVEUNICA & ",'" & cNomeProduto & "','" & IIf(IsNull(!Tamanho), "", !Tamanho) & "','" & IIf(IsNull(!COR), "", !COR) & "'," & !Quantidade & "," & !Quantidade & "," & rstProdutos!Codigo & ")")
                   
                
                  .MoveNext
                  
            Wend
            
        End If
   End With
   
End If

tmp_conn.Close

dadosrec2.RecordSource = "select * from itensmovrec_aux where codigotransf =" & nCodigoTrans & " order by codigotransf"
dadosrec2.Refresh

'Set gridconfirmacao.DataSource = DADOSREC.Recordset

ListaPrecosDoProduto nCodigoTrans, dadosrec2.Recordset!chaveunicaprod
If nSituacaoTrans <> 1 Then
   gridconfirmacao.AllowUpdate = False
Else
   gridconfirmacao.AllowUpdate = True
End If

Exit Function
sdkjskdjs:
MsgBox Err.Description


End Function
 
 
Private Sub TransfVerificar_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error

ListaItensDaTransferencia RetornaNumeroTransferencia(TransfVerificar), RetornaSituacaoTransferencia(TransfVerificar)

End Sub

 
Function RetornaLocalEstoque_Transferencia(nCodigoTransf As Double) As Integer
On Error GoTo kjskjkj

Dim rstTeste As New ADODB.Recordset

Set rstTeste = MontaRecordSetApartirDoArquivoXML("DADOSTRANS", CStr(nCodigoTransf))

With rstTeste
     If .RecordCount > 0 Then
        RetornaLocalEstoque_Transferencia = rstTeste!LojaDestino
     End If
End With

Exit Function
kjskjkj:
MsgBox Err.Description
End Function

Function LimparArquivosDIN() As Boolean
On Error GoTo kjskjkj
Dim cArquivos As String
cArquivos = Dir("*.DIN", vbArchive)
While Len(Trim(cArquivos)) > 0
       If LCase(cArquivos) <> "pdrconexao.din" Then
          Kill cArquivos
       End If
       cArquivos = Dir
Wend


Exit Function
kjskjkj:
MsgBox Err.Description

End Function


