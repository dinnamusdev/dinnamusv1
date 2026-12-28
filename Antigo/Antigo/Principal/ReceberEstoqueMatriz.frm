VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form ReceberEstoque 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receber Transferência de Estoque"
   ClientHeight    =   7095
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9945
   Icon            =   "ReceberEstoqueMatriz.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   9945
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin TabDlg.SSTab SSTab1 
      Height          =   6690
      Left            =   165
      TabIndex        =   1
      Top             =   285
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   11800
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   14544110
      TabCaption(0)   =   "Arquivos de Dados"
      TabPicture(0)   =   "ReceberEstoqueMatriz.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "dadosmovest"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "File1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "itenstabpreco"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "ITENSMOVREC"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "DADOSREC"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "grupos"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "ItensGrade"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Frame1"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "subgrupos"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "grade"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "tabgrade"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "cores"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "produtos"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Frame2"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "FlatBttn1"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Frame5"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).ControlCount=   16
      TabCaption(1)   =   "Dados Recebido"
      TabPicture(1)   =   "ReceberEstoqueMatriz.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Command1"
      Tab(1).Control(1)=   "Frame3"
      Tab(1).Control(2)=   "Frame4"
      Tab(1).ControlCount=   3
      TabCaption(2)   =   "Dados Processados"
      TabPicture(2)   =   "ReceberEstoqueMatriz.frx":1D32
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      TabCaption(3)   =   "Dados Rejeitados"
      TabPicture(3)   =   "ReceberEstoqueMatriz.frx":1D4E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).ControlCount=   0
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
         Height          =   1770
         Left            =   4830
         TabIndex        =   13
         Top             =   3360
         Width           =   3510
         Begin VB.TextBox datatransf 
            Height          =   330
            Left            =   1530
            TabIndex        =   18
            Top             =   795
            Width           =   1830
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
            Left            =   720
            TabIndex        =   17
            Top             =   1245
            Width           =   2655
         End
         Begin VB.TextBox codigotransf 
            Height          =   330
            Left            =   1845
            TabIndex        =   16
            Top             =   375
            Width           =   1515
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
            TabIndex        =   20
            Top             =   30
            Width           =   3285
         End
         Begin VB.Label Label3 
            Caption         =   "Feita Dia "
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
            Left            =   630
            TabIndex        =   19
            Top             =   855
            Width           =   960
         End
         Begin VB.Label Label2 
            Caption         =   "Status"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   60
            TabIndex        =   15
            Top             =   1275
            Width           =   855
         End
         Begin VB.Label Label1 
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
            Left            =   225
            TabIndex        =   14
            Top             =   420
            Width           =   1875
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Cadastros Novos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5490
         Left            =   -70170
         TabIndex        =   10
         Top             =   435
         Width           =   4665
         Begin RichTextLib.RichTextBox RecCad 
            Height          =   5115
            Left            =   60
            TabIndex        =   11
            Top             =   285
            Width           =   4530
            _ExtentX        =   7990
            _ExtentY        =   9022
            _Version        =   393217
            Enabled         =   -1  'True
            TextRTF         =   $"ReceberEstoqueMatriz.frx":1D6A
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dados da Movimentação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5490
         Left            =   -74865
         TabIndex        =   8
         Top             =   450
         Width           =   4665
         Begin RichTextLib.RichTextBox recMov 
            Height          =   5115
            Left            =   60
            TabIndex        =   9
            Top             =   270
            Width           =   4530
            _ExtentX        =   7990
            _ExtentY        =   9022
            _Version        =   393217
            Enabled         =   -1  'True
            TextRTF         =   $"ReceberEstoqueMatriz.frx":1DEC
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
         Caption         =   "&Iniciar Recepção"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   5640
         Picture         =   "ReceberEstoqueMatriz.frx":1E6E
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5400
         Width           =   2160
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
         Height          =   2715
         Left            =   4815
         TabIndex        =   5
         Top             =   570
         Width           =   3150
         Begin VB.FileListBox File2 
            Height          =   1845
            Left            =   120
            Pattern         =   "DADOSTRANS*.DIN"
            TabIndex        =   12
            Top             =   255
            Width           =   2955
         End
      End
      Begin MSAdodcLib.Adodc produtos 
         Height          =   345
         Left            =   5610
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Begin MSAdodcLib.Adodc cores 
         Height          =   345
         Left            =   5595
         Top             =   2085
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Begin MSAdodcLib.Adodc tabgrade 
         Height          =   345
         Left            =   6060
         Top             =   2115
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Begin MSAdodcLib.Adodc grade 
         Height          =   345
         Left            =   5880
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Begin MSAdodcLib.Adodc subgrupos 
         Height          =   345
         Left            =   5355
         Top             =   2580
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Begin VB.Frame Frame1 
         Caption         =   "Informe a Localização dos Arquivos do Cadastro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5745
         Left            =   270
         TabIndex        =   2
         Top             =   570
         Width           =   4515
         Begin VB.DirListBox Dir1 
            Height          =   4815
            Left            =   150
            TabIndex        =   4
            Top             =   735
            Width           =   4200
         End
         Begin VB.DriveListBox Drive1 
            Height          =   315
            Left            =   150
            TabIndex        =   3
            Top             =   420
            Width           =   4200
         End
      End
      Begin MSAdodcLib.Adodc ItensGrade 
         Height          =   345
         Left            =   2310
         Top             =   4170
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
         Left            =   5925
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
         Left            =   1755
         Top             =   4800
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBFile       =   ""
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
         Left            =   1380
         Top             =   4650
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
         Left            =   2895
         Top             =   3210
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
         Left            =   960
         Pattern         =   "*.DIN"
         TabIndex        =   21
         Top             =   3600
         Visible         =   0   'False
         Width           =   2955
      End
      Begin MSAdodcLib.Adodc dadosmovest 
         Height          =   540
         Left            =   2880
         Top             =   3570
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
         Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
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
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn2 
      Height          =   270
      Left            =   4800
      TabIndex        =   0
      Top             =   4395
      Width           =   1035
      _ExtentX        =   1826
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
      TextColor       =   -2147483630
      Object.ToolTipText     =   ""
      MousePointer    =   1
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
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
      Left            =   8640
      Top             =   5520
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
Attribute VB_Name = "ReceberEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Dir1_Change()
On Error GoTo skjsdkj

File1.Path = Dir1.Path
File2.Path = Dir1.Path

Exit Sub
skjsdkj:

MsgBox Err.Description

Dir1.Path = "c:\"
Drive1.Drive = "C:\"

Resume Next

End Sub

Private Sub Drive1_Change()
On Error GoTo skjsdkj

Dir1.Path = Drive1.Drive

Exit Sub
skjsdkj:
MsgBox Err.Description
Dir1.Path = "c:\"
Drive1.Drive = "C:\"
Resume Next

End Sub


Function FiltrarArquivos()
On Error GoTo dfkjdjk






Exit Function
dfkjdjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub File2_GotFocus()
StatusTransferencia
End Sub

Private Sub File2_KeyPress(KeyAscii As Integer)
StatusTransferencia
End Sub


Private Sub StatusTransferencia()
On Error GoTo dkjdfjk

cNomeDoArquivo = File2.List(File2.ListIndex)
If Len(Trim(cNomeDoArquivo)) <> 0 Then


dDataTransf = Mid(Right(cNomeDoArquivo, 12), 1, 8)
datatransf = Mid(dDataTransf, 1, 2) & "/" & Mid(dDataTransf, 3, 2) & "/" & Mid(dDataTransf, 5, 4)
codigotransf = Mid(cNomeDoArquivo, 11, Len(cNomeDoArquivo) - 22)



DADOSREC.RecordSource = "select codigotransf,datatransf from dadosrecebidos where codigotransf=" & codigotransf
DADOSREC.Refresh
If DADOSREC.Recordset.RecordCount = 0 Then
   STATUS = "PENDENTE-NÃO RECEBIDA"
Else
    STATUS = "RECEBIDA EM " & DADOSREC.Recordset!datatransf
End If
End If
Exit Sub
dkjdfjk:
MsgBox Err.Description & " - StatusTransferencia"

Resume Next
End Sub

Private Sub File2_KeyUp(KeyCode As Integer, Shift As Integer)
StatusTransferencia
End Sub

Private Sub File2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
StatusTransferencia
End Sub

Private Sub FlatBttn1_Click()
On Error GoTo fdkdfjk


nArquivos = 0


 
cMensagem = ""

If STATUS Like "RECEBIDA*" Then
    MsgBox "Transferencia Já foi Recebida", vbInformation, "Receber Transferencia"
    Exit Sub
End If
cRet1 = ProcuraArquivos(File1, "DADOSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet1 = "N" Then
   cMensagem = cMensagem + " DADOSTRANS (AUSENTE)"
End If

cRet2 = ProcuraArquivos(File1, "CORES" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet2 = "N" Then
   cMensagem = cMensagem + " CORES (AUSENTE)"
End If

cRet3 = ProcuraArquivos(File1, "GRADE" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet3 = "N" Then
   cMensagem = cMensagem + " GRADE (AUSENTE)"
End If

cRet4 = ProcuraArquivos(File1, "GRUPO" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet4 = "N" Then
   cMensagem = cMensagem + " GRUPO (AUSENTE)"
End If

cRet5 = ProcuraArquivos(File1, "ITENSGRADE" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet5 = "N" Then
   cMensagem = cMensagem + " ITENSGRADE (AUSENTE)"
End If

cRet6 = ProcuraArquivos(File1, "ITENSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet6 = "N" Then
   cMensagem = cMensagem + " ITENSTRANS (AUSENTE)"
End If

cRet7 = ProcuraArquivos(File1, "PRODUTO" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet7 = "N" Then
   cMensagem = cMensagem + " PRODUTOS(AUSENTE)"
End If

cRet8 = ProcuraArquivos(File1, "SUBGRUPO" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet8 = "N" Then
   cMensagem = cMensagem + " SUBGRUPO (AUSENTE)"
End If

cRet9 = ProcuraArquivos(File1, "TABGRADE" & codigotransf & Format(datatransf, "ddmmyyyy"))
If cRet9 = "N" Then
   cMensagem = cMensagem + " TABGRADE (AUSENTE)"
End If



Dim cNomeArquivoDadosPrincipal As String
Dim cNomeArquivoItensMov As String

cNomeArquivoDadosPrincipal = NomeCompletoDoArquivo(File1, "DADOSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))
cNomeArquivoItensMov = NomeCompletoDoArquivo(File1, "ITENSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))


nPosPonto = Rat(cNomeArquivoDadosPrincipal, ".")
dDadosTrans = Mid(cNomeArquivoDadosPrincipal, 11, nPosPonto - 11)

dDataTransMissao = CDate(Mid(Right(dDadosTrans, 8), 1, 2) & "/" & Mid(Right(dDadosTrans, 8), 3, 2) & "/" & Mid(Right(dDadosTrans, 8), 5, 4))


nCodTransmissao = Left(dDadosTrans, Len(dDadosTrans) - 8)

DADOSREC.RecordSource = "select * from dadosrecebidos where codigotransf = " & nCodTransmissao & " and loja=" & Form1.lojaAtual.Recordset!codigo & " and feito='S'"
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
     !Data = Date
     !feito = "S"
     !Loja = Form1.lojaAtual.Recordset!codigo
     .Update
End With


recMov.Text = (cLinha1 & cLinha2)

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




MovimentacaoEstoque
SSTab1.Tab = 1


recMov.SetFocus
SSTab1.Tab = 1

Exit Sub
fdkdfjk:
MsgBox Err.Description & " FlatBttn1_Click"
Resume Next

End Sub
Function MovimentacaoEstoque() As Integer
On Error GoTo dldfjk

 dadosmovest.RecordSource = "select * from dadosmoviestoque where codigo=null"
 dadosmovest.Refresh
 
 ITENSMOVREC.RecordSource = "select * from ITENSMOVREC where codigo=" & DADOSREC.Recordset!codigo
 ITENSMOVREC.Refresh
 
 With dadosmovest.Recordset

      .AddNew
      !codmov = "16"
      !nomemov = "ENTRADA POR TRANSFERENCIA"
      !tipomov = "E"
      !Data = Date
      !feito = "S"
      .Update

      nCodigoMovimentacao = !codigo
 End With
itensmovest.RecordSource = "select * from itensmovestoque where codigo=null"
itensmovest.Refresh

 
 With ITENSMOVREC.Recordset
      If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
               itensgrade.RecordSource = "select * from itensgradeproduto where chavelojaorigem=" & !chavelojaorigem & " and loja=" & Form1.lojaAtual.Recordset!codigo
               itensgrade.Refresh
               If itensgrade.Recordset.RecordCount > 0 Then
                    If IsNull(itensgrade.Recordset!estoqueinicial) Then
                       itensgrade.Recordset!estoqueinicial = ITENSMOVREC.Recordset!Quantidade
                    Else
                        If IsNull(Form1.lojaAtual.Recordset!ZeraEstoqueNegativo) = False And Form1.lojaAtual.Recordset!ZeraEstoqueNegativo Then
                            If itensgrade.Recordset!estoqueinicial < 0 Then
                               With dadosmovest.Recordset
                                     .AddNew
                                     !codmov = "16"
                                     !nomemov = "AJUSTE DE ESTOQUE PARA A TRANSFERENCIA"
                                     !tipomov = "E"
                                     !Data = Date
                                     !feito = "S"
                                     .Update
                                End With
                                With itensmovest.Recordset
                                     .AddNew
                                     !codigo = dadosmovest.Recordset!codigo
                                     !codprod = itensgrade.Recordset!CHAVEUNICA
                                     !Descricao = ITENSMOVREC.Recordset!Descricao
                                     !codmov = "16"
                                     !nomemov = "AJUSTE DE ESTOQUE PARA A TRANSFERENCIA"
                                     !tipomov = "E"
                                     !Data = Date
                                     !Quantidade = Abs(itensgrade.Recordset!estoqueinicial)
                                     !Loja = Form1.lojaAtual.Recordset!codigo
                                     .Update
                                End With
                            End If
                            itensgrade.Recordset!estoqueinicial = 0
                            itensgrade.Recordset.Update
                            itensgrade.Recordset!estoqueinicial = itensgrade.Recordset!estoqueinicial + ITENSMOVREC.Recordset!Quantidade = itensgrade.Recordset!estoqueinicial + ITENSMOVREC.Recordset!Quantidade
                        Else
                           itensgrade.Recordset!estoqueinicial = itensgrade.Recordset!estoqueinicial + ITENSMOVREC.Recordset!Quantidade
                        End If
                     End If
                     itensgrade.Recordset.Update
                     With itensmovest.Recordset
                        .AddNew
                        !codigo = dadosmovest.Recordset!codigo
                        !codprod = itensgrade.Recordset!CHAVEUNICA
                        !Descricao = ITENSMOVREC.Recordset!Descricao
                        !codmov = "16"
                        !nomemov = "ENTRADA POR TRANSFERENCIA"
                        !tipomov = "E"
                        !Data = Date
                        !Quantidade = ITENSMOVREC.Recordset!Quantidade
                        !Preco = ITENSMOVREC.Recordset!Preco
                        !total = ITENSMOVREC.Recordset!total
                        !Loja = Form1.lojaAtual.Recordset!codigo
                        .Update
                     End With
               End If
               .MoveNext
         Wend
      End If
 End With
 

Exit Function
dldfjk:
MsgBox Err.Description & " MovimentacaoEstoque"
Resume Next
End Function
Function ProcuraArquivos(fFile As FileListBox, cArquivo) As String
On Error GoTo sjhdsjh
          cAchou = "N"
          For i = 0 To fFile.ListCount - 1
              If fFile.List(i) Like cArquivo & "*" Then
                 cAchou = "S"
                 ProcuraArquivos = cAchou
                 Exit Function
              End If
          Next
          ProcuraArquivos = cAchou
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
          
             If Asc(cLinha) <> 0 Then
             cParte = ""
             For i = 1 To Len(cLinha) + 1
                cLetra = Mid(cLinha, i, 1)
                If cLetra <> ";" And i <= Len(cLinha) Then
                   If Asc(cLetra) <> 0 Then
                      cParte = cParte + cLetra
                   End If
                Else
                   aDadosCad(nIndice) = cParte
                   cParte = ""
                   nIndice = nIndice + 1
                End If
            Next
         
            PRODUTOS.RecordSource = "select * from cadproduto where codigo=" & Val(aDadosCad(2)) & " and loja=" & Form1.lojaAtual.Recordset!codigo
            PRODUTOS.Refresh
            
            With PRODUTOS.Recordset
                 If PRODUTOS.Recordset.RecordCount = 0 Then
                   .AddNew
                 End If
                 !codigo = Val(aDadosCad(2))
                 !nome = Trim(aDadosCad(4))
                 !DATACAD = CDate(aDadosCad(8))
                 !grade = IIf(Trim(aDadosCad(9)) = "Falso", False, True)
                 !COR = IIf(Trim(aDadosCad(10)) = "Falso", False, True)
                 !grupo = Trim(aDadosCad(12))
                 !subgrupo = Trim(aDadosCad(13))
                 ![tributaçãoicms] = Trim(aDadosCad(15))
                 !Percentualdeicms = IIf(Len(Trim(aDadosCad(16))) <= 0 Or IsNumeric(Trim(aDadosCad(16))) = False, "17", Trim(aDadosCad(16)))
                 If IsNull(Trim(aDadosCad(16))) = False And Val(Trim(aDadosCad(16))) > 0 Then
                        adoGeral.RecordSource = "SELECT * FROM aliquotas WHERE icms=" & Trim(aDadosCad(16))
                        adoGeral.Refresh
                        If adoGeral.Recordset.RecordCount > 0 Then
                            !codaliquota = adoGeral.Recordset!codigo
                        End If
                 Else
                        adoGeral.RecordSource = "SELECT * FROM aliquotas WHERE icms=17"
                        adoGeral.Refresh
                        If adoGeral.Recordset.RecordCount > 0 Then
                            !codaliquota = adoGeral.Recordset!codigo
                        End If
                 End If
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !feito = 1
                 .Update
            End With
            RecCad.Text = RecCad.Text & Val(aDadosCad(2)) & "-" & Trim(aDadosCad(4)) & Chr(13) & Chr(10)
            
            'Ver itens da grade
            
            
            Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivoItensGrade For Binary Access Read As #nArquivoItens
            While Not EOF(nArquivoItens)
                  Dim aDadosItensGrade(1 To 10) As Variant
                  cLinha = LerLinhas(nArquivoItens)
                  nIndice = 1
                  If Len(cLinha) > 0 Then
                     If Asc(cLinha) <> 0 Then
                        cParte = ""
                        For i = 1 To Len(cLinha) + 1
                            cLetra = Mid(cLinha, i, 1)
                            If cLetra <> ";" And i <= Len(cLinha) Then
                               If Asc(cLetra) <> 0 Then
                                  cParte = cParte + cLetra
                               End If
                            Else
                               aDadosItensGrade(nIndice) = cParte
                               cParte = ""
                               nIndice = nIndice + 1
                            End If
                        Next
 
                        If Trim(aDadosItensGrade(1)) = Trim(Val(aDadosCad(1))) Then
                            itensgrade.RecordSource = "select * from itensgradeproduto where chavelojaorigem =" & Int(Trim(aDadosItensGrade(10))) & "  and loja = " & Form1.lojaAtual.Recordset!codigo
                            itensgrade.Refresh
                            nNumeroReg = itensgrade.Recordset.RecordCount
                            With itensgrade.Recordset
                                
                                 If .RecordCount = 0 Then
                                    .AddNew
                                 End If
                                 !codigo = PRODUTOS.Recordset!CHAVEUNICA
                                 !COR = Trim(aDadosItensGrade(3))
                                 !codicorprod = Trim(aDadosItensGrade(2))
                                 !tamanho = Trim(aDadosItensGrade(4))
                                 !codbarraint = Trim(aDadosItensGrade(7))
                                 !chavelojaorigem = Int(Trim(aDadosItensGrade(10)))
                                 !Loja = Form1.lojaAtual.Recordset!codigo
                                 !jafeito = "S"
                                 .Update
                            End With
                            
                            If nNumeroReg = 0 Then
                               With TABELAATIVA.Recordset
                                    .MoveFirst
                                    With itenstabpreco.Recordset
                                         .AddNew
                                         !codigo = TABELAATIVA.Recordset!CHAVEUNICA
                                         !codigoproduto = itensgrade.Recordset!CHAVEUNICA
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
Resume Next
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


recMov.Text = recMov.Text + (cLinhaDadosDestino + cLinhaDadosResponsavel + cLinhaDAdosMotorista + cLinhaDadosCarro)
Close #nArquivoDados

LerArquivoDeDados = Int(aDadosTransf(8))

Exit Function
dfkdfjk:
MsgBox Err.Description & "- LerArquivoDeDados"
Resume Next

End Function

Function LerArquivoDeItem(cNomeArquivo As String)
On Error GoTo dfkjdfjk


nArquivoItens = FreeFile



Open Dir1.Path & IIf(Len(Trim(Dir1.Path)) > 3, "\", "") & cNomeArquivo For Binary Access Read As #nArquivoItens
recMov.Text = recMov.Text & "ITENS RECEBIDOS***************" & Chr(13) + Chr(10)

While Not EOF(nArquivoItens)
          cLinha = LerLinhas(nArquivoItens)
          Dim aDadosItens(1 To 8) As Variant
          nIndice = 1
          If Len(cLinha) > 0 Then
          
             If Asc(cLinha) <> 0 Then
             cParte = ""
             For i = 1 To Len(cLinha) + 1
                cLetra = Mid(cLinha, i, 1)
                If cLetra <> ";" And i <= Len(cLinha) Then
                   If Asc(cLetra) <> 0 Then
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
                     
                     !codigo = DADOSREC.Recordset!codigo
                     !codigopai = aDadosItens(1)
                     !Descricao = aDadosItens(2)
                     !Loja = Form1.lojaAtual.Recordset!codigo
                     !codcor = aDadosItens(3)
                     !codtam = aDadosItens(4)
                     If Len(Trim(aDadosItens(5))) > 0 Then
                        !Quantidade = CCur(aDadosItens(5))
                     End If
                     If Len(Trim(aDadosItens(6))) > 0 Then
                        !Preco = CCur(aDadosItens(6))
                     End If
                     If Len(aDadosItens(7)) > 0 Then
                        !total = CCur(aDadosItens(7))
                     End If
                     !chavelojaorigem = Int(aDadosItens(8))
                     .Update
                End With
                recMov.Text = recMov.Text & cLinha & Chr(10) & Chr(13)
                
                End If
          End If
Wend
Close #nArquivoItens

Exit Function
dfkjdfjk:

MsgBox Err.Description & " - LerArquivoDeItem"
Resume Next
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
          Resume Next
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
                           If Asc(aDadosGrupo(1)) > 0 Then
                              grupos.Recordset.AddNew
                              grupos.Recordset!codigo = aDadosGrupo(1)
                              grupos.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                              grupos.Recordset!chaveligacao = aDadosGrupo(4)
                              grupos.Recordset!Descricao = Trim(aDadosGrupo(3))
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
                        
                           If Asc(aDadosGrupo(1)) > 0 Then
                              grupos.RecordSource = "select * from grupo where chaveligacao=" & Val(aDadosGrupo(1))
                              grupos.Refresh
                              If grupos.Recordset.RecordCount > 0 Then
                                 subgrupos.Recordset.AddNew
                                 subgrupos.Recordset!codigo = Trim(aDadosGrupo(2))
                                 subgrupos.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                                 subgrupos.Recordset!CODGRUPO = grupos.Recordset!CHAVEUNICA
                                 subgrupos.Recordset!chaveligacao = aDadosGrupo(4)
                                 subgrupos.Recordset!Descricao = Trim(aDadosGrupo(3))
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
                           grade.Recordset!codigo = aDadosGrade(1)
                           grade.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                           grade.Recordset!chaveligacao = aDadosGrade(4)
                           grade.Recordset!Descricao = Trim(aDadosGrade(3))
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
                        
                           If Asc(aDadosGrade(1)) > 0 Then
                              grade.RecordSource = "select * from grade where chaveligacao=" & Val(aDadosGrade(1))
                              grade.Refresh
                              If grade.Recordset.RecordCount > 0 Then
                                 tabgrade.Recordset.AddNew
                                 tabgrade.Recordset!codigo = grade.Recordset!CHAVEUNICA
                                 tabgrade.Recordset!sequencia = aDadosGrade(2)
                                 tabgrade.Recordset!tamanho = aDadosGrade(3)
                                 tabgrade.Recordset!feito = "S"
                                 tabgrade.Recordset.Update
                              End If
                           End If
                        End If
              Wend
            
      
'Cores

              '   Write #nCores, !codigo & " ; " & nLojaDestino & " ; "; !descricao

               Cores.Refresh
      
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
                           Cores.Recordset.AddNew
                           Cores.Recordset!codigo = aDadosCores(1)
                           Cores.Recordset!Descricao = Trim(aDadosCores(3))
                           Cores.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                           Cores.Recordset.Update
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

               PRODUTOS.Refresh
      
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
                           PRODUTOS.Recordset.AddNew
                           PRODUTOS.Recordset!chaveligacao = aDadosProduto(1)
                           PRODUTOS.Recordset!codigo = Trim(aDadosProduto(2))
                           PRODUTOS.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                           ReceberArquivos.Caption = "Processando " & Trim(aDadosProduto(4))
                           PRODUTOS.Recordset!nome = Trim(aDadosProduto(4))
                           
                           PRODUTOS.Recordset!minimo = CCur(IIf(Len(Trim(aDadosProduto(5))) = 0, 0, aDadosProduto(5)))
                           PRODUTOS.Recordset!comissaoadicional = CCur(IIf(Len(Trim(aDadosProduto(6))) = 0, 0, aDadosProduto(6)))
                           
                           PRODUTOS.Recordset!margemdelucro = CCur(IIf(Len(Trim(aDadosProduto(7))) = 0, 0, aDadosProduto(7)))
                           PRODUTOS.Recordset!DATACAD = Date
                           PRODUTOS.Recordset!grade = IIf(Len(Trim(aDadosProduto(9)) = 0), 0, 1)
                           PRODUTOS.Recordset!COR = IIf(Len(Trim(aDadosProduto(10)) = 0), 0, 1)
                           PRODUTOS.Recordset!Unidade = Trim(aDadosProduto(11))
                           
                           PRODUTOS.Recordset!grupo = Trim(aDadosProduto(12))
                           PRODUTOS.Recordset!subgrupo = Trim(aDadosProduto(13))
                           
                           grupos.RecordSource = "select * from grupo where codigo=" & Val(Trim(aDadosProduto(12))) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                           grupos.Refresh
                           If grupos.Recordset.RecordCount > 0 Then
                              nChaveGrupo = grupos.Recordset!CHAVEUNICA
                              subgrupos.RecordSource = "select * from subgrupo where codgrupo=" & nChaveGrupo & " and codigo='" & Trim(Trim(aDadosProduto(13))) & "'"
                              subgrupos.Refresh
                              If subgrupos.Recordset.RecordCount > 0 Then
                                 nIdSuGrupo = subgrupos.Recordset!CHAVEUNICA
                                 PRODUTOS.Recordset!idsubgrupo = nIdSuGrupo
                              End If
                           End If
                           PRODUTOS.Recordset!ultimopreco = CCur(IIf(Len(Trim(aDadosProduto(14))) = 0, 0, aDadosProduto(14)))
                           
                           PRODUTOS.Recordset![tributaçãoicms] = Trim(aDadosProduto(15))
                           
                           PRODUTOS.Recordset!codaliquota = Trim(aDadosProduto(16))
                           
                           
                           PRODUTOS.Recordset!feito = 1
                           PRODUTOS.Recordset.Update
                           
                           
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
              itensgrade.Refresh
       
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
                           
                          
                           
                        
                           If Asc(aDadosItensGrade(1)) > 0 Then
                              PRODUTOS.RecordSource = "select * from cadproduto where chaveligacao=" & Val(aDadosItensGrade(1))
                              PRODUTOS.Refresh
                              ReceberArquivos.Caption = "Processando " & PRODUTOS.Recordset!nome
                              If PRODUTOS.Recordset.RecordCount > 0 Then
                                 itensgrade.Recordset.AddNew
                                 itensgrade.Recordset!codigo = PRODUTOS.Recordset!CHAVEUNICA
                                 itensgrade.Recordset!codicorprod = aDadosItensGrade(2)
                                 itensgrade.Recordset!COR = aDadosItensGrade(3)
                                 itensgrade.Recordset!tamanho = aDadosItensGrade(4)
                                 itensgrade.Recordset!precovenda = CCur(IIf(Len(Trim(aDadosItensGrade(5))) = 0, 0, aDadosItensGrade(5)))
                                 
                                 itensgrade.Recordset!precocompra = CCur(IIf(Len(Trim(aDadosItensGrade(6))) = 0, 0, aDadosItensGrade(6)))
                                 itensgrade.Recordset!codbarraint = aDadosItensGrade(7)
                                 itensgrade.Recordset!codbarraforn = aDadosItensGrade(8)
                                 itensgrade.Recordset!Referencia = aDadosItensGrade(9)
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
Resume Next

End Sub
Function SeparaCampos(cLinha As String, nNumeroDeCampos As Integer) As Variant
On Error GoTo SKJSDKJSD
                           
                           SeparaCampos = aDados
Exit Function
SKJSDKJSD:
MsgBox Err.Description
Resume Next

End Function
Private Sub FlatBttn2_Click()
Unload Me
End Sub




Private Sub Form_Activate()
On Error GoTo dfkjdfkj

    DADOSREC.Refresh
    ITENSMOVREC.Refresh
    PRODUTOS.Refresh
    itensgrade.Refresh
    TABELAATIVA.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
    TABELAATIVA.Refresh
    itenstabpreco.Refresh
    
    
Exit Sub
dfkjdfkj:
MsgBox Err.Description
Resume Next
End Sub


