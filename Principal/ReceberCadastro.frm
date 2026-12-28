VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form ReceberCadastro 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receber Cadastro"
   ClientHeight    =   6540
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11700
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6540
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   6330
      Left            =   105
      TabIndex        =   0
      Top             =   45
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   11165
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   14544110
      TabCaption(0)   =   "Arquivos de Dados"
      TabPicture(0)   =   "ReceberCadastro.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label6"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "status"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "File1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "produtos"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "grade"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "subgrupos"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "cores"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "tabgrade"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "dadosmovest"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "itenstabpreco"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "ITENSMOVREC"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "DADOSREC"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "grupos"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "ItensGrade"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Command5"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Command4"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Command3"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Command2"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Frame8"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "FlatBttn1"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Frame2"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Frame1"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "status_leitura"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "btReceberTransf"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "TransfVerificar"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).ControlCount=   26
      TabCaption(1)   =   "Tab 1"
      TabPicture(1)   =   "ReceberCadastro.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label5"
      Tab(1).ControlCount=   1
      Begin VB.ListBox TransfVerificar 
         Height          =   1035
         ItemData        =   "ReceberCadastro.frx":0038
         Left            =   6315
         List            =   "ReceberCadastro.frx":003A
         TabIndex        =   24
         Top             =   3420
         Width           =   4980
      End
      Begin VB.CommandButton btReceberTransf 
         BackColor       =   &H00DDECEE&
         Caption         =   "Receber Cadastro na Loja"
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
         Left            =   6345
         MaskColor       =   &H00DDECEE&
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   4500
         Width           =   4995
      End
      Begin VB.TextBox status_leitura 
         Height          =   465
         Left            =   6315
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   22
         Top             =   5700
         Width           =   5010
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
         Height          =   5685
         Left            =   255
         TabIndex        =   11
         Top             =   435
         Width           =   2730
         Begin VB.DriveListBox Drive1 
            BackColor       =   &H00DDECEE&
            Height          =   315
            Left            =   150
            TabIndex        =   13
            Top             =   390
            Width           =   2475
         End
         Begin VB.DirListBox Dir1 
            BackColor       =   &H00DDECEE&
            Height          =   4815
            Left            =   150
            TabIndex        =   12
            Top             =   735
            Width           =   2475
         End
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
         Height          =   5700
         Left            =   3000
         TabIndex        =   9
         Top             =   435
         Width           =   3300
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
            Height          =   1245
            Left            =   60
            TabIndex        =   16
            Top             =   4335
            Width           =   3165
            Begin VB.TextBox codigotransf 
               Height          =   330
               Left            =   1545
               TabIndex        =   18
               Top             =   435
               Width           =   1515
            End
            Begin VB.TextBox datatransf 
               Height          =   330
               Left            =   1545
               TabIndex        =   17
               Top             =   765
               Width           =   1515
            End
            Begin VB.Label Label1 
               BackColor       =   &H00DDECEE&
               Caption         =   "Cadastro Nº "
               Height          =   255
               Left            =   255
               TabIndex        =   21
               Top             =   435
               Width           =   1875
            End
            Begin VB.Label Label3 
               BackColor       =   &H00DDECEE&
               Caption         =   "Enviada Dia "
               Height          =   255
               Left            =   270
               TabIndex        =   20
               Top             =   750
               Width           =   1335
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H0000FFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Detalhes do Arquivo"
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
               Top             =   60
               Width           =   2940
            End
         End
         Begin VB.FileListBox File2 
            BackColor       =   &H00DDECEE&
            Height          =   3990
            Left            =   150
            Pattern         =   "PRODUTO*.DIN"
            TabIndex        =   10
            Top             =   270
            Width           =   2985
         End
      End
      Begin VB.CommandButton FlatBttn1 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Verificar Cadastros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1005
         Left            =   6315
         Picture         =   "ReceberCadastro.frx":003C
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   2355
         Width           =   4980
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
         Height          =   1800
         Left            =   7020
         TabIndex        =   5
         Top             =   510
         Width           =   4290
         Begin VB.ListBox SELECIONADAS 
            Appearance      =   0  'Flat
            BackColor       =   &H00DDECEE&
            Height          =   1395
            ItemData        =   "ReceberCadastro.frx":0906
            Left            =   60
            List            =   "ReceberCadastro.frx":0908
            TabIndex        =   6
            Top             =   315
            Width           =   4185
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Cadastros SELECIONADA(S)"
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
            TabIndex        =   7
            Top             =   15
            Width           =   4035
         End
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
         Left            =   6345
         TabIndex        =   4
         Top             =   600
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
         Left            =   6345
         TabIndex        =   3
         Top             =   990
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
         Left            =   6345
         TabIndex        =   2
         Top             =   1380
         Width           =   600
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
         Left            =   6345
         TabIndex        =   1
         Top             =   1770
         Width           =   600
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
      Begin VB.FileListBox File1 
         Height          =   2235
         Left            =   510
         Pattern         =   "*.DIN"
         TabIndex        =   14
         Top             =   1305
         Visible         =   0   'False
         Width           =   2475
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
         Left            =   390
         TabIndex        =   26
         Top             =   5400
         Visible         =   0   'False
         Width           =   2820
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "S T A T U S"
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   390
         TabIndex        =   27
         Top             =   5160
         Visible         =   0   'False
         Width           =   2805
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00DDECEE&
         Caption         =   "STATUS RECEBIMENTO CADASTRO"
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
         Left            =   6315
         TabIndex        =   25
         Top             =   5430
         Width           =   5025
      End
      Begin VB.Label Label5 
         Height          =   270
         Left            =   -74820
         TabIndex        =   15
         Top             =   630
         Width           =   1215
      End
   End
End
Attribute VB_Name = "ReceberCadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btReceberTransf_Click()
 On Error GoTo dfjhdfjdfh
 
 Dim bNaoIniciaRecepcao As Boolean
 Dim clListaTransferencia As New Collection
 Dim clListaRetorno As New Collection
 Dim cCodigoFilial  As String
  
 'cCodigoFilial = InputBox("Informe o codigo da Filial de Destino", "Filial de Recepção")
 'If Not IsNumeric(cCodigoFilial) Then
 '   MsgBox "Não informado uma filial válida", vbExclamation
 '   Exit Sub
 'End If
    
  
 For i = 0 To TransfVerificar.ListCount - 1
   
    clListaTransferencia.Add ReceberEstoqueMatriz.RetornaNumeroTransferencia(TransfVerificar.List(i))
    
 
 Next
  
 If clListaTransferencia.Count > 0 Then
    Dim cNumeroTransferenciaRecebida  As String
    Dim cSituacaoRecebimento As String
    IniciaRecepcao clListaTransferencia, IIf(Form1.lojaAtual.Recordset.AbsolutePosition > 0, Form1.lojaAtual.Recordset!Codigo, 0), File1.Path
     
 Else
    MsgBox "Nao existem transferencias verificadas para serem RECEBIDAS", vbInformation, "Problemas do recebimento"
 End If
 
 status_leitura = ""
 
 Exit Sub
dfjhdfjdfh:
 MsgBox Err.Description
 Resume Next

End Sub
Function IniciaRecepcao(aListaTransferencias As Collection, nLojaRec As Integer, cCaminho As String, Optional nCodigoFilial As Integer) As Collection
On Error GoTo djsdkjsk

Dim conn_Universal As New ADODB.Connection
Dim clRetorno As New Collection



conn_Universal.CursorLocation = adUseClient
conn_Universal.Open "FILE NAME=cnxdinnamus.cnx"
conn_Universal.IsolationLevel = adXactReadUncommitted

conn_Universal.BeginTrans

For i = 1 To aListaTransferencias.Count
   If Not SincronizarCadastroBasicos(conn_Universal, aListaTransferencias(i), nLojaRec, Me, nCodigoFilial) Then
      GoTo erros
   End If
Next


If conn_Universal.Errors.Count > 0 Then
erros:
   conn_Universal.RollbackTrans
    
   MsgBox "Ocorreu(ram) erros durante o recebimento do(s) cadastros(s)", vbInformation, "FALHA NO RECEBIMENTO"
Else
   conn_Universal.CommitTrans
   MsgBox "Cadastro(s) recebido(s) com sucesso", vbInformation, "RECEBIMENTO OK"
End If

conn_Universal.Close

Set IniciaRecepcao = clRetorno

Exit Function
djsdkjsk:
MsgBox Err.Description
Resume Next
End Function

Private Sub Command2_Click()
SelecionaTodos
End Sub

Private Sub Command3_Click()
RemoveTodos
End Sub

Private Sub Command4_Click()
If Len(Trim(File2)) > 0 Then
    AdicionaItem (File2)
End If
End Sub

Private Sub Command5_Click()
RemoveItem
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

Private Sub File2_Click()
ReceberEstoqueMatriz.StatusTransferencia File2, Me
End Sub

Private Sub File2_GotFocus()
ReceberEstoqueMatriz.StatusTransferencia File2, Me
End Sub

Private Sub File2_KeyPress(KeyAscii As Integer)
ReceberEstoqueMatriz.StatusTransferencia , Me
End Sub

Sub RemoveTodos()
On Error GoTo kdjdksjk


         SELECIONADAS.Clear
 

Exit Sub
kdjdksjk:
MsgBox Err.Description
Resume Next
End Sub
Sub RemoveItem()
On Error GoTo dksjdksjk

If SELECIONADAS.ListCount > 0 And SELECIONADAS.ListIndex > -1 Then
   SELECIONADAS.RemoveItem (SELECIONADAS.ListIndex)
End If


Exit Sub
dksjdksjk:
MsgBox Err.Description
Resume Next
End Sub
Sub AdicionaItem(cItem As String)
On Error GoTo sjdhsjdhj

Dim bAchou As Boolean
For i = 0 To SELECIONADAS.ListCount
    If SELECIONADAS.List(i) = cItem Then
        
        bAchou = True
        Exit For
    End If
Next
If Not bAchou Then
   If ReceberEstoqueMatriz.StatusTransferencia(cItem) Then
      SELECIONADAS.AddItem (cItem)
   End If
End If


Exit Sub
sjdhsjdhj:
MsgBox Err.Description
Resume Next



End Sub
Sub SelecionaTodos()
On Error GoTo dsdsad

 
   For i = 0 To File2.ListCount - 1
       AdicionaItem (File2.List(i))
   Next
   
 


Exit Sub
dsdsad:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FlatBttn1_Click()
On Error GoTo fdkdfjk

TransfVerificar.Clear
Dim aRetornoDadosTransferencia
Dim cCodigoTransferencia As String
Dim nNumeroDeTransferenciaOK As Integer
nNumeroDeTransferenciaOK = 0
For ji = 0 To SELECIONADAS.ListCount - 1
    aRetornoDadosTransferencia = ReceberEstoqueMatriz.ExtraiDadosTransferencia(SELECIONADAS.List(ji))
    If IniciarProcedimentoDeVerificacao(CStr(aRetornoDadosTransferencia(0)), CDate(aRetornoDadosTransferencia(1))) Then
        'INICIA PROCEDIMENTO DE TRANSFERENCIA
        nNumeroDeTransferenciaOK = nNumeroDeTransferenciaOK + 1
        ExibeItensDaTransferencia (aRetornoDadosTransferencia(0))
        
    Else
       'TRANSFERENCIA NÃO RECEBIDA
    End If

Next
If nNumeroDeTransferenciaOK > 0 Then
    
   bIngnora = True
   TransfVerificar.Visible = True
   TransfVerificar.SetFocus
   
End If

Exit Sub

' limpar esse lixo abaixo

nArquivos = 0


 
cMensagem = ""




Dim cNomeArquivoDadosPrincipal As String
Dim cNomeArquivoItensMov As String

cNomeArquivoDadosPrincipal = ReceberEstoqueMatriz.NomeCompletoDoArquivo(File1, "DADOSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))
cNomeArquivoItensMov = ReceberEstoqueMatriz.NomeCompletoDoArquivo(File1, "ITENSTRANS" & codigotransf & Format(datatransf, "ddmmyyyy"))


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

nTemProdutoNovo = ReceberEstoqueMatriz.LerArquivoDeDados(cNomeArquivoDadosPrincipal)

If Len(cMensagem) > 0 And nTemProdutoNovo = 1 Then
    MsgBox Trim(cMensagem) + Chr(13) + Chr(10) + "Isto IMPOSSIBILITA a continuidade do procedimento. FAVOR REFAZER A TRANSMISSÃO", vbInformation, "Mensagem do Receptor"
    DADOSREC.Recordset.Delete
    Exit Sub
End If



 ReceberEstoqueMatriz.LerArquivoDeItem (cNomeArquivoItensMov)

If nTemProdutoNovo = 1 Then
   nRet = ReceberEstoqueMatriz.LerCadastrosNovos()
End If




'MovimentacaoEstoque
SSTab1.Tab = 1


recMov.SetFocus
SSTab1.Tab = 1

Exit Sub
fdkdfjk:
MsgBox Err.Description & " FlatBttn1_Click"
Resume Next


End Sub

Function IniciarProcedimentoDeVerificacao(nCodigoTransf As String, dDataTransf As Date) As Boolean
On Error GoTo sdsdjhsj
Dim bRetornoVerificacao, bRetornoValidacao

bRetornoVerificacao = VerificaAExistenciaDosArquivos(nCodigoTransf, dDataTransf)

If UBound(bRetornoVerificacao) + 1 = 1 Then
    
   MsgBox "O(S) ARQUIVO(S) ABAIXO : " & String(2, vbCrLf) & Trim(bRetornoVerificacao(0)) & String(1, vbCrLf) & "NÃO FOI(RAM) ENCONTRADO(S). FAVOR SOLICITAR O RE-ENVIO DA TRANSFERÊNCIA", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransf
   IniciarProcedimentoDeRecepcao = False
   Exit Function
Else
   'ibRetornoValidacao = ValidarArquivos(bRetornoVerificacao(1), CInt(nCodigoTransf))
   'If Not ibRetornoValidacao Then
   '   IniciarProcedimentoDeRecepcao = False
   '   Exit Function
   'End If
End If


IniciarProcedimentoDeVerificacao = True


Exit Function
sdsdjhsj:
MsgBox Err.Description
Resume Next
End Function


Function VerificaAExistenciaDosArquivos(cCodigoTransf As String, dDataTransf As Date) As Variant
On Error GoTo dhsdjsdhjs

Dim cMensagem As String
Dim cRet1 As String, cRet2 As String, cRet3 As String, cRet4 As String, cRet5 As String, cRet6 As String
Dim cRet7 As String, cRet8 As String, cRet9 As String, cRet10 As String, cRet11 As String, cRet12 As String, cRet13 As String, cRet14 As String, cRet15 As String

'cRet1 = ProcuraArquivos(File1, "DADOSTRANS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
'If cRet1 = "N" Then
'   cMensagem = cMensagem + "-DADOSTRANS " & vbCrLf
'End If

cRet2 = ProcuraArquivos(File1, "CORES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet2 = "N" Then
   cMensagem = cMensagem + "-CORES " & vbCrLf
End If

cRet3 = ProcuraArquivos(File1, "GRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet3 = "N" Then
   cMensagem = cMensagem + "-GRADE " & vbCrLf
End If

cRet4 = ProcuraArquivos(File1, "GRUPO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet4 = "N" Then
   cMensagem = cMensagem + "-GRUPO " & vbCrLf
End If

cRet5 = ProcuraArquivos(File1, "ITENSGRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet5 = "N" Then
   cMensagem = cMensagem + "-ITENSGRADE " & vbCrLf
End If

cRet6 = ProcuraArquivos(File1, "FORNECEDORES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet6 = "N" Then
   cMensagem = cMensagem + "-FORNECEDORES " & vbCrLf
End If

cRet7 = ProcuraArquivos(File1, "PRODUTO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet7 = "N" Then
   cMensagem = cMensagem + "-PRODUTOS" & vbCrLf
End If

cRet8 = ProcuraArquivos(File1, "SUBGRUPO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet8 = "N" Then
   cMensagem = cMensagem + "-SUBGRUPO " & vbCrLf
End If

cRet9 = ProcuraArquivos(File1, "TABGRADE" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet9 = "N" Then
   cMensagem = cMensagem + "-TABGRADE " & vbCrLf
End If

cRet10 = ProcuraArquivos(File1, "FABRICANTES" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet10 = "N" Then
   cMensagem = cMensagem + "-FABRICANTES " & vbCrLf
End If

cRet11 = ProcuraArquivos(File1, "FORNECEPRODUTOS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet11 = "N" Then
   cMensagem = cMensagem + "-FORNECEPRODUTOS " & vbCrLf
End If

cRet12 = ProcuraArquivos(File1, "TABELADEPRECO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet12 = "N" Then
   cMensagem = cMensagem + "-TABELADEPRECO " & vbCrLf
End If

cRet13 = ProcuraArquivos(File1, "ITENSTABELADEPRECO" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet13 = "N" Then
   cMensagem = cMensagem + "-ITENSTABELADEPRECO " & vbCrLf
End If

cRet14 = ProcuraArquivos(File1, "LOJAS" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet14 = "N" Then
   cMensagem = cMensagem + "-LOJAS " & vbCrLf
End If

cRet15 = ProcuraArquivos(File1, "ESTOQUEFILIAL" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
If cRet15 = "N" Then
   cMensagem = cMensagem + "-LOJAS " & vbCrLf
End If



'cRet15 = ProcuraArquivos(File1, "MESTRE_CRC" & cCodigoTransf & Format(dDataTransf, "ddmmyyyy"))
'If cRet15 = "N" Then
'   cMensagem = cMensagem + "-MESTRE_CRC " & vbCrLf
'End If

'VerificaAExistenciaDosArquivos =
If Len(Trim(cMensagem)) > 0 Then
    VerificaAExistenciaDosArquivos = Array(cMensagem)
Else
    Dim aNomesDosArquivos
    aNomesDosArquivos = Array(cRet1, cRet2, cRet3, cRet4, cRet5, cRet6, cRet7, cRet8, cRet9, cRet10, cRet11, cRet12, cRet13, cRet14, cRet15)
    VerificaAExistenciaDosArquivos = Array(cMensagem, aNomesDosArquivos)
End If


Exit Function
dhsdjsdhjs:
MsgBox Err.Description
Resume Next

End Function

Function ExibeItensDaTransferencia(nCodigoTransferencia As String)
On Error GoTo sksdjdkj


Dim cSituacaoTransferencia As String


 
If ReceberEstoqueMatriz.VerificaSituacaoConfirmacao(nCodigoTransferencia) = 1 Then
   cSituacaoTransferencia = "OK - VERIFICADA !"
ElseIf ReceberEstoqueMatriz.VerificaSituacaoConfirmacao(nCodigoTransferencia) = 2 Then
   cSituacaoTransferencia = "VERIFICAÇÃO PENDENTE "
ElseIf ReceberEstoqueMatriz.VerificaSituacaoConfirmacao(nCodigoTransferencia) = 3 Then
   cSituacaoTransferencia = "RECEBIDA TOTAL"
ElseIf ReceberEstoqueMatriz.VerificaSituacaoConfirmacao(nCodigoTransferencia) = 4 Then
   cSituacaoTransferencia = "RECEBIDA PARCIAL"
End If
TransfVerificar.AddItem ("TRANSFERÊNCIA ( " & nCodigoTransferencia & " )")
'LimpaDadosTemporariosConfirmacao nCodigoTransferencia




Exit Function
sksdjdkj:
MsgBox Err.Description
Resume Next

End Function

Private Sub TransfVerificar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next

 

End Sub


Sub ListaItensDaTransferencia(nCodigoTransferencias As String, nSituacaoTransferencias As Integer)

On Error GoTo djskdjskjd

If nCodigoTransferencias = "" Then
   Exit Sub
End If

TITULOGRIDCONF.Caption = "ITENS DA TRANSFERÊNCIA Nº ( " & nCodigoTransferencias & " )"
  
Set gridconfirmacao.DataSource = MontaRecordSetApartirDoArquivoXML("PRODUTO", nCodigoTransferencias)
 


 

Exit Sub
djskdjskjd:
MsgBox Err.Description
Resume Next

End Sub
Function MontaRecordSetApartirDoArquivoXML(cNomeArquivo As String, nCodigoTrans As String) As ADODB.Recordset
On Error GoTo sdkskdjk

Dim cNomeArquivoNovo As String
cNomeArquivoNovo = Dir(Replace(Dir1.Path & "\" & UCase(cNomeArquivo) & Trim(nCodigoTrans) & "*.DIN", "\\", "\"))

Set MontaRecordSetApartirDoArquivoXML = XML_Para_Recordset(LerArquivo(Dir1.Path & "\" & cNomeArquivoNovo, Me))



Exit Function
sdkskdjk:
MsgBox Err.Description
Resume Next


End Function


Function AlimentaGrid(rstProdutos As ADODB.Recordset, nCodigoTrans As String, nSituacaoTrans As Integer)
On Error GoTo sdkjskdjs


Set gridconfirmacao.DataSource = DADOSREC.Recordset

' ListaPrecosDoProduto nCodigoTrans, DADOSREC.Recordset!chaveunicaprod

If nSituacaoTrans <> 1 Then
   gridconfirmacao.AllowUpdate = False
Else
   gridconfirmacao.AllowUpdate = True
End If

Exit Function
sdkjskdjs:
MsgBox Err.Description
Resume Next

End Function


Function ValidarArquivos(aNomeDosArquivos As Variant, nCodigoTransferencia As Integer) As Boolean
On Error GoTo dsjdjsjhj

aRetornoVerificacaoTransf = ReceberEstoqueMatriz.VerificarSeTransferenciaEParaALojaAtual(CStr(nCodigoTransferencia))
If Not aRetornoVerificacaoTransf(0) Then
   MsgBox "A TRANSFERÊNCIA Nº ( " & nCodigoTransferencia & " )" & String(2, vbCrLf) & " NÃO FOI ENVIADA PARA ESTA LOJA" & vbCrLf & String(22, "=") & String(2, vbCrLf) & "FAVOR ENVIAR O DISQUETE PARA  " & String(2, vbCrLf) & "( " & UCase(aRetornoVerificacaoTransf(1)) & " )", vbInformation, "VALIDAÇÃO DA TRANSFERÊNCIA Nº " & nCodigoTransferencia
   ValidarArquivos = False
   Exit Function
End If
 
ValidarArquivos = True

Exit Function
dsjdjsjhj:
MsgBox Err.Description
Resume Next
End Function


Function SincronizarCadastroBasicos(conn_Universal As ADODB.Connection, nCodigoTransferencia As Integer, nLojaRec As Integer, Optional frmForm As Form, Optional nCodigoFilial As Integer) As Boolean
On Error GoTo fdfjhdjhf

Dim clTabelasBasicas As New Collection
'clTabelasBasicas.Add "CentroAdministrativo.CentroAdministrativo.CodigoCentroADM"
clTabelasBasicas.Add "Lojas.Lojas.Codigo"
clTabelasBasicas.Add "Filial.Filial.CodigoFilial"
clTabelasBasicas.Add "Grupo.Grupo.ChaveUnica"
clTabelasBasicas.Add "SubGrupo.SubGrupo.ChaveUnica"
clTabelasBasicas.Add "Cores.Cores.IdUnico"
clTabelasBasicas.Add "Fornecedores.Fornecedores.IdUnico"
clTabelasBasicas.Add "Fabricantes.Fabricante.IdUnico"
clTabelasBasicas.Add "Grade.Grade.IdUnico"
clTabelasBasicas.Add "TabGrade.ItensTabGrade.IdUnico"
clTabelasBasicas.Add "Produto.Cadproduto.Chaveunica"
clTabelasBasicas.Add "Itensgrade.ItensgradeProduto.Chaveunica"
clTabelasBasicas.Add "TabelaDePreco.TabelaDePreco.IdUnico"
clTabelasBasicas.Add "ItensTabeladePreco.ItensTabelaPreco.ChaveUnica"
clTabelasBasicas.Add "FORNECEPRODUTOS.FORNECEPRODUTO.ChaveUnica"
clTabelasBasicas.Add "EstoqueFilial.EstoqueFilial.id"

Dim cNomeArquivo As String

Dim cNomeTabela As String
Dim cNomeCampo As String

Dim cChaveConsulta As String
Dim cStringSQL As String
Dim tmp_rst_Origem As New ADODB.Recordset
Dim tmp_rst_Destino As New ADODB.Recordset
Dim bCampoChaveUnica As Boolean
 
If nLojaRec = 0 Then
   nLojaRec = ReceberCadastro_RetornaLojaPrincipal(CStr(nCodigoTransferencia))
End If
 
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
                       
                      For j = 0 To tmp_rst_Origem.Fields.Count - 1
                          If tmp_rst_Origem.Fields(j).Properties(5).Value = True Then
                             cNomeChaveUnica = tmp_rst_Origem.Fields(j).name
                             cValorChaveUnica = tmp_rst_Origem.Fields(j).Value
                             Exit For
                          End If
                      Next
                      
                      If Not frmForm Is Nothing Then
                         DoEvents
                         frmForm.status_leitura = "Registro :" & Trim(CStr(.AbsolutePosition)) & "/" & Trim(CStr(.RecordCount))
                      End If
                      If Len(Trim(cNomeChaveUnica)) = 0 Then
                         MsgBox "Foi encontrado uma inconsistencia na tabela " & cNomeTabela & String(2, vbCrLf) & "Favor solicitar um sincronismo para o deposito" & String(2, vbCrLf) & "Esta Transferência não será recebida, enquanto a pendencia não for resolvida", vbInformation
                         SincronizarCadastroBasicos = False
                         Exit Function
                      End If
                      cStringSQL = "select * from " & cNomeTabela & " where " & cNomeChaveUnica & "=" & cValorChaveUnica
                      If conn_Universal.Execute(cStringSQL).RecordCount = 0 Then
                         cString = ReceberEstoqueMatriz.MontaStringInsert(tmp_rst_Origem, cNomeTabela, nLojaRec, conn_Universal, nCodigoFilial)
                      Else
                         cString = ReceberEstoqueMatriz.MontaStringUpdate(tmp_rst_Origem, cNomeTabela, conn_Universal, cNomeChaveUnica, cValorChaveUnica)
                      End If
                      conn_Universal.Execute cString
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
MsgBox Err.Description
Resume Next
End Function
Function ReceberCadastro_RetornaLojaPrincipal(nCodigoTrans As Integer) As Integer
On Error GoTo DKFJDKJ
Dim nLojaPrincipal As Integer

Dim RST_TMP As New ADODB.Recordset


Set RST_TMP = MontaRecordSetApartirDoArquivoXML("Lojas", CStr(nCodigoTrans))

With RST_TMP
     If .RecordCount > 0 Then
        .MoveFirst
        nLojaPrincipal = CStr(!Codigo)
     End If
End With

Set RST_TMP = Nothing

ReceberCadastro_RetornaLojaPrincipal = nLojaPrincipal

Exit Function
DKFJDKJ:
MsgBox Err.Description
End Function

Function ProcuraArquivos(fFile As FileListBox, cArquivo) As String
On Error GoTo sjhdsjh
          cAchou = "N"
          
          cCaminhoArquivo = Replace(fFile.Path & "\" & cArquivo & ".DIN", "\\", "\")
          
          If Dir(cCaminhoArquivo) = UCase(cArquivo & ".DIN") Then
              ProcuraArquivos = cCaminhoArquivo & ".DIN"
          Else
              ProcuraArquivos = "N"
          End If
                    
          Exit Function
sjhdsjh:
MsgBox Err.Description & " - ProcuraArquivos"
          
          
End Function

