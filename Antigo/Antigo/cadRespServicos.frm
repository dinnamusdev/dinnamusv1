VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form CadRespServ 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Responsáveis"
   ClientHeight    =   6135
   ClientLeft      =   4350
   ClientTop       =   2850
   ClientWidth     =   7860
   Icon            =   "cadRespServicos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   7860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton Command5 
      Caption         =   "Atualizar Comissões."
      Height          =   390
      Left            =   135
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   5655
      Width           =   1920
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3360
      Left            =   90
      TabIndex        =   15
      Top             =   2265
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   5927
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Dados Pessoais"
      TabPicture(0)   =   "cadRespServicos.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Comissionamento por Grupo"
      TabPicture(1)   =   "cadRespServicos.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "DataGrid2"
      Tab(1).Control(1)=   "Command2"
      Tab(1).Control(2)=   "Command3"
      Tab(1).ControlCount=   3
      TabCaption(2)   =   "Comissionamento por Serviço"
      TabPicture(2)   =   "cadRespServicos.frx":1D32
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "DataGrid3"
      Tab(2).Control(1)=   "Command1"
      Tab(2).Control(2)=   "Command4"
      Tab(2).ControlCount=   3
      Begin VB.CommandButton Command4 
         Caption         =   "Importar Tabela de Serviços Para o Responsável"
         Height          =   375
         Left            =   -74880
         TabIndex        =   28
         Top             =   2805
         Width           =   3690
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Alterar Comissão"
         Height          =   375
         Left            =   -71160
         TabIndex        =   27
         Top             =   2805
         Width           =   1440
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Alterar Comissão"
         Height          =   375
         Left            =   -71085
         TabIndex        =   25
         Top             =   2880
         Width           =   1440
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Importar Tabela de Grupos Para o Responsável"
         Height          =   375
         Left            =   -74805
         TabIndex        =   24
         Top             =   2880
         Width           =   3690
      End
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "cadRespServicos.frx":1D4E
         Height          =   2355
         Left            =   -74805
         TabIndex        =   23
         Top             =   495
         Width           =   6030
         _ExtentX        =   10636
         _ExtentY        =   4154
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "codigo"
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
            DataField       =   "comissao"
            Caption         =   "(%) Comissão"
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
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3105,071
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   1200,189
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame1 
         Height          =   2805
         Left            =   150
         TabIndex        =   16
         Top             =   405
         Width           =   6075
         Begin VB.TextBox txtFields 
            DataField       =   "codigo"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   0
            Left            =   1950
            Locked          =   -1  'True
            TabIndex        =   1
            Top             =   315
            Width           =   1020
         End
         Begin VB.TextBox txtFields 
            DataField       =   "nome"
            DataSource      =   "datPrimaryRS"
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   2
            Top             =   615
            Width           =   3435
         End
         Begin VB.TextBox txtFields 
            DataField       =   "CPF"
            DataSource      =   "datPrimaryRS"
            Height          =   315
            Index           =   2
            Left            =   1950
            TabIndex        =   3
            Top             =   960
            Width           =   2115
         End
         Begin VB.TextBox txtFields 
            DataField       =   "RG"
            DataSource      =   "datPrimaryRS"
            Height          =   315
            Index           =   3
            Left            =   1950
            TabIndex        =   4
            Top             =   1275
            Width           =   2115
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ENDERECO"
            DataSource      =   "datPrimaryRS"
            Height          =   585
            Index           =   4
            Left            =   1950
            MultiLine       =   -1  'True
            TabIndex        =   5
            Top             =   1605
            Width           =   3555
         End
         Begin VB.TextBox txtFields 
            DataField       =   "FONE"
            DataSource      =   "datPrimaryRS"
            Height          =   315
            Index           =   5
            Left            =   1950
            TabIndex        =   6
            Top             =   2220
            Width           =   2115
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Nome"
            Height          =   195
            Index           =   1
            Left            =   285
            TabIndex        =   22
            Top             =   680
            Width           =   420
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Código:"
            Height          =   195
            Index           =   0
            Left            =   285
            TabIndex        =   21
            Top             =   345
            Width           =   540
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "CPF"
            Height          =   195
            Index           =   2
            Left            =   285
            TabIndex        =   20
            Top             =   1015
            Width           =   300
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "RG"
            Height          =   195
            Index           =   3
            Left            =   285
            TabIndex        =   19
            Top             =   1350
            Width           =   240
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "ENDEREÇO"
            Height          =   195
            Index           =   4
            Left            =   285
            TabIndex        =   18
            Top             =   1685
            Width           =   900
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "FONE"
            Height          =   195
            Index           =   5
            Left            =   285
            TabIndex        =   17
            Top             =   2325
            Width           =   435
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid3 
         Bindings        =   "cadRespServicos.frx":1D6F
         Height          =   2355
         Left            =   -74880
         TabIndex        =   26
         Top             =   420
         Width           =   6030
         _ExtentX        =   10636
         _ExtentY        =   4154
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "codigo"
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
            DataField       =   "nome"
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
            DataField       =   "comissao"
            Caption         =   "(%) Comissão"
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
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3105,071
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   1200,189
            EndProperty
         EndProperty
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "cadRespServicos.frx":1D90
      Height          =   2160
      Left            =   120
      TabIndex        =   8
      Top             =   60
      Width           =   6150
      _ExtentX        =   10848
      _ExtentY        =   3810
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
         DataField       =   "codigo"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4860,284
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      Height          =   5475
      Left            =   6480
      TabIndex        =   11
      Top             =   120
      Width           =   1335
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   100
         Picture         =   "cadRespServicos.frx":1DAB
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   4335
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   100
         Picture         =   "cadRespServicos.frx":29AD
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   2970
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   100
         Picture         =   "cadRespServicos.frx":3623
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1620
         Width           =   1095
      End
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
         Left            =   100
         Picture         =   "cadRespServicos.frx":4097
         Style           =   1  'Graphical
         TabIndex        =   0
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   5370
         Left            =   30
         TabIndex        =   14
         Top             =   60
         Width           =   1260
      End
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4440
      Top             =   1800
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from RESPONSAVEIS ORDER BY CODIGO"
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
   Begin MSAdodcLib.Adodc fabricante 
      Height          =   345
      Left            =   600
      Top             =   195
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from fabricante ORDER BY nome"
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
   Begin VB.TextBox FAZ 
      Height          =   285
      Left            =   3780
      TabIndex        =   9
      Text            =   "S"
      Top             =   570
      Visible         =   0   'False
      Width           =   420
   End
   Begin VB.TextBox CNOME 
      Height          =   345
      Left            =   1845
      TabIndex        =   10
      Top             =   405
      Visible         =   0   'False
      Width           =   2280
   End
   Begin MSAdodcLib.Adodc AdoComissaoProduto 
      Height          =   345
      Left            =   1260
      Top             =   405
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from RESPONSAVEIS where 1>2"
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
   Begin MSAdodcLib.Adodc AdoComissaoServico 
      Height          =   345
      Left            =   1065
      Top             =   1560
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from RESPONSAVEIS where 1>2"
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
Attribute VB_Name = "CadRespServ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
                If KeyAscii = 13 Then
                   txtFields(4).SetFocus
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

Private Sub cmdAdd_Click()
On Error GoTo dkjdfkj
            With datPrimaryRs.Recordset
                 .AddNew
                 txtFields(1).SetFocus
            End With
            
            Exit Sub
dkjdfkj:
MsgBox Err.Description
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

Private Sub cmdClose_Click()
       Unload Me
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

Private Sub cmdDelete_Click()
On Error GoTo dkjfdjkfd
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do ITEM ?", vbYesNo + vbInformation, "Vendedores")
                    If nRet = 6 Then
                      .Delete
                      .MoveNext
                    End If
                 End If
            End With
            Exit Sub
dkjfdjkfd:
            MsgBox Err.Description
            Resume Next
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

Private Sub cmdUpdate_Click()
On Error GoTo DFKDFJK

            With datPrimaryRs.Recordset
               .Update
            End With
            datPrimaryRs.Refresh
            
            
            Exit Sub
            
DFKDFJK:
MsgBox Err.Description
Resume Next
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

Private Sub datPrimaryRs_Reposition()
             datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Command1_Click()
On Error GoTo sdkjsdk

If AdoComissaoServico.Recordset.RecordCount > 0 And AdoComissaoServico.Recordset.AbsolutePosition > 0 Then
    Dim cRetorno As String
    cRetorno = InputBox("Digite o valor da Comissão", "Comissão por Grupo")
    If Len(Trim(cRetorno)) > 0 And IsNumeric(cRetorno) Then
    
       If Controle_AlterarPercComissao(txtFields(0), CCur(cRetorno), AdoComissaoServico.Recordset!codigogrupo, datPrimaryRs.ConnectionString, 2) Then
          Dim nPosLinha As Integer
          nPosLinha = AdoComissaoServico.Recordset!Codigo
          AdoComissaoServico.Refresh
          With AdoComissaoServico.Recordset
               .MoveFirst
               .Find ("codigo=" & nPosLinha)
          End With
          MsgBox cMensagemProcedimentoOK, vbInformation
       Else
          MsgBox cMensagemProcedimentoNaoConcluido
       End If
          
      
    End If
End If

Exit Sub
sdkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo DKFJDKJ

If datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   If Controle_ImportaGrupo(txtFields(0), datPrimaryRs.ConnectionString, 1) Then
      AdoComissaoProduto.Refresh
      MsgBox cMensagemProcedimentoOK, vbInformation
   Else
      MsgBox cMensagemProcedimentoNaoConcluido
   End If
End If

Exit Sub
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
fabricante.Refresh
DataCombo1.SelStart = 0
DataCombo1.SelLength = Len(DataCombo1)
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdUpdate.SetFocus
End If
End Sub

Private Sub Command3_Click()
On Error GoTo sdkjsdk

If AdoComissaoProduto.Recordset.RecordCount > 0 And AdoComissaoProduto.Recordset.AbsolutePosition > 0 Then
    Dim cRetorno As String
    cRetorno = InputBox("Digite o valor da Comissão", "Comissão por Grupo")
    If Len(Trim(cRetorno)) > 0 And IsNumeric(cRetorno) Then
    
       If Controle_AlterarPercComissao(txtFields(0), CCur(cRetorno), AdoComissaoProduto.Recordset!codigogrupo, datPrimaryRs.ConnectionString, 1) Then
          Dim nPosLinha As Integer
          nPosLinha = AdoComissaoProduto.Recordset!Codigo
          AdoComissaoProduto.Refresh
          With AdoComissaoProduto.Recordset
               .MoveFirst
               .Find ("codigo=" & nPosLinha)
          End With
          MsgBox cMensagemProcedimentoOK, vbInformation
       Else
          MsgBox cMensagemProcedimentoNaoConcluido
       End If
          
      
    End If
End If

Exit Sub
sdkjsdk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command4_Click()
On Error GoTo DKFJDKJ

If datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   If Controle_ImportaGrupo(txtFields(0), datPrimaryRs.ConnectionString, 2) Then
      AdoComissaoServico.Refresh
      MsgBox cMensagemProcedimentoOK, vbInformation
   Else
      MsgBox cMensagemProcedimentoNaoConcluido
   End If
End If

Exit Sub
DKFJDKJ:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command5_Click()
On Error Resume Next

        If MsgBox("Confirma a atualização das comissões? ", vbInformation + vbYesNo, "Atualizar Comissões") = vbYes Then
           If AjustaComissoes_Conexao(Form1.lojaAtual.ConnectionString) Then
              MsgBox "Comissão atualizadas com sucesso !!!!", vbInformation
           Else
               MsgBox "Não foi possível atualizar as comissões" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
           End If

        End If
        
End Sub

Private Sub Form_Activate()
On Error GoTo dkjdfkdj
If FAZ = "S" Then
    If Len(Trim(CNOME)) > 0 Then
       
       cmdAdd_Click
       txtFields(1).Text = CNOME
       SendKeys "{END}"
    Else
       cmdadd.SetFocus
    End If
   
Else
   FAZ = "S"
End If
If Len(Trim(txtFields(0))) > 0 Then
   AdoComissaoProduto.RecordSource = "select TabelaComissaoRespGrupoProduto.codigogrupo, TabelaComissaoRespGrupoProduto.codigoresp,TabelaComissaoRespGrupoProduto.comissao,grupo.codigo,grupo.descricao " & _
        "From TabelaComissaoRespGrupoProduto " & _
        "inner join grupo on TabelaComissaoRespGrupoProduto.codigogrupo= grupo.chaveunica " & _
        " where TabelaComissaoRespGrupoProduto.codigoresp=" & txtFields(0)
   AdoComissaoProduto.Refresh
  AdoComissaoServico.RecordSource = "select TabelaComissaoServResp.codigogrupo, TabelaComissaoServResp.codigoresp,TabelaComissaoServResp.comissao," & _
                                     "gruposervico.Codigo , gruposervico.nome " & _
                                     "From TabelaComissaoServResp " & _
                                     "inner join gruposervico " & _
                                     "on gruposervico.codigo=TabelaComissaoServResp.codigogrupo " & _
                                     "where TabelaComissaoServResp.codigoresp=" & txtFields(0)
    AdoComissaoServico.Refresh
   
End If
Exit Sub
dkjdfkdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sdkj

If Len(Trim(txtFields(0))) > 0 And datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
   AdoComissaoProduto.RecordSource = "select TabelaComissaoRespGrupoProduto.codigogrupo,TabelaComissaoRespGrupoProduto.codigoresp,TabelaComissaoRespGrupoProduto.comissao,grupo.codigo,grupo.descricao " & _
        "From TabelaComissaoRespGrupoProduto " & _
        "inner join grupo on TabelaComissaoRespGrupoProduto.codigogrupo= grupo.chaveunica " & _
        " where TabelaComissaoRespGrupoProduto.codigoresp=" & txtFields(0)
   AdoComissaoProduto.Refresh
      
   AdoComissaoServico.RecordSource = "select TabelaComissaoServResp.codigogrupo, TabelaComissaoServResp.codigoresp,TabelaComissaoServResp.comissao," & _
                                     "gruposervico.Codigo , gruposervico.nome " & _
                                     "From TabelaComissaoServResp " & _
                                     "inner join gruposervico " & _
                                     "on gruposervico.codigo=TabelaComissaoServResp.codigogrupo " & _
                                     "where TabelaComissaoServResp.codigoresp=" & txtFields(0)
    AdoComissaoServico.Refresh
End If

Exit Sub
sdkj:
MsgBox Err.Description
Resume Next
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
Function Controle_ImportaGrupo(nCodigoResp As Integer, cStringConn As String, nTipo As Integer) As Boolean
On Error GoTo dkfjdkjfd
Dim bRetorno As Boolean
InicializaConexao cStringConn

bRetorno = ImportaGrupo(nCodigoResp, nTipo)


TerminaConexao Not bRetorno

Controle_ImportaGrupo = True

Exit Function
dkfjdkjfd:
MsgBox Err.Description
End Function
 
Function ImportaGrupo(nCodigoResp As Integer, nTipo As Integer) As Boolean
On Error GoTo dkfjdkjfd
 
Dim cStringSQL As String

cStringSQL = "delete from " & IIf(nTipo = 1, "TabelaComissaoRespGrupoProduto", "TabelaComissaoServResp") & " where codigoresp=" & nCodigoResp

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "insert into " & IIf(nTipo = 1, "TabelaComissaoRespGrupoProduto", "TabelaComissaoServResp") & "(codigoresp,codigogrupo,comissao) ( " & _
    "select " & nCodigoResp & "," & IIf(nTipo = 1, "chaveunica", "codigo") & ",comissao from " & IIf(nTipo = 1, "Grupo", "Gruposervico") & _
    " where not " & IIf(nTipo = 1, "chaveunica", "codigo") & " in  (select codigogrupo from " & IIf(nTipo = 1, "TabelaComissaoRespGrupoProduto", "TabelaComissaoServResp") & " where codigoresp=" & nCodigoResp & "  ))"

cnConexaoUniversal.Execute cStringSQL


ImportaGrupo = True

Exit Function
dkfjdkjfd:
MsgBox Err.Description
End Function
 


Function Controle_AlterarPercComissao(nCodigoResp As Integer, nPercentual As Currency, nCodigoGrupo As Integer, cStringConn As String, nTipo As Integer) As Boolean
On Error GoTo dkfjdkjfd
Dim bRetorno As Boolean

InicializaConexao cStringConn

bRetorno = AlterarComissao(nCodigoResp, nPercentual, nCodigoGrupo, nTipo)

TerminaConexao Not bRetorno

Controle_AlterarPercComissao = True

Exit Function
dkfjdkjfd:
MsgBox Err.Description
 

End Function
Function AlterarComissao(nCodigoResp As Integer, nPercentual As Currency, nCodigoGrupo As Integer, nTipo As Integer) As Boolean
On Error GoTo fkjdfkd
Dim cStringSQL As String

cStringSQL = "update " & IIf(nTipo = 1, "TabelaComissaoRespGrupoProduto", "TabelaComissaoServResp") & " set comissao = " & Replace(CStr(nPercentual), ",", ".") & " where codigoresp= " & nCodigoResp & " and codigogrupo=" & nCodigoGrupo

cnConexaoUniversal.Execute cStringSQL

AlterarComissao = True

Exit Function

fkjdfkd:
MsgBox Err.Description
 
End Function
