VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Caixa 
   BackColor       =   &H00D7EBF0&
   Caption         =   "Controle de Caixa"
   ClientHeight    =   7005
   ClientLeft      =   2625
   ClientTop       =   3540
   ClientWidth     =   8970
   Icon            =   "Caixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   8970
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox doc 
      Height          =   285
      Left            =   765
      TabIndex        =   31
      Top             =   600
      Width           =   975
   End
   Begin VB.TextBox conta 
      Height          =   285
      Left            =   2520
      TabIndex        =   30
      Top             =   615
      Width           =   1155
   End
   Begin VB.TextBox descricao 
      Height          =   285
      Left            =   4710
      TabIndex        =   29
      Top             =   600
      Width           =   3990
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Imprime &Comprovante"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   6120
      TabIndex        =   17
      Top             =   4980
      Width           =   2640
   End
   Begin VB.TextBox txtFields 
      DataField       =   "historico"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   135
      TabIndex        =   15
      Top             =   4440
      Width           =   8610
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   165
      TabIndex        =   7
      Top             =   5055
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtFields 
      DataField       =   "tipo"
      DataSource      =   "datPrimaryRS"
      Height          =   330
      Index           =   3
      Left            =   1470
      TabIndex        =   5
      Top             =   5055
      Width           =   1035
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   0
      Left            =   165
      TabIndex        =   1
      Top             =   3390
      Width           =   900
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "valor"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   2535
      TabIndex        =   8
      Top             =   5070
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Caixa.frx":1CFA
      Height          =   1980
      Left            =   105
      TabIndex        =   9
      Top             =   1080
      Width           =   8760
      _ExtentX        =   15452
      _ExtentY        =   3493
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14286847
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
         DataField       =   "codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "conta"
         Caption         =   "Conta"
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
      BeginProperty Column03 
         DataField       =   "tipo"
         Caption         =   "Tipo(E/S)"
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
         DataField       =   "data"
         Caption         =   "Data"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1305,071
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   3060,284
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   1094,74
         EndProperty
      EndProperty
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "Caixa.frx":1D15
      DataField       =   "conta"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   165
      TabIndex        =   10
      Top             =   3900
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "conta"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc plano 
      Height          =   345
      Left            =   4830
      Top             =   1425
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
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
      RecordSource    =   "select * from planodecontas where origem= 'A' order by descricao"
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
   Begin MSDataListLib.DataCombo dbcombo1 
      Bindings        =   "Caixa.frx":1D29
      DataField       =   "descricao"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   2640
      TabIndex        =   14
      Top             =   3900
      Width           =   6105
      _ExtentX        =   10769
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00D7EBF0&
      Height          =   1035
      Left            =   120
      TabIndex        =   20
      Top             =   5880
      Width           =   8775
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
         Left            =   480
         Picture         =   "Caixa.frx":1D3D
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   2175
         Picture         =   "Caixa.frx":28FC
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   3870
         Picture         =   "Caixa.frx":3370
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   7260
         Picture         =   "Caixa.frx":3FE6
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton command1 
         Caption         =   "&Imprimir - F5"
         Height          =   765
         Index           =   3
         Left            =   5565
         Picture         =   "Caixa.frx":4BE8
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   165
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   855
         Left            =   30
         TabIndex        =   21
         Top             =   120
         Width           =   8710
      End
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   5445
      TabIndex        =   28
      Top             =   180
      Width           =   1290
      _ExtentX        =   2275
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   7425
      TabIndex        =   32
      Top             =   180
      Width           =   1290
      _ExtentX        =   2275
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   345
      Left            =   7800
      Top             =   2640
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin VB.TextBox opcao 
      Height          =   300
      Left            =   8160
      TabIndex        =   19
      Top             =   2400
      Visible         =   0   'False
      Width           =   825
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Doc"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   360
      TabIndex        =   37
      Top             =   630
      Width           =   300
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Conta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   2010
      TabIndex        =   36
      Top             =   630
      Width           =   480
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   3855
      TabIndex        =   35
      Top             =   645
      Width           =   810
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   5070
      TabIndex        =   34
      Top             =   210
      Width           =   255
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ate:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   7050
      TabIndex        =   33
      Top             =   240
      Width           =   330
   End
   Begin VB.Label Label7 
      BackColor       =   &H00BDD0D0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "   Pesquisa de movimentações de Caixa:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   27
      Top             =   120
      Width           =   8775
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E - Entrada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   6
      Left            =   1470
      TabIndex        =   12
      Top             =   5610
      Width           =   975
   End
   Begin VB.Label msg 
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
      ForeColor       =   &H000000FF&
      Height          =   210
      Left            =   2355
      TabIndex        =   18
      Top             =   3270
      Width           =   1935
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Historico"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   8
      Left            =   165
      TabIndex        =   16
      Top             =   4245
      Width           =   765
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "S - Saída"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   7
      Left            =   1470
      TabIndex        =   13
      Top             =   5400
      Width           =   825
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Conta:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   5
      Left            =   165
      TabIndex        =   11
      Top             =   3690
      Width           =   570
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   4
      Left            =   2580
      TabIndex        =   6
      Top             =   4845
      Width           =   510
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   3
      Left            =   1485
      TabIndex        =   4
      Top             =   4830
      Width           =   390
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   2
      Left            =   165
      TabIndex        =   3
      Top             =   4845
      Width           =   480
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   2685
      TabIndex        =   2
      Top             =   3675
      Width           =   930
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   150
      TabIndex        =   0
      Top             =   3165
      Width           =   660
   End
End
Attribute VB_Name = "Caixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vCodigoControleCX  As String
Public vValorMovimentacao  As String

Private Sub ImprimeRecibo()
On Error GoTo eorjkrj
         
    If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        
         Dim vPortaImpressora As String
         vPortaImpressora = GetImpressoraComprovante()
         If Len(Trim(vPortaImpressora)) > 0 Then
             Open Trim(vPortaImpressora) For Output As #1
         Else
             Open "LPT1" For Output As #1
         End If
        
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         Print #1, cNomeEmpresaAtiva
         
         Print #1, cEndeEmpresaAtiva
         Print #1, "Fone: " & cFoneEmpresaAtiva
         Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Print #1, "------------------------------------------------"
         Print #1, "-----** CONTROLE DE MOVIMENTAÇÃO DO CAIXA **----"
         Print #1, " "
         Print #1, "Controle   : " & txtFields(0)
         Print #1, " "
         Print #1, "Tipo       : " & txtFields(3)
         Print #1, " "
         Print #1, "Favorecido : " & dbcombo1
         Print #1, " "
         Print #1, "DATA       : " & MaskEdBox1
         Print #1, " "
         Print #1, "VALOR      : R$ " & Format(MaskEdBox2, "###0.00")
         Print #1, " "
         Print #1, "------------------------------------------------"
         Print #1, " "
         Print #1, "** " & Trim(Form1.lojaAtual.Recordset!nome) & " **"
         Print #1, " "
         Print #1, "HISTÓRICO:" & txtFields(1)
         Print #1, "------------------------------------------------"
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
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
    End If
Exit Sub
eorjkrj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdUpdate.SetFocus
End If

End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
 
 
  With datPrimaryRs.Recordset
                 
                 .AddNew
                 !Data = Date
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 !inicio = "P"
                 !CODCAIXA = Form1.CodOperadorCaixa
                 !objetoCAIXA = Form1.CODCAIXA
                 !controlecx = vCodigoControleCX
                 !valor = 0
                 
                 datPrimaryRs.Recordset.Update
                 
                 nCodigo = !Codigo
                 
                 datPrimaryRs.RecordSource = "select * from caixa where codigo=" & nCodigo
                 datPrimaryRs.Refresh
                 datPrimaryRs.Recordset.MoveFirst
                 DataCombo1.SetFocus
                 
                 
            End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo AddErr
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_Click()
    vValorMovimentacao = ""
    Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
   With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    nRet = MsgBox("Confirma EXCLUSÃO do Lançamento do Caixa ?", vbYesNo + vbCritical, "Exclusão de Lançamento")
                    If nRet = 6 Then
                       
                     If msg <> "SOMENTE LEITURA" Then
                       nRet = Auditar("CAIXA", "EXCLUIU REGISTRO Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-TIPO " & txtFields(3) & "-VALOR " & Trim(MaskEdBox2))
                      .Delete
                     Else
                       MsgBox "Este Registro que você está tentando EXCLUIR e SOMENTE DE LEITURA" & vbCrLf, vbInformation, "Erro ao Excluir"
                       Exit Sub
                    End If
                    End If
                 End If
            End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    With datPrimaryRs.Recordset
          .Update
           If Check1.Value = 1 Then
              ImprimeRecibo
           End If
           nRet = Auditar("CAIXA", "GRAVOU REGISTRO Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-TIPO " & Trim(txtFields(3)) & "-VALOR " & Trim(MaskEdBox2))
          .MoveNext
    End With
    vValorMovimentacao = ""
    
Exit Sub
UpdateErr:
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
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command1_Click(Index As Integer)
           ImpRelCaixa.Show 1
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

Private Sub conta_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode = 13 Then
  If Len(Trim(conta)) > 0 Then
     datPrimaryRs.RecordSource = "select * from caixa where conta='" & conta & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " and codcaixa =" & Form1.CodOperadorCaixa & " and objetocaixa=" & Form1.CODCAIXA
     datPrimaryRs.Refresh
  Else
     descricao.SetFocus
  End If
End If

Exit Sub
ksdjskd:
MsgBox Err.Description

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dbcombo1.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo dsdkj

If Len(Trim(DataCombo1)) > 0 And msg <> UCase("Somente Leitura") Then
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where conta='" & DataCombo1 & "' and origem like '[aA]' and loja=" & Form1.lojaAtual.Recordset!Codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      dbcombo1 = plano.Recordset!descricao
      txtFields(3) = plano.Recordset!TIPO
   Else
      MsgBox "Conta não cadastrada ou não e analitica"
      DataCombo1 = ""
      DataCombo1.SetFocus
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
End If
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   DataCombo3.SetFocus
End If
End Sub

Private Sub DataCombo2_LostFocus()
On Error GoTo dsdkj
If Len(Trim(DataCombo2)) > 0 Then
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where conta='" & DataCombo2 & "' and origem like '[aA]' and loja=" & Form1.lojaAtual.Recordset!Codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo3 = plano.Recordset!descricao
      
   Else
      MsgBox "Conta não cadastrada ou não e analitica"
      DataCombo2 = ""
      DataCombo2.SetFocus
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
End If
Exit Sub
dsdkj:
MsgBox Err.Description

End Sub

Private Sub DataCombo3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   MaskEdBox2.SetFocus
End If
End Sub

Private Sub DataCombo3_LostFocus()
On Error GoTo dsdkj
 
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where descricao='" & DataCombo3 & "' and origem like '[Aa]' and loja=" & Form1.lojaAtual.Recordset!Codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo2 = plano.Recordset!conta
      
   Else
      
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
 
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub dataf_GotFocus()
dataf = Date
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
On Error GoTo kjdfkjd

If KeyAscii = 13 Then
   datPrimaryRs.RecordSource = "select * from caixa where data>='" & Format(datai, "M/D/YY") & "' and data <='" & Format(dataf, "M/D/YY") & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " and codcaixa =" & Form1.CodOperadorCaixa & " and objetocaixa=" & Form1.CODCAIXA
   datPrimaryRs.Refresh
   DataGrid1.SetFocus

End If


Exit Sub
kjdfkjd:
MsgBox Err.Description
End Sub

Private Sub datai_GotFocus()
datai = Date
datai.SelStart = 0
datai.SelLength = Len(datai)

End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf.SetFocus
End If
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtFields(1).SetFocus
End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   ImpRelCaixa.Show 1
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo dsdkj
 
 If msg = "SOMENTE LEITURA" Then
    Exit Sub
End If
   cCriterio = plano.RecordSource
   plano.RecordSource = "select * from planodecontas where descricao='" & dbcombo1 & "' and origem like '[Aa]' and loja=" & Form1.lojaAtual.Recordset!Codigo
   plano.Refresh
   If plano.Recordset.RecordCount > 0 Then
      DataCombo1 = plano.Recordset!conta
      txtFields(3) = plano.Recordset!TIPO
   Else
      If Len(Trim(DataCombo1)) = 0 Then
         MsgBox "Para fazer um lançamento no caixa e necessário informa uma conta", vbInformation
         dbcombo1 = ""
         dbcombo1.SetFocus
      End If
   End If
   plano.RecordSource = cCriterio
   plano.Refresh
   
   
 
Exit Sub
dsdkj:
MsgBox Err.Description
End Sub

Private Sub descricao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode >= 32 Then
  If Len(Trim(descricao)) > 0 Then
     datPrimaryRs.RecordSource = "select * from caixa where descricao like '" & descricao & "%' AND LOJA =" & Form1.lojaAtual.Recordset!Codigo & " and codcaixa =" & Form1.CodOperadorCaixa & " and objetocaixa=" & Form1.CODCAIXA & " order by data "
     datPrimaryRs.Refresh
  End If
End If
If KeyCode = 13 Then
   datai.SetFocus
End If

Exit Sub
ksdjskd:
MsgBox Err.Description
End Sub

Private Sub doc_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksdjskd
If KeyCode = 13 Then
  If Len(Trim(doc)) > 0 Then
     datPrimaryRs.RecordSource = "select * from caixa where codigoorc ='" & doc & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " and codcaixa =" & Form1.CodOperadorCaixa & " and objetocaixa=" & Form1.CODCAIXA
     datPrimaryRs.Refresh
  Else
     conta.SetFocus
  End If
End If

Exit Sub
ksdjskd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo skdfkj
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    
    If Form1.CODCAIXA = "" Then
       MsgBox "Apenas Operadores de Caixa podem realizar movimentações no caixa.", vbInformation, "Consulta de Caixa"
       Unload Me
       Exit Sub
    Else
        plano.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND OperadorCX=" & Form1.CodOperadorCaixa & " AND loja=" & Form1.lojaAtual.Recordset!Codigo
        plano.Refresh
        If plano.Recordset.RecordCount = 0 Then
            MsgBox "Você não possui nenhum caixa aberto em seu nome.", vbInformation, "Consulta de Caixa"
            Unload Me
            Exit Sub
        End If
        vCodigoControleCX = plano.Recordset!controlecx
    End If
    
    plano.RecordSource = "select  * from planodecontas where loja=" & Form1.lojaAtual.Recordset!Codigo & " and conta NOT LIKE '1.%' and origem='A' order by descricao"
    plano.Refresh
    If Len(Trim(Opcao)) > 0 Then
       datPrimaryRs.RecordSource = "select * from caixa where codigo=" & Val(Opcao) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
       datPrimaryRs.Refresh
    Else
        cmdAdd.SetFocus
    End If
    
    If Val(vValorMovimentacao) > 0 Then
        cmdAdd_Click
        MaskEdBox2.Text = vValorMovimentacao
        dbcombo1.SetFocus
        dbcombo1.SelStart = 0
        dbcombo1.SelLength = Len(dbcombo1)
    End If
    
Exit Sub
skdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    vValorMovimentacao = ""
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(3).SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.SelStart = 0
MaskEdBox2.SelLength = Len(MaskEdBox2)
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Check1.SetFocus
            End If
End Sub

Private Sub txtFields_Change(Index As Integer)
If Index = 0 Then
  If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    BloquearControles (False)
    msg = ""
    If Not IsNull(datPrimaryRs.Recordset!CODIGOORC) Then
       BloquearControles (True)
       msg = UCase("Somente Leitura")
    End If
    If datPrimaryRs.Recordset!inicio = "S" Then
       BloquearControles (True)
       msg = UCase("Somente Leitura")
    End If
    
  End If
End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
txtFields(Index).SelStart = 0
txtFields(Index).SelLength = Len(txtFields(Index))

End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index = 0 Then
                  dbcombo1.SetFocus
               ElseIf Index = 1 Then
                      MaskEdBox1.SetFocus
                      
               ElseIf Index = 3 Then
                      MaskEdBox2.SetFocus
               End If
            End If
            If Index = 3 Then
              KeyAscii = Asc(UCase(Chr(KeyAscii)))
            End If
            
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
            If Index = 3 And IsNull(txtFields(3)) = False Then
            
               If Left(UCase(txtFields(3)), 1) <> "E" And Left(UCase(txtFields(3)), 1) <> "S" Then
                  MsgBox "Conteudo do Campo invalido !!!", vbCritical, "Caixa"
                  txtFields(3).SetFocus
               End If
            End If
            If Index = 3 Then
               txtFields(3) = IIf(Left(UCase(txtFields(3)), 1) = "E", "Entrada", "Saída")
            End If

End Sub

Sub BloquearControles(lBloq As Boolean)
If lBloq Then
    txtFields(0).Locked = True
    txtFields(1).Locked = True
    txtFields(3).Locked = True
    dbcombo1.Locked = True
    DataCombo1.Locked = True
    MaskEdBox1.Enabled = False
    MaskEdBox2.Enabled = False
Else
    txtFields(0).Locked = False
    txtFields(1).Locked = False
    txtFields(3).Locked = False
    dbcombo1.Locked = False
    DataCombo1.Locked = False
    MaskEdBox1.Enabled = True
    MaskEdBox2.Enabled = True
End If
End Sub
