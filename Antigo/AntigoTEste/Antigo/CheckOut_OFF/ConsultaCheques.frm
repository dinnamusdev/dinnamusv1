VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form ConsultaChequesNegativa 
   Caption         =   "Consulta de Cheques em Situação NEGATIVA"
   ClientHeight    =   8115
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7860
   LinkTopic       =   "Form3"
   ScaleHeight     =   8115
   ScaleWidth      =   7860
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   8025
      Left            =   0
      TabIndex        =   0
      Top             =   60
      Width           =   7845
      _ExtentX        =   13838
      _ExtentY        =   14155
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Relação de Cheques Recebidos do Cliente"
      TabPicture(0)   =   "ConsultaCheques.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label12"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "txtIDCheque"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "AdoSituacao"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "AdoCheques"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "dbgSituacaoCheques"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "dbgCheques"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "adoOcorrencias"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      Begin MSAdodcLib.Adodc adoOcorrencias 
         Height          =   330
         Left            =   870
         Top             =   7605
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
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM MOVISITUCH WHERE 1>2"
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
      Begin MSDataGridLib.DataGrid dbgCheques 
         Bindings        =   "ConsultaCheques.frx":001C
         Height          =   5160
         Left            =   30
         TabIndex        =   2
         Top             =   390
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   9102
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "NomeCliente"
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
         BeginProperty Column01 
            DataField       =   "numerocheque"
            Caption         =   "No.Cheque"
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
               Format          =   "#,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "emissao"
            Caption         =   "Emissão"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "depositar"
            Caption         =   "Vencimento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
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
               ColumnWidth     =   2624,882
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1170,142
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               ColumnWidth     =   1019,906
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1094,74
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1124,787
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgSituacaoCheques 
         Bindings        =   "ConsultaCheques.frx":0035
         Height          =   1710
         Left            =   30
         TabIndex        =   3
         Top             =   5940
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   3016
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "codsituacao1"
            Caption         =   "Cod. Situação"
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
            DataField       =   "nomesituacao"
            Caption         =   "Situação"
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
         BeginProperty Column03 
            DataField       =   "obs"
            Caption         =   "Obs"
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
               ColumnWidth     =   480,189
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2729,764
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1154,835
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2715,024
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc AdoCheques 
         Height          =   330
         Left            =   1380
         Top             =   7590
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
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM CHEQUES WHERE 1>2"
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
      Begin MSAdodcLib.Adodc AdoSituacao 
         Height          =   330
         Left            =   1035
         Top             =   4530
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
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM SITUACAOCH"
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
      Begin VB.TextBox txtIDCheque 
         DataField       =   "chaveid"
         DataSource      =   "AdoCheques"
         Height          =   285
         Left            =   4335
         TabIndex        =   1
         Top             =   1545
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label Label12 
         Caption         =   "HISTORICO DO CHEQUE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   75
         TabIndex        =   4
         Top             =   5580
         Width           =   7350
      End
   End
End
Attribute VB_Name = "ConsultaChequesNegativa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nNumeroCliente As Integer
Public cConta As String
Public cAgencia As String
Public cBanco As String

Private Sub Form_Activate()
On Error GoTo skjdksjdk
         
        AdoCheques.RecordSource = "select * from cheques where loja=" & Form1.lojaAtual.Recordset!Codigo & _
        " and cheques.codsituacao in ( select codigo from situacaoch where devolucao='S')  and agencia1='" & cAgencia & "' and conta='" & cConta & "' and banco='" & cBanco & "'" & _
        " order by depositar"
        AdoCheques.Refresh
       
        
Exit Sub
skjdksjdk:
MsgBox Err.Description
Resume Next
            
End Sub

 
Private Sub txtIDCheque_Change()
   On Error GoTo DKSJDSKJK
            
            If Len(Trim(txtIDCheque)) > 0 Then
               adoOcorrencias.RecordSource = "SELECT * FROM MOVISITUCH WHERE NUM=" & txtIDCheque & " ORDER BY CHAVEUNICA"
               adoOcorrencias.Refresh
            End If
            
            
            Exit Sub
DKSJDSKJK:
            MsgBox Err.Description
            Resume Next
End Sub

