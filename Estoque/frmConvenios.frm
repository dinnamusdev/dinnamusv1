VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmConvenios 
   Caption         =   "Leis Fiscais (Convênios)"
   ClientHeight    =   5250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5970
   LinkTopic       =   "Form2"
   ScaleHeight     =   5250
   ScaleWidth      =   5970
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   795
      Left            =   165
      TabIndex        =   6
      Top             =   4170
      Width           =   5760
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
         Height          =   465
         Left            =   4185
         TabIndex        =   10
         Top             =   195
         Width           =   1170
      End
      Begin VB.CommandButton cmdApagar 
         Caption         =   "&Apagar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   2910
         TabIndex        =   9
         Top             =   210
         Width           =   1155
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
         Height          =   465
         Left            =   1650
         TabIndex        =   8
         Top             =   210
         Width           =   1170
      End
      Begin VB.CommandButton cmdNovo 
         Caption         =   "&Novo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   390
         TabIndex        =   7
         Top             =   210
         Width           =   1170
      End
   End
   Begin MSAdodcLib.Adodc AdoConvenio 
      Height          =   390
      Left            =   1620
      Top             =   1755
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
      Caption         =   ""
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
      Height          =   3945
      Left            =   135
      TabIndex        =   0
      Top             =   75
      Width           =   5730
      Begin VB.CommandButton cmdSelecionarConv 
         Caption         =   "&Selecionar Convenio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   3435
         TabIndex        =   11
         Top             =   1620
         Width           =   2115
      End
      Begin VB.TextBox Text2 
         DataField       =   "Codigo"
         DataSource      =   "adoConvenio"
         Height          =   315
         Left            =   195
         TabIndex        =   1
         Top             =   1710
         Width           =   1155
      End
      Begin VB.TextBox Text1 
         DataField       =   "DESCRICAO"
         DataSource      =   "adoConvenio"
         Height          =   1350
         Left            =   180
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   2430
         Width           =   5370
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "frmConvenios.frx":0000
         Height          =   1140
         Left            =   150
         TabIndex        =   2
         Top             =   255
         Width           =   5475
         _ExtentX        =   9657
         _ExtentY        =   2011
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
            Weight          =   400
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   884,976
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3809,764
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   195
         TabIndex        =   5
         Top             =   1485
         Width           =   1080
      End
      Begin VB.Label Label1 
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   210
         TabIndex        =   4
         Top             =   2160
         Width           =   1080
      End
   End
End
Attribute VB_Name = "frmConvenios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdApagar_Click()
On Error GoTo ksdjsk

With AdoConvenio.Recordset
    If .AbsolutePosition > 0 Then
        If MsgBox("Deseja excluir o convênio?", vbInformation + vbYesNo) = vbYes Then
            .Delete
            .MoveNext
        End If
    End If
End With

Exit Sub
ksdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo ksdjsk

AdoConvenio.Recordset.Update

AdoConvenio.Recordset.MoveNext

AdoConvenio.Recordset.MovePrevious


Exit Sub
ksdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdNovo_Click()
On Error GoTo ksdjsk

AdoConvenio.Recordset.AddNew
AdoConvenio.Recordset!descricao = ""
AdoConvenio.Recordset.Update
AdoConvenio.Recordset.MoveLast


Exit Sub
ksdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdSelecionarConv_Click()
On Error GoTo skdjskj

If AdoConvenio.Recordset.AbsolutePosition > 0 Then

    CadastroProdutos.txtConvenio = AdoConvenio.Recordset.Fields("Descricao").Value
    Unload Me

End If


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
