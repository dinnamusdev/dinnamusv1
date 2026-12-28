VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmRequisicaoMercadoria 
   Caption         =   "Requisição de Mercadoria"
   ClientHeight    =   8385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13140
   LinkTopic       =   "Form2"
   ScaleHeight     =   8385
   ScaleWidth      =   13140
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Relatorio"
      Height          =   270
      Left            =   3615
      TabIndex        =   23
      Top             =   8100
      Width           =   1125
   End
   Begin VB.CheckBox chkImprimir 
      Caption         =   "Imprimir Comprovante"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   20
      Top             =   8070
      Value           =   1  'Checked
      Width           =   3060
   End
   Begin VB.CommandButton cmdAtenderTodas 
      Caption         =   "&Em Atendimento [TODAS]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1170
      Left            =   3630
      TabIndex        =   19
      Top             =   6885
      Width           =   3480
   End
   Begin VB.CommandButton cmdEmAtendimento 
      Caption         =   "&Em Atendimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   90
      TabIndex        =   8
      Top             =   6885
      Width           =   3480
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   6645
      Top             =   7200
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8100
      Left            =   7155
      TabIndex        =   2
      Top             =   90
      Width           =   5940
      _ExtentX        =   10478
      _ExtentY        =   14288
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Fila de Requisições"
      TabPicture(0)   =   "frmRequisicaoMercadoria.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "idReqEmAtendimento"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "dbgEmatendimento"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "dbgRequisicao"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cmdEmFalta"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "cmdAtender"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "txtObs"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      TabCaption(1)   =   "Atendidas"
      TabPicture(1)   =   "frmRequisicaoMercadoria.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "dbgAtendidas"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Pendentes"
      TabPicture(2)   =   "frmRequisicaoMercadoria.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "dbgEmFalta"
      Tab(2).ControlCount=   1
      Begin VB.TextBox txtObs 
         Height          =   660
         Left            =   4140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Top             =   7230
         Width           =   1710
      End
      Begin VB.CommandButton cmdAtender 
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   60
         TabIndex        =   12
         Top             =   7020
         Width           =   2130
      End
      Begin VB.CommandButton cmdEmFalta 
         Caption         =   "&Em Falta"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   2220
         TabIndex        =   11
         Top             =   7020
         Width           =   1860
      End
      Begin MSDataGridLib.DataGrid dbgRequisicao 
         Height          =   3870
         Left            =   90
         TabIndex        =   0
         Top             =   615
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   6826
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ProdutoNome"
            Caption         =   "Produto"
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
         BeginProperty Column02 
            DataField       =   "DataHoraReq"
            Caption         =   "Hora Req"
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
               ColumnWidth     =   2234,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1470,047
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgEmatendimento 
         Height          =   1875
         Left            =   45
         TabIndex        =   9
         Top             =   5055
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   3307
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ProdutoNome"
            Caption         =   "Produto"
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
         BeginProperty Column02 
            DataField       =   "DataHoraReq"
            Caption         =   "Hora Req"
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
               ColumnWidth     =   2234,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1470,047
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgAtendidas 
         Height          =   7425
         Left            =   -74985
         TabIndex        =   17
         Top             =   480
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   13097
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ProdutoNome"
            Caption         =   "Produto"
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
         BeginProperty Column02 
            DataField       =   "DataHoraReq"
            Caption         =   "Hora Req"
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
               ColumnWidth     =   2234,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1470,047
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgEmFalta 
         Height          =   7425
         Left            =   -74940
         TabIndex        =   18
         Top             =   465
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   13097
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ProdutoNome"
            Caption         =   "Produto"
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
         BeginProperty Column02 
            DataField       =   "DataHoraReq"
            Caption         =   "Hora Req"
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
               ColumnWidth     =   2234,835
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1470,047
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin VB.Label idReqEmAtendimento 
         Caption         =   "Label3"
         Height          =   420
         Left            =   1170
         TabIndex        =   16
         Top             =   5565
         Width           =   1185
      End
      Begin VB.Label Label2 
         Caption         =   "OBS"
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
         Left            =   4140
         TabIndex        =   14
         Top             =   7035
         Width           =   480
      End
      Begin VB.Label Label1 
         Caption         =   "EM ATENDIMENTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   45
         TabIndex        =   10
         Top             =   4620
         Width           =   4560
      End
   End
   Begin MSComDlg.CommonDialog impressora 
      Left            =   2655
      Top             =   4245
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "OBS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   75
      TabIndex        =   25
      Top             =   5310
      Width           =   1740
   End
   Begin VB.Label lblOBS 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1290
      Left            =   90
      TabIndex        =   24
      Top             =   5580
      Width           =   6945
      WordWrap        =   -1  'True
   End
   Begin VB.Label QT 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   29.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   5310
      TabIndex        =   22
      Top             =   4620
      Width           =   1680
   End
   Begin VB.Label Label3 
      Caption         =   "Quantidade"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5280
      TabIndex        =   21
      Top             =   4305
      Width           =   1740
   End
   Begin VB.Label idReq 
      Height          =   315
      Left            =   6465
      TabIndex        =   15
      Top             =   5070
      Visible         =   0   'False
      Width           =   390
   End
   Begin VB.Label Label6 
      Caption         =   "Tamanho"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3720
      TabIndex        =   7
      Top             =   4320
      Width           =   1740
   End
   Begin VB.Label Label5 
      Caption         =   "Cor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   105
      TabIndex        =   6
      Top             =   4320
      Width           =   1740
   End
   Begin VB.Label Label4 
      Caption         =   "Produto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   45
      TabIndex        =   5
      Top             =   30
      Width           =   1740
   End
   Begin VB.Label lblTamanho 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3735
      TabIndex        =   4
      Top             =   4620
      Width           =   1575
   End
   Begin VB.Label lblCor 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   90
      TabIndex        =   3
      Top             =   4620
      Width           =   3630
   End
   Begin VB.Label lblProduto 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   30
      TabIndex        =   1
      Top             =   435
      Width           =   7035
   End
End
Attribute VB_Name = "frmRequisicaoMercadoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dDaoReq As New DAO_DinnamuS.conexao

Private Sub Command1_Click()
    frmRequisicaoRelatorio.Show 1

End Sub

Private Sub cmdAtender_Click()
On Error GoTo akdjsk

If idReqEmAtendimento <> "" Then
   dDaoReq.ExecutaSQL ("update requisicaomercadoria set situacao='Atendido' where id=" & idReqEmAtendimento)
   idReqEmAtendimento = ""
End If

Exit Sub
akdjsk:
MsgBox Err.Description


End Sub

Private Sub cmdAtenderTodas_Click()

On Error GoTo akdjsk

If idReq <> "" Then
    If chkImprimir.Value = 1 Then
      ImprimirREQ 0
   End If
   dDaoReq.ExecutaSQL ("update requisicaomercadoria set situacao='Em Atendimento' where situacao is null")
   idReq = ""
   
End If


Exit Sub
akdjsk:
MsgBox Err.Description


End Sub

Private Sub cmdEmAtendimento_Click()
On Error GoTo akdjsk

If idReq <> "" Then
   If chkImprimir.Value = 1 Then
      ImprimirREQ CDbl(idReq)
   End If
   
   dDaoReq.ExecutaSQL ("update requisicaomercadoria set situacao='Em Atendimento' where id=" & idReq)
   
   idReq = ""
   QT = ""
   lblTamanho = ""
   lblCor = ""
   lblOBS = ""
   
End If


Exit Sub
akdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdEmFalta_Click()
If idReqEmAtendimento <> "" Then
   dDaoReq.ExecutaSQL ("update requisicaomercadoria set situacao='Em Falta' where id=" & idReqEmAtendimento)
   idReqEmAtendimento = ""
End If

Exit Sub
akdjsk:
MsgBox Err.Description

End Sub

Private Sub dbgEmatendimento_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo akdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgEmatendimento.DataSource
If rstTmp.AbsolutePosition > 0 Then
    idReqEmAtendimento = rstTmp.Fields("id").Value
End If

 

Exit Sub
akdjsk:
MsgBox Err.Description


End Sub

Private Sub dbgRequisicao_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo akdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgRequisicao.DataSource

DadosProduto_UI rstTmp

Exit Sub
akdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
If Not InicializaUI Then Unload Me
End Sub

Private Sub Form_Load()
    dDaoReq.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoReq.FechaConexaoUniversal , True
End Sub

Function InicializaUI() As Boolean
On Error GoTo akdjsk

If Not dbgRequisicao_UI Then Exit Function
    
    
InicializaUI = True

Exit Function
akdjsk:
MsgBox Err.Description

End Function

Function PesquisarRequisicoes(cSituacao As String, Optional nReq As Long, Optional LimiteLinhas As Integer) As ADODB.Recordset
On Error GoTo akdjsk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoReq.GerarResultSet("SELECT  " & IIf(LimiteLinhas > 0, "top " & CStr(LimiteLinhas), "") & " RequisicaoMercadoria.quantidade, RequisicaoMercadoria.id,  cadproduto.Codigo AS ProdutoCodigo, isnull(cadproduto.nome,'') AS ProdutoNome, isnull(itensgradeproduto.cor,'') AS ProdutoCor, " & _
                      "isnull(itensgradeproduto.tamanho,'') AS ProdutoTamanho, usuario.nome AS Usuario, vendedor.nome AS Vendedor, RequisicaoMercadoria.VisualizadoEm, " & _
                      "RequisicaoMercadoria.Situacao , RequisicaoMercadoria.DataSituacao, RequisicaoMercadoria.OBS,RequisicaoMercadoria.DataHoraReq, itensgradeproduto.codbarraforn " & _
                        "FROM         vendedor INNER JOIN " & _
                                              "itensgradeproduto INNER JOIN " & _
                                              "cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN " & _
                                              "RequisicaoMercadoria INNER JOIN " & _
                                              "usuario ON RequisicaoMercadoria.CodUsuario = usuario.codigo ON itensgradeproduto.chaveunica = RequisicaoMercadoria.CodProd ON " & _
                                              "Vendedor.codigo = RequisicaoMercadoria.CodVendedor  where  " & IIf(cSituacao = "", "RequisicaoMercadoria.Situacao is null", "RequisicaoMercadoria.Situacao='" & cSituacao & "'") & IIf(nReq > 0, " and RequisicaoMercadoria.id=" & nReq, "") & " order by RequisicaoMercadoria.DataHoraReq desc ")

'Set dbgRequisicao.DataSource = rstTmp

Set PesquisarRequisicoes = rstTmp

Exit Function
akdjsk:
MsgBox Err.Description

End Function


Function dbgRequisicao_UI() As Boolean
On Error GoTo akdjsk
Dim nrow As Integer
Dim rstTmp As New ADODB.Recordset


nrow = dbgRequisicao.Row

Set rstTmp = PesquisarRequisicoes("")

Set dbgRequisicao.DataSource = rstTmp

If nrow > -1 And nrow < rstTmp.RecordCount Then
    dbgRequisicao.Row = nrow
End If

If rstTmp.RecordCount > 0 Then
    dbgRequisicao_RowColChange 0, 0
End If


dbgRequisicao_UI = True
 

Exit Function
akdjsk:
MsgBox Err.Description

End Function
Function dbgRequisicao_Atendidas_UI() As Boolean
On Error GoTo akdjsk
Dim nrow As Integer
Dim rstTmp As New ADODB.Recordset


nrow = dbgAtendidas.Row

Set rstTmp = PesquisarRequisicoes("Atendido", , 10)

Set dbgAtendidas.DataSource = rstTmp

If nrow > -1 And nrow < rstTmp.RecordCount Then
    dbgAtendidas.Row = nrow
End If

dbgRequisicao_Atendidas_UI = True
 

Exit Function
akdjsk:
MsgBox Err.Description

End Function
Function dbgRequisicao_EmFalta_UI() As Boolean
On Error GoTo akdjsk
Dim nrow As Integer
Dim rstTmp As New ADODB.Recordset


nrow = dbgEmFalta.Row

Set rstTmp = PesquisarRequisicoes("Em Falta", , 10)

Set dbgEmFalta.DataSource = rstTmp

If nrow > -1 And nrow < rstTmp.RecordCount Then
    dbgEmFalta.Row = nrow
End If

dbgRequisicao_EmFalta_UI = True
 

Exit Function
akdjsk:
MsgBox Err.Description

End Function

Function dbgRequisicao_EmAtendimento_UI() As Boolean
On Error GoTo akdjsk
Dim nrow As Integer
Dim rstTmp As New ADODB.Recordset


nrow = dbgEmatendimento.Row

Set rstTmp = PesquisarRequisicoes("Em Atendimento")

Set dbgEmatendimento.DataSource = rstTmp

If nrow > -1 And nrow < rstTmp.RecordCount Then
    dbgEmatendimento.Row = nrow
End If

dbgRequisicao_EmAtendimento_UI = True
 

Exit Function
akdjsk:
MsgBox Err.Description

End Function



Function DadosProduto_UI(rstDadosProduto As ADODB.Recordset) As Boolean
On Error GoTo akdjsk


lblProduto = rstDadosProduto.Fields("ProdutoCodigo").Value & "-" & rstDadosProduto.Fields("ProdutoNome").Value
lblCor = rstDadosProduto.Fields("ProdutoCor").Value
lblTamanho = rstDadosProduto.Fields("ProdutoTamanho").Value
idReq = rstDadosProduto.Fields("id").Value
QT = rstDadosProduto.Fields("quantidade").Value
lblOBS = rstDadosProduto.Fields("obs").Value

DadosProduto_UI = True
 

Exit Function
akdjsk:
MsgBox Err.Description

End Function




Private Sub Timer1_Timer()
dbgRequisicao_UI
dbgRequisicao_EmAtendimento_UI
dbgRequisicao_EmFalta_UI
dbgRequisicao_Atendidas_UI
If dbgRequisicao.Row >= 0 Then

        If lblProduto.BackColor = &H8000000F Then
            lblProduto.BackColor = &HC0FFFF
            beep
        Else
            lblProduto.BackColor = &H8000000F
        End If

Else
    lblProduto.BackColor = &H8000000F
    lblProduto = ""
End If

End Sub

Function ImprimirREQ(nReq As Long) As Boolean
On Error GoTo akdjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = PesquisarRequisicoes("", nReq)
With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       Dim vPortaImpressora  As String
       Dim ArvImpresso1 As String
       Dim cDetalhes As String
       
       vPortaImpressora = GetImpressoraOrcamento()
       If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") Then
           Open Trim(vPortaImpressora) For Output As #1
       Else
           Open "DinArquivImpresso.dai" For Output As #1
           ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
       End If
       
       While Not .EOF
                 Print #1, "------------------------------------------------"
                 Print #1, "REQUISICAO DE MERCADORIA - NRO: " & rstTmp.Fields("ID").Value
                 Print #1, "------------------------------------------------"
                 Print #1, "VENDEDOR  : " & IIf(Not IsNull(rstTmp.Fields("Vendedor").Value), rstTmp.Fields("Vendedor").Value, "")
                  
                 Print #1, "PRODUTO   : " & rstTmp.Fields("ProdutoCodigo").Value & " - " & IIf(Not IsNull(rstTmp.Fields("ProdutoNome").Value), rstTmp.Fields("ProdutoNome").Value, "")
                 If Not IsNull(rstTmp.Fields("CODBARRAFORN").Value) Then
                    Print #1, "COD. BARRA: " & Left(IIf(Not IsNull(rstTmp.Fields("CODBARRAFORN").Value), rstTmp.Fields("CODBARRAFORN").Value, ""), 40)
                 End If
                 cDetalhes = Left(IIf(IsNull(rstTmp.Fields("ProdutoCor").Value), "", rstTmp.Fields("ProdutoCor").Value) & " " & IIf(IsNull(rstTmp.Fields("ProdutoTamanho").Value), "", rstTmp.Fields("ProdutoTamanho").Value), 40)
                 
                 If Len(Trim(cDetalhes)) > 0 Then
                    Print #1, "DETALHES  : " & cDetalhes
                 End If
                 Print #1, "QUANT    : " & Left(IIf(Not IsNull(rstTmp.Fields("quantidade").Value), rstTmp.Fields("quantidade").Value, ""), 40)
                 If Len(rstTmp.Fields("obs").Value) > 0 Then
                    Print #1, "OBS    : " & rstTmp.Fields("obs").Value
                 End If
                 Print #1, "------------------------------------------------"
                 
                 If .RecordCount > 1 And .AbsolutePosition < .RecordCount Then
                    Print #1, " "
                    Print #1, " "
                    Print #1, " "
                    Print #1, " "
                 End If
                 
                 .MoveNext
       Wend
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
            Dim ArvImpresso2 As String
            Open ArvImpresso1 For Input As #1
                 ArvImpresso2 = Input(LOF(1), #1)
            Close
            impressora.ShowPrinter
            Printer.Print " "
            Printer.Print " "
            Printer.Print ArvImpresso2
            Printer.EndDoc
       End If
    End If
End With


ImprimirREQ = True

Exit Function
akdjsk:
MsgBox Err.Description

End Function
