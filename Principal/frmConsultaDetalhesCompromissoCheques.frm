VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmConsultaDetalhesCompromissoCheques 
   BorderStyle     =   0  'None
   Caption         =   "Detalhamento dos Documentos"
   ClientHeight    =   8340
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13065
   LinkTopic       =   "Form2"
   ScaleHeight     =   8340
   ScaleWidth      =   13065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   435
      Left            =   9450
      TabIndex        =   13
      Top             =   7860
      Width           =   1680
   End
   Begin VB.Frame Frame2 
      Caption         =   "Situação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   60
      TabIndex        =   11
      Top             =   1200
      Width           =   5625
      Begin MSDataListLib.DataCombo cbSituacao 
         Height          =   315
         Left            =   300
         TabIndex        =   12
         Top             =   240
         Width           =   4905
         _ExtentX        =   8652
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
   End
   Begin MSMask.MaskEdBox mskTotalValor 
      Height          =   345
      Left            =   5730
      TabIndex        =   8
      Top             =   1560
      Width           =   1995
      _ExtentX        =   3519
      _ExtentY        =   609
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   " R$ #,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   435
      Left            =   11130
      TabIndex        =   6
      Top             =   7860
      Width           =   1680
   End
   Begin VB.Frame Frame1 
      Height          =   60
      Left            =   0
      TabIndex        =   5
      Top             =   7755
      Width           =   13020
   End
   Begin MSDataGridLib.DataGrid dbgDetalhes 
      Height          =   5715
      Left            =   45
      TabIndex        =   4
      Top             =   1995
      Width           =   12825
      _ExtentX        =   22622
      _ExtentY        =   10081
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "NomeCliente"
         Caption         =   "Cliente"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "agencia1"
         Caption         =   "Agencia"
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
         DataField       =   "banco"
         Caption         =   "Banco"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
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
      BeginProperty Column05 
         DataField       =   "numerocheque"
         Caption         =   "Cheque"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "##,##0.00 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "emissao"
         Caption         =   "Emissão"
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
      BeginProperty Column07 
         DataField       =   "situacao"
         Caption         =   "Situacao"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "datamov"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   2594,835
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1275,024
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1649,764
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1140,095
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame4 
      Height          =   60
      Left            =   -210
      TabIndex        =   0
      Top             =   1080
      Width           =   13230
   End
   Begin MSMask.MaskEdBox mskTotalPago 
      Height          =   345
      Left            =   8580
      TabIndex        =   10
      Top             =   3075
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   609
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   " R$ #,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin Crystal.CrystalReport crpDocApagar 
      Left            =   7515
      Top             =   7905
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "cheques05.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   4500
      Top             =   4950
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ParRelatorios"
      Caption         =   "Adodc2"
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
   Begin VB.Label Label3 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TOTAL PAGO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   7065
      TabIndex        =   9
      Top             =   3075
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TOTAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5730
      TabIndex        =   7
      Top             =   1305
      Width           =   1995
   End
   Begin VB.Label lblMensagem 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Detalhes dos Cheques"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   675
      Left            =   330
      TabIndex        =   2
      Top             =   105
      Width           =   11040
   End
   Begin VB.Label lblDia 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   -270
      TabIndex        =   1
      Top             =   705
      Width           =   13290
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808080&
      Caption         =   "Label1"
      Height          =   780
      Left            =   -270
      TabIndex        =   3
      Top             =   15
      Width           =   13290
   End
End
Attribute VB_Name = "frmConsultaDetalhesCompromissoCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cSelecionFormula As String
Public cLegendaRelatorio As String
Private Sub cbSituacao_Change()
On Error Resume Next

If IsNumeric(cbSituacao.BoundText) Then
   FiltrarPorSituacao dbgDetalhes.DataSource, cbSituacao.BoundText
End If
End Sub

Private Sub cmdImprimir_Click()
On Error GoTo skdjskdjsk
        
Adodc1.Refresh
If Adodc1.Recordset.RecordCount > 0 Then
    Adodc1.Recordset.MoveFirst
    While Not Adodc1.Recordset.EOF
                Adodc1.Recordset.Delete
                Adodc1.Recordset.MoveNext
    Wend
End If
With Adodc1.Recordset
    .AddNew
    !Codigo = nreg
    !datai = IIf(Not IsDate(datai), CDate("01/01/1901"), datai)
    !dataf = IIf(Not IsDate(dataf), CDate("01/01/1901"), dataf)
    !partexto1 = cLegendaRelatorio
    .Update
End With

 

LogarRelatorio crpDocApagar

crpDocApagar.WindowState = crptMaximized
crpDocApagar.SelectionFormula = cSelecionFormula
 
crpDocApagar.Action = 1
        
        Exit Sub
skdjskdjsk:
        MsgBox Err.Description

End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo dkjsdks

Dim clValores As New Collection

Set clValores = SomaValores(dbgDetalhes.DataSource)
 
mskTotalValor = clValores(1)
mskTotalPago = clValores(2)

Exit Sub

dkjsdks:
MsgBox Err.Description
Resume Next
End Sub

Function SomaValores(rstValores As ADODB.Recordset) As Collection
On Error GoTo dfkjdfk

Dim nValorDoc As Currency
Dim nValorPg As Currency
Dim clValores As New Collection
With rstValores
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  nValorDoc = nValorDoc + IIf(IsNull(!valor), 0, !valor)
                  nValorPg = nValorPg + IIf(IsNull(!valorpago), 0, !valorpago)
                  .MoveNext
        Wend
     End If
End With
clValores.Add nValorDoc
clValores.Add nValorPg
Set SomaValores = clValores

Exit Function
dfkjdfk:
MsgBox Err.Description
 
 

End Function

Private Sub Option2_Click()

End Sub

Function FiltrarPorSituacao(rstListagem As ADODB.Recordset, nTipoListagem As Integer)
On Error GoTo dksjdksj

 If nTipoListagem = -1 Then
    rstListagem.Filter = "codsituacao <> ''"
 Else
    rstListagem.Filter = "codsituacao='" & nTipoListagem & "'"
 End If
 
 Form_Activate


Exit Function
dksjdksj:
MsgBox Err.Description
End Function


Function PreencheComboSituacao()
On Error GoTo sdjshdjs

Dim cnConexao As New ADODB.Connection

cnConexao.Open Form1.lojaAtual.ConnectionString
cnConexao.CursorLocation = adUseClient
Set cbSituacao.RowSource = cnConexao.Execute("select CODIGO,DESCRICAO from situacaoch UNION  SELECT -1,'<< TODAS AS SITUAÇÕES >>'")
cbSituacao.ListField = "descricao"
cbSituacao.BoundColumn = "codigo"
 

Exit Function
sdjshdjs:
MsgBox Err.Description
Resume Next

End Function

Private Sub Form_Load()
    PreencheComboSituacao
End Sub
