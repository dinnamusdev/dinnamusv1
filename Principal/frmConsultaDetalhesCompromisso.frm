VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmConsultaDetalhesCompromisso 
   BorderStyle     =   0  'None
   Caption         =   "Detalhamento dos Documentos"
   ClientHeight    =   8340
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10470
   LinkTopic       =   "Form2"
   ScaleHeight     =   8340
   ScaleWidth      =   10470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport crpDocApagar 
      Left            =   4515
      Top             =   7785
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "apagar5.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   435
      Left            =   7095
      TabIndex        =   11
      Top             =   7845
      Width           =   1680
   End
   Begin MSMask.MaskEdBox mskTotalValor 
      Height          =   345
      Left            =   4785
      TabIndex        =   8
      Top             =   1200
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
      Left            =   8775
      TabIndex        =   6
      Top             =   7845
      Width           =   1680
   End
   Begin VB.Frame Frame1 
      Height          =   60
      Left            =   0
      TabIndex        =   5
      Top             =   7755
      Width           =   10785
   End
   Begin MSDataGridLib.DataGrid dbgDetalhes 
      Height          =   6030
      Left            =   45
      TabIndex        =   4
      Top             =   1680
      Width           =   10350
      _ExtentX        =   18256
      _ExtentY        =   10636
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
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "titulo"
         Caption         =   "Titulo"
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
         Caption         =   "Fornecedor"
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
         DataField       =   "Vencimento"
         Caption         =   "Vencimento"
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "valorpago"
         Caption         =   "Valor Pago"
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
      BeginProperty Column05 
         DataField       =   "datapagamento"
         Caption         =   "Data Pagamento"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3585,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column05 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame4 
      Height          =   60
      Left            =   -210
      TabIndex        =   0
      Top             =   1080
      Width           =   10785
   End
   Begin MSMask.MaskEdBox mskTotalPago 
      Height          =   345
      Left            =   8400
      TabIndex        =   10
      Top             =   1200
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   1545
      Top             =   3270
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
      Left            =   6885
      TabIndex        =   9
      Top             =   1200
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
      Left            =   3300
      TabIndex        =   7
      Top             =   1200
      Width           =   1485
   End
   Begin VB.Label lblMensagem 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Detalhes dos Documentos"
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
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   9855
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
      Left            =   -180
      TabIndex        =   1
      Top             =   705
      Width           =   10740
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808080&
      Height          =   780
      Left            =   0
      TabIndex        =   3
      Top             =   15
      Width           =   10725
   End
End
Attribute VB_Name = "frmConsultaDetalhesCompromisso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cSelectionFormula As String
Public cLegendaRelatorio  As String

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

crpDocApagar.SelectionFormula = cSelectionFormula
crpDocApagar.RetrieveDataFiles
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
