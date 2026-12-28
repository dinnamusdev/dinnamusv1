VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelatorioComissaoOS 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Comissão de Responsável - OS"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   660
      Left            =   1155
      TabIndex        =   5
      Top             =   1680
      Width           =   2205
   End
   Begin VB.CheckBox ckResumido 
      Caption         =   "Relatorio Resumido"
      Height          =   330
      Left            =   150
      TabIndex        =   4
      Top             =   1050
      Width           =   2640
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   330
      Left            =   1290
      TabIndex        =   2
      Top             =   570
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo cbResponsavel 
      Bindings        =   "RelatorioComissaoOS.frx":0000
      Height          =   315
      Left            =   1305
      TabIndex        =   1
      Top             =   150
      Width           =   3075
      _ExtentX        =   5424
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   330
      Left            =   2940
      TabIndex        =   3
      Top             =   585
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc AdoResp 
      Height          =   330
      Left            =   1755
      Top             =   1815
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from responsaveis"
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
   Begin Crystal.CrystalReport Relcomissao 
      Left            =   2415
      Top             =   1800
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowBorderStyle=   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   390
      Left            =   1590
      Top             =   1590
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ParRelatorios"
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
   Begin VB.Label Label3 
      Caption         =   "A"
      Height          =   285
      Left            =   2640
      TabIndex        =   7
      Top             =   615
      Width           =   1140
   End
   Begin VB.Label Label2 
      Caption         =   "De:"
      Height          =   285
      Left            =   150
      TabIndex        =   6
      Top             =   645
      Width           =   1140
   End
   Begin VB.Label Label1 
      Caption         =   "Responsável"
      Height          =   285
      Left            =   105
      TabIndex        =   0
      Top             =   210
      Width           =   1140
   End
End
Attribute VB_Name = "RelatorioComissaoOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cbResponsavel_LostFocus()
If Len(Trim(cbResponsavel)) = 0 Then cbResponsavel = "<< TODOS >>"
End Sub

Private Sub Command1_Click()
On Error GoTo sdkskj

If Not IsDate(datai) Then
   MsgBox "Data Inicial Invalida !!!", vbInformation
   Exit Sub
End If
If Not IsDate(dataf) Then
   MsgBox "Data Final Invalida !!!", vbInformation
   Exit Sub
End If

    paramentros.Refresh
    With paramentros.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      .Delete
                      .MoveFirst
            Wend
        End If
        .AddNew
        !Codigo = Form1.lojaAtual.Recordset!Codigo
        !datai = datai
        !dataf = dataf
       
        .Update
 
    End With
 

If ckResumido.Value = 1 Then
  Relcomissao.ReportFileName = "ComissaoServicoProdutoResumido.rpt"
Else
   Relcomissao.ReportFileName = "ComissaoServicoProduto.rpt"
End If
Relcomissao.LogOnServer "pdssql.dll", "MATRIZ", "principal", "sa", "sa"
Relcomissao.SelectionFormula = "{ConsultaComissao_OS.datacomissao}>=#" & Format(datai, "mm/dd/yy") & _
                                "# and {ConsultaComissao_OS.datacomissao}<=#" & Format(dataf, "mm/dd/yy") & _
                                "# and {ConsultaComissao_OS.loja}=" & Form1.lojaAtual.Recordset!Codigo & _
                                IIf(cbResponsavel = "<< TODOS >>", "", " AND {ConsultaComissao_OS.CODRESPONSAVEL}=" & cbResponsavel.BoundText)
Relcomissao.RetrieveDataFiles
Relcomissao.Action = 1


Exit Sub
sdkskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

