VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ConsultarAuditoria 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Auditoria do uso ( DinnamuS )"
   ClientHeight    =   6975
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11985
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtAcao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2805
      Left            =   105
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Top             =   3930
      Width           =   11610
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Imprimir"
      Height          =   315
      Left            =   6615
      TabIndex        =   10
      Top             =   525
      Width           =   1650
   End
   Begin VB.ComboBox cbAcao 
      Height          =   315
      ItemData        =   "ConsultarAuditoria.frx":0000
      Left            =   870
      List            =   "ConsultarAuditoria.frx":001C
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   510
      Width           =   3795
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   315
      Left            =   4830
      TabIndex        =   4
      Top             =   540
      Width           =   1650
   End
   Begin MSMask.MaskEdBox DataI 
      Height          =   315
      Left            =   5190
      TabIndex        =   1
      Top             =   135
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo usuario 
      Bindings        =   "ConsultarAuditoria.frx":0095
      Height          =   315
      Left            =   870
      TabIndex        =   0
      Top             =   135
      Width           =   3795
      _ExtentX        =   6694
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      BoundColumn     =   "codigo"
      Text            =   ""
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultarAuditoria.frx":00AF
      Height          =   2850
      Left            =   90
      TabIndex        =   5
      Top             =   945
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   5027
      _Version        =   393216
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
         DataField       =   "nome"
         Caption         =   "USUARIO"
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
         DataField       =   "DATA"
         Caption         =   "DATA"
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
         DataField       =   "HORA"
         Caption         =   "HORA"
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
         DataField       =   "MODULO"
         Caption         =   "MODULO"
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
         DataField       =   "ACAO"
         Caption         =   "ACAO"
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
            ColumnWidth     =   1635,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   6689,764
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc AUDITORIA 
      Height          =   330
      Left            =   8190
      Top             =   885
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
      RecordSource    =   "select * from AUDITORIA WHERE CODIGO=NULL"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc adousuarios 
      Height          =   330
      Left            =   2445
      Top             =   2745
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
      RecordSource    =   "select * from usuario order by nome"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox DataF 
      Height          =   315
      Left            =   6990
      TabIndex        =   2
      Top             =   135
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   2835
      Top             =   3975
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
   Begin Crystal.CrystalReport RelAuditoria 
      Left            =   4215
      Top             =   6015
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "auditoria.rpt"
      WindowTitle     =   "AUDITORIA"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label Label4 
      Caption         =   "Ação"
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
      Left            =   150
      TabIndex        =   9
      Top             =   555
      Width           =   825
   End
   Begin VB.Label Label3 
      Caption         =   "A"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   6600
      TabIndex        =   8
      Top             =   165
      Width           =   1245
   End
   Begin VB.Label Label2 
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4755
      TabIndex        =   7
      Top             =   195
      Width           =   1245
   End
   Begin VB.Label Label1 
      Caption         =   "Usuário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   135
      TabIndex        =   6
      Top             =   195
      Width           =   1245
   End
End
Attribute VB_Name = "ConsultarAuditoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo sdkskdj
If Not IsDate(datai) Or Not IsDate(dataf) Then
    MsgBox "Data invalida", vbInformation, "Auditoria"
    Exit Sub
End If

If Not IsNumeric(usuario.BoundText) And usuario <> "<< TODOS OS USUARIOS >>" Then
   MsgBox "Informe um usuario valido!!!", vbInformation
   Exit Sub
End If

Dim cAcaoBusca As String

If cbAcao = "EXTORNO" Then
   cAcaoBusca = "ACAO LIKE 'EXTORNOU VENDA%'"
ElseIf cbAcao = "LIBERAÇAO DE DESCONTO" Then
       cAcaoBusca = "MODULO='Liberação/Desconto' AND ACAO LIKE 'NOTA%'"
ElseIf cbAcao = "CAIXA" Then
       cAcaoBusca = "MODULO= 'CAIXA'"
ElseIf cbAcao = "VENDA SEM ESTOQUE" Then
       cAcaoBusca = "MODULO='Venda sem estoque'"
ElseIf cbAcao = "ESTOQUE" Then
       cAcaoBusca = "MODULO='ESTOQUE'"
ElseIf cbAcao = "TRANSFERENCIAS" Then
       cAcaoBusca = "MODULO LIKE 'TRANSF%'"
End If

AUDITORIA.RecordSource = "select usuario.nome,data,hora,modulo,acao from auditoria inner join usuario on usuario.codigo = auditoria.usuario where data>='" & Format(datai, "mm/dd/yy") & "' and data <='" & Format(dataf, "mm/dd/yy") & "' " & IIf(Len(Trim(cAcaoBusca)) > 0, " AND " & cAcaoBusca, "") & IIf(usuario <> "<< TODOS OS USUARIOS >>", "and usuario.codigo=" & usuario.BoundText, "")
AUDITORIA.Refresh

Exit Sub
sdkskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo SKDJSKDJS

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
     !datai = IIf(Not IsDate(datai), CDate("01/01/1901"), datai)
     !dataf = IIf(Not IsDate(dataf), CDate("01/01/1901"), dataf)
     !PARTEXTO1 = cbAcao
     .Update
End With

If cbAcao = "EXTORNO" Then
   cAcaoBusca = "{AUDITORIA.ACAO} LIKE 'EXTORNOU VENDA*'"
ElseIf cbAcao = "LIBERAÇAO DE DESCONTO" Then
       cAcaoBusca = "{AUDITORIA.MODULO}='Liberação/Desconto' AND {AUDITORIA.ACAO} LIKE 'NOTA%'"
ElseIf cbAcao = "CAIXA" Then
       cAcaoBusca = "{AUDITORIA.MODULO}= 'CAIXA'"
ElseIf cbAcao = "VENDA SEM ESTOQUE" Then
       cAcaoBusca = "{AUDITORIA.MODULO}='Venda sem estoque'"
ElseIf cbAcao = "ESTOQUE" Then
       cAcaoBusca = "{AUDITORIA.MODULO}='ESTOQUE'"
ElseIf cbAcao = "TRANSFERENCIAS" Then
       cAcaoBusca = "{AUDITORIA.MODULO} LIKE 'TRANSF*'"
ElseIf cbAcao = "ALTERAÇÕES" Then
       cAcaoBusca = "{AUDITORIA.MODULO} LIKE 'ALTER*'"
End If


AUDITORIA.Refresh

LogarRelatorio RelAuditoria

RelAuditoria.WindowState = crptMaximized
    

RelAuditoria.SelectionFormula = "{auditoria.data}>=#" & Format(datai, "mm/dd/yy") & "# and {auditoria.data} <=#" & Format(dataf, "mm/dd/yy") & "# " & IIf(Len(Trim(cAcaoBusca)) > 0, " AND " & cAcaoBusca, "") & IIf(usuario <> "<< TODOS OS USUARIOS >>", " and {usuario.codigo}=" & usuario.BoundText, "")
RelAuditoria.RetrieveDataFiles
     

RelAuditoria.Action = 1
   Exit Sub
SKDJSKDJS:
   MsgBox Err.Description
   

End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjskd

With AUDITORIA.Recordset
     If .AbsolutePosition > 0 Then
        txtAcao = IIf(IsNull(.Fields("acao").Value), "", .Fields("acao").Value)
     Else
        txtAcao = ""
     End If
End With


Exit Sub
sdkjskd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

        nRet = VerificaAcesso("relcurvaabc")
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

datai = Date
dataf = Date
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub usuario_LostFocus()
If Len(Trim(usuario)) = 0 Then usuario = "<< TODOS OS USUARIOS >>"
End Sub
