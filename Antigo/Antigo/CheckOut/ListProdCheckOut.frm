VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ListaProdCheckOut 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Consulta de Mercadorias em estoque"
   ClientHeight    =   8970
   ClientLeft      =   0
   ClientTop       =   4935
   ClientWidth     =   7065
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   ForeColor       =   &H00000000&
   Icon            =   "ListProdCheckOut.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   7065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmGradeProdutos 
      BackColor       =   &H00000000&
      Height          =   2295
      Left            =   120
      TabIndex        =   5
      Top             =   6480
      Width           =   6855
      Begin MSDataGridLib.DataGrid dbgEstoque 
         Height          =   945
         Left            =   3030
         TabIndex        =   18
         Top             =   1095
         Width           =   3690
         _ExtentX        =   6509
         _ExtentY        =   1667
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "NomeFilial"
            Caption         =   "Filial"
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
            DataField       =   "Estoque"
            Caption         =   "Estoque"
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
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "codbarraint"
         DataSource      =   "tabeladegrades"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2295
         TabIndex        =   15
         Top             =   540
         Width           =   1815
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "Preco"
         DataSource      =   "tabeladegrades"
         Height          =   615
         Left            =   150
         TabIndex        =   12
         Top             =   1410
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   1085
         _Version        =   393216
         ForeColor       =   16576
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;-R$#,##0.00"
         PromptChar      =   "_"
      End
      Begin VB.TextBox txRef 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "referencia"
         DataSource      =   "tabeladegrades"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4110
         TabIndex        =   11
         Top             =   540
         Width           =   2685
      End
      Begin VB.TextBox txTamanho 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "tamanho"
         DataSource      =   "tabeladegrades"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1095
         TabIndex        =   10
         Top             =   540
         Width           =   1200
      End
      Begin VB.TextBox txCor 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "cor"
         DataSource      =   "tabeladegrades"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   540
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cod Barra Interno:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2295
         TabIndex        =   14
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Preço:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   150
         TabIndex        =   13
         Top             =   1110
         Width           =   2775
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Referência:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4110
         TabIndex        =   8
         Top             =   240
         Width           =   2685
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Tamanho:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1095
         TabIndex        =   7
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cor:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ListProdCheckOut.frx":1CFA
      Height          =   5250
      Left            =   105
      TabIndex        =   2
      Top             =   1215
      Width           =   6840
      _ExtentX        =   12065
      _ExtentY        =   9260
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   16352576
      ForeColor       =   16777215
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
         Weight          =   700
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
         MarqueeStyle    =   3
         AllowFocus      =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            WrapText        =   -1  'True
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            ColumnWidth     =   5430,047
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   390
      Left            =   1440
      Top             =   1560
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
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
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   1440
      Top             =   1560
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   1800
      TabIndex        =   0
      Top             =   195
      Width           =   3435
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Selecionar Produto"
      Height          =   360
      Left            =   5280
      TabIndex        =   1
      Top             =   195
      Width           =   1650
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   390
      Left            =   1440
      Top             =   1560
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"ListProdCheckOut.frx":1D15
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
   Begin VB.TextBox chaveid 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   1440
      TabIndex        =   4
      Top             =   1560
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.Label Label9 
      BackColor       =   &H00F0F7F9&
      BorderStyle     =   1  'Fixed Single
      DataField       =   "nome"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1065
      TabIndex        =   17
      Top             =   660
      Width           =   5880
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Produto:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar Descrição"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   1875
   End
End
Attribute VB_Name = "ListaProdCheckOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public NumRegSele As Currency
Public naoletecla  As Integer
Public CodTabelaPreco As Integer

Private Sub chaveid_Change()
On Error GoTo eorork

tabeladegrades.RecordSource = "SELECT itensgradeproduto.*, Itenstabelapreco.PRECOVENDA AS Preco FROM itensgradeproduto INNER JOIN Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto where itensgradeproduto.codigo=" & Val(chaveid) & " AND Itenstabelapreco.Codigo =" & CodTabelaPreco
tabeladegrades.Refresh
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = CheckOut.dDao.GerarResultSet("select filial.nomefilial,estoquefilial.estoque from filial inner join estoquefilial on filial.codigofilial=estoquefilial.codigofilial and filial.codigoloja=estoquefilial.codigoloja where estoquefilial.codigoproduto=" & tabeladegrades.Recordset.Fields("chaveunica").Value & " and filial.codigofilial=" & CheckOut.nFilial)
    
    Set dbgEstoque.DataSource = rstTmp
Else
    Set dbgEstoque.DataSource = Nothing
End If


Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo eorork
    
    If Len(Trim(Text1.Text)) > 0 Then
        If IsNumeric(Text1.Text) = True Then
            CheckOut.CodProd = Text1.Text
        Else
            CheckOut.CodProd = ""
        End If
    End If
    Unload Me

Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo dkjdfkj




Exit Sub
dkjdfkj:
MsgBox Err.Description



End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkj
 
If KeyAscii = 13 Then
    KeyAscii = 0
    If tabeladegrades.Recordset.RecordCount > 0 Then
        Text1.Text = tabeladegrades.Recordset!codbarraint
    End If
    DoEvents
    Text1.SetFocus
    Text1.SelLength = Len(Text1.Text)
End If

If KeyAscii = 27 Then
    Unload Me
End If

If KeyAscii > 40 Or KeyAscii = vbKeyBack Then
   Text1.SetFocus
   SendKeys "{" & Chr(KeyAscii) & "}"
   naoletecla = 0
End If
 
Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_SelChange(Cancel As Integer)
On Error GoTo DFKJFDKJ
    
    With datPrimaryrs.Recordset
        If Not !AbilitarTEF Then
            Check1.Value = 0
        End If
    End With
    
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo erorlfk

    tabeladegrades.RecordSource = "SELECT itensgradeproduto.*, Itenstabelapreco.PRECOVENDA AS Preco FROM itensgradeproduto INNER JOIN Itenstabelapreco ON itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto where itensgradeproduto.codigo is null AND Itenstabelapreco.Codigo =" & CodTabelaPreco
    tabeladegrades.Refresh
            
    'DoEvents
    'Me.Height = 10
    'Me.Top = CheckOut.Top
    'Me.Left = (CheckOut.Width / 2) - (Me.Width / 2)
    'Me.Height = CheckOut.Height
            
    Text1 = ""
    Text1.SetFocus

Exit Sub
erorlfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_DblClick()
            
    If tabeladegrades.Recordset.RecordCount > 0 Then
        Text1.Text = tabeladegrades.Recordset!codbarraint
        Command1_Click
    End If
            
End Sub




Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo eorork

If KeyAscii = 13 And Len(Trim(Text1.Text)) > 0 Then
    Command1_Click
End If

Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo RJKRJK

If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
    If datPrimaryrs.Recordset.RecordCount > 0 Then
        dbgrid1.SetFocus
    Else
        MsgBox "Nenhum registro localizado", vbExclamation
        Exit Sub
    End If
   
   If KeyCode = vbKeyUp Then
      SendKeys "{up}"
   Else
      SendKeys "{down}"
   End If
End If

If KeyCode >= 32 Then
    If Len(Trim(Text1.Text)) > 0 Then
        datPrimaryrs.RecordSource = "SELECT * FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' and loja=" & RetornaCodigoLojaMatriz
        datPrimaryrs.Refresh
        If datPrimaryrs.Recordset.RecordCount = 0 Then
            MsgBox "Nenhum registro localizado", vbExclamation
            Exit Sub
        End If
        
    End If
End If

If KeyCode = 27 Then
     Unload Me
End If

Exit Sub
RJKRJK:
MsgBox Err.Description
End Sub

