VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form ResumoFormaPagamento 
   BackColor       =   &H00DEEBEF&
   Caption         =   "Resumo de Formas de Pagamento - Detalhado por Vendedor"
   ClientHeight    =   2730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5520
   Icon            =   "ResumoFormaPagamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2730
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCodFormaPagto 
      Height          =   315
      Left            =   1575
      TabIndex        =   1
      Top             =   480
      Width           =   495
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   915
      Picture         =   "ResumoFormaPagamento.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1815
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   3675
      Picture         =   "ResumoFormaPagamento.frx":2974
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1815
      Width           =   1095
   End
   Begin Crystal.CrystalReport visao 
      Left            =   5880
      Top             =   360
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "ResumoPorFormasDePagamento.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   1545
      TabIndex        =   5
      Top             =   1275
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.TextBox CODVENDEDOR 
      Height          =   315
      Left            =   1575
      TabIndex        =   3
      Top             =   840
      Width           =   495
   End
   Begin MSAdodcLib.Adodc MovEstoque 
      Height          =   390
      Left            =   5490
      Top             =   525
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
      RecordSource    =   "select * from itensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc VisaoEstoque 
      Height          =   390
      Left            =   5415
      Top             =   465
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
      RecordSource    =   "select * from visaomovimentacao "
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
   Begin MSAdodcLib.Adodc gradeprodutos 
      Height          =   390
      Left            =   5430
      Top             =   420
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   5520
      Top             =   360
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
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin VB.TextBox codproduto 
      Height          =   330
      Left            =   5520
      TabIndex        =   9
      Text            =   "Text2"
      Top             =   480
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   5520
      Top             =   360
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
      RecordSource    =   "SELECT * from fornecedores where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc vendedor 
      Height          =   405
      Left            =   5520
      Top             =   360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   714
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
      RecordSource    =   "SELECT * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc subgrupo 
      Height          =   330
      Left            =   5520
      Top             =   360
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
      RecordSource    =   "SELECT * from subgrupo order by descricao"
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
   Begin VB.TextBox codfornreal 
      Height          =   315
      Left            =   5760
      TabIndex        =   10
      Top             =   480
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSDataListLib.DataCombo nomevendedor 
      Bindings        =   "ResumoFormaPagamento.frx":3576
      Height          =   315
      Left            =   2085
      TabIndex        =   4
      Top             =   855
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc parametros 
      Height          =   330
      Left            =   5520
      Top             =   360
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
      RecordSource    =   "select * from parRelatorios"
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
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   3375
      TabIndex        =   6
      Top             =   1290
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo dcFormaPagto 
      Bindings        =   "ResumoFormaPagamento.frx":358D
      Height          =   315
      Left            =   2085
      TabIndex        =   2
      Top             =   480
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcLojas 
      Bindings        =   "ResumoFormaPagamento.frx":35A4
      Height          =   315
      Left            =   1575
      TabIndex        =   0
      Top             =   105
      Width           =   3045
      _ExtentX        =   5371
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loja"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   4
      Left            =   180
      TabIndex        =   16
      Top             =   165
      Width           =   375
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Formas/Pagto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   3
      Left            =   180
      TabIndex        =   15
      Top             =   540
      Width           =   1560
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   75
      TabIndex        =   14
      Top             =   1710
      Width           =   5295
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Até:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   2
      Left            =   2955
      TabIndex        =   13
      Top             =   1320
      Width           =   360
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   1
      Left            =   1110
      TabIndex        =   12
      Top             =   1305
      Width           =   315
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   540
      TabIndex        =   11
      Top             =   915
      Width           =   885
   End
End
Attribute VB_Name = "ResumoFormaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao
Public cRefaz As String


Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !nome
              codfornreal = !idunico
              datai.SetFocus
              
           End If
      End With
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With


Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODVENDEDOR_GotFocus()
On Error GoTo asdasd
'If IsNumeric(dcLojas.BoundText) Then
    vendedor.RecordSource = "select * from vendedor " & IIf(IsNumeric(dcLojas.BoundText), "where loja=" & dcLojas.BoundText, "") & " order by nome"
    vendedor.Refresh
'End If
Exit Sub
asdasd:
MsgBox Err.Description
End Sub

Private Sub CODVENDEDOR_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   
   If Len(Trim(CODVENDEDOR)) = 0 Or Val(CODVENDEDOR) = 0 Then
       'nomevendedor.SetFocus
   Else
      With vendedor.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODVENDEDOR) & "'")
                If .EOF Then
                    MsgBox "Vendedor não cadastrado", vbInformation, "Consulta de Vendedores"
                    CODVENDEDOR = ""
                Else
                    nomevendedor = !nome
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo dfkjgfkj

Parametros.Refresh
  With Parametros.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
                    .Delete
                    .MoveNext
          Wend
          .AddNew
          !codigo = IIf(Not IsNumeric(dcLojas.BoundText), Form1.lojaAtual.Recordset!codigo, dcLojas.BoundText)
          If IsDate(datai) Then
            !dataf = dataf
            !datai = datai
          End If
       
          .Update
       End If
  End With



VisaoEstoque.Refresh
With VisaoEstoque.Recordset
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
             .Delete
             .MoveNext
       Wend
    End If
    
End With
 
LogarRelatorio visao

'If Not IsDate(datai) Then
'   visao.SelectionFormula = "{CADPRODUTO.GRUPO} " & IIf(Val(CODGRUPO) = 0, "<>''", "='" & (CODGRUPO) & "'") & " and {cadproduto.subgrupo} " & IIf(Val(CODSUBGRUPO) = 0, "<>''", "='" & (CODSUBGRUPO) & "'") & " and " & IIf(Len(Trim(CODFORN)) = 0 Or Trim(CODFORN) = "0", "{dadosorc.codigoorcamento}<>0", "{forneceproduto.codigoforn}=" & (codfornreal)) & " and {dadosorc.codvendedor} " & IIf(Val(CODVENDEDOR) = 0, "<>''", "='" & (CODVENDEDOR) & "'") & cComplemento & " and {dadosorc.loja}=" & Form1.LojaAtual.Recordset!Codigo
'Else
    visao.SelectionFormula = " {dadosorc.data}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {dadosorc.data}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# " & cComplemento & IIf(Val(CODVENDEDOR) <> 0, " and {dadosorc.codvendedor}='" & (CODVENDEDOR) & "'", "") & IIf(txtCodFormaPagto <> "0", " and {pagtoorc.codforma}='" & dcFormaPagto.BoundText & "'", "") & IIf(IsNumeric(dcLojas.BoundText), " and {dadosorc.loja}=" & dcLojas.BoundText, "")
'End If




visao.WindowShowPrintSetupBtn = True
visao.WindowState = crptMaximized
visao.Action = 1

     

     Exit Sub
dfkjgfkj:
    MsgBox Err.Description
    Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj

If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
       CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If


Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub
Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !chaveunica
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With


Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       datai.SetFocus
    Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
               MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
               DataCombo2 = ""
            Else
               CODFORN = !codigo
               codfornreal = !idunico
               datai.SetFocus
               
            End If
       End With
       
       
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

End If

End Sub

Private Sub dcFormaPagto_LostFocus()
On Error GoTo SKSKDJK
            
If IsNumeric(dcFormaPagto.BoundText) Then
    txtCodFormaPagto = dcFormaPagto.BoundText
Else
    txtCodFormaPagto = "0"
    dcFormaPagto = "TODOS"
End If
            
Exit Sub
SKSKDJK:
MsgBox Err.Description

End Sub

Private Sub dcLojas_LostFocus()
If dcLojas = "" Then
dcLojas = "<TODAS AS LOJAS>"
End If

End Sub

Private Sub Form_Activate()
'nRet = VerificaAcesso(Me.Name)
'            If nRet = 0 Then
'                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
'                Unload Me
'                Exit Sub
 '           End If


'gradeprodutos.Refresh
'VisaoEstoque.Refresh
If cRefaz = "S" Then
 
  InicializarUIFormasDePagamento Form1.lojaAtual.Recordset!codigo
 
 vendedor.RecordSource = "select * from vendedor where loja=" & Form1.lojaAtual.Recordset!codigo
 vendedor.Refresh
 
 Set dcLojas.RowSource = dDao.GerarResultSet("SELECT CODIGO,NOME FROM LOJAS")
 dcLojas.ListField = "NOME"
 dcLojas.BoundColumn = "CODIGO"
 
 
 
 dcLojas.SetFocus
Else
    cRefaz = "S"
End If
 
 
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
cRefaz = "S"
dDao.AbrirConexaoUniversal True
End Sub

Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      
   Else
      With grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !codigo
                   
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub

Private Sub nomevendedor_GotFocus()
CODVENDEDOR_GotFocus
End Sub

Private Sub nomevendedor_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(nomevendedor)) = 0 Or Trim(nomevendedor) = "TODOS" Then
      nomevendedor = "TODOS"
      CODVENDEDOR = 0
      'datai.SetFocus
   Else
      With vendedor.Recordset
                .MoveFirst
                .Find ("nome='" & nomevendedor & "'")
                If .EOF Then
                   MsgBox "Vendedor não encontrado", vbInformation, "Consulta de Vendedores"
                   nomevendedor = ""
                Else
                   CODVENDEDOR = !codigo
                   
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Text1_GotFocus()
Text1.SelStart = 0
Text1.SelLength = Len(Text1)
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj
If KeyAscii = 13 Then
   If Len(Trim(Text1)) = 0 Or Trim(Text1) = "TODOS" Then
      Text1 = "TODOS"

      Exit Sub
   End If
   produtos.Refresh

                         If Text1 Like "*#*" Then
                                 gradeprodutos.RecordSource = "select * from itensgradeproduto where codbarraint='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                                 gradeprodutos.Refresh
                                 If gradeprodutos.Recordset.RecordCount = 0 Then
                                    gradeprodutos.RecordSource = "select * from itensgradeproduto where codbarraforn='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                                    gradeprodutos.Refresh
                                    If gradeprodutos.Recordset.RecordCount = 0 Then
                                         gradeprodutos.RecordSource = "select * from itensgradeproduto where REFERENCIA='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                                         gradeprodutos.Refresh
                                    End If
                                 End If
                             
                                 If gradeprodutos.Recordset.RecordCount > 0 Then
                                    produtos.RecordSource = "select * from cadproduto where chaveunica=" & gradeprodutos.Recordset!codigo
                                    produtos.Refresh
                                    codproduto = gradeprodutos.Recordset!chaveunica
                                    Text1 = codproduto & " - " & produtos.Recordset!nome & "  " & IIf(IsNull(gradeprodutos.Recordset!COR), "", gradeprodutos.Recordset!COR) & "  " & IIf(IsNull(gradeprodutos.Recordset!tamanho), "", gradeprodutos.Recordset!tamanho)
                                    
                                    
                                 Else
                                    produtos.RecordSource = "select * from cadproduto where codigo=" & Val(Text1) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                                    produtos.Refresh
                                    If produtos.Recordset.RecordCount = 0 Then
                                        MsgBox "Não achou o produto"
                                        Text1 = ""
                                        Exit Sub
                                    Else
                                       produtos.Recordset.MoveFirst
                                       codproduto = produtos.Recordset!codigo
                                       Text1 = codproduto & " - " & produtos.Recordset!nome & " << GERAL >> "
                                    End If
                                    
                                 End If
                                 
                                 
                                 
                             
                             Else
                             
                             If Len(Trim(Text1)) > 0 Then
                                    cRefaz = "N"
                                    ListProdPos.Show 1
                                    datai.SetFocus
                                    Exit Sub
                              Else
                                  datai.SetFocus
                              End If
                                    
                                    
                             End If
command1.SetFocus
End If
Exit Sub
rrrtkj:
MsgBox Err.Description



End Sub



Private Sub Text1_LostFocus()
            If Len(Trim(Text1)) = 0 Then
                MsgBox "Campo não pode ser vazio"
                Text1.SetFocus
           Else
                 
                   
                 
                
                
                
           End If
End Sub

Function InicializarUIFormasDePagamento(nCodigoLoja As Integer) As Boolean
On Error GoTo sdkjsak

Set dcFormaPagto.RowSource = dDao.GerarResultSet("select codigo,descricao from tiposdepagamentos ")
dcFormaPagto.ListField = "descricao"
dcFormaPagto.BoundColumn = "codigo"

InicializarUIFormasDePagamento = True

Exit Function
sdkjsak:
MsgBox Err.Description
End Function

Private Sub txtCodFormaPagto_LostFocus()
dcFormaPagto.BoundText = txtCodFormaPagto
End Sub
