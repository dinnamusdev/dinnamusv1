VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form cadtabpreco 
   BackColor       =   &H00DEEBEF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Tabela de Preço"
   ClientHeight    =   5010
   ClientLeft      =   1095
   ClientTop       =   330
   ClientWidth     =   8730
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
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
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   360
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":0BBF
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   1520
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":1633
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   2680
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":22A9
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3840
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Procurar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   150
      TabIndex        =   9
      Top             =   0
      Width           =   6915
      Begin VB.TextBox descricao 
         Height          =   300
         Left            =   2415
         TabIndex        =   12
         Top             =   240
         Width           =   4395
      End
      Begin VB.TextBox codigo 
         Height          =   300
         Left            =   765
         TabIndex        =   10
         Top             =   255
         Width           =   825
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   1635
         TabIndex        =   13
         Top             =   285
         Width           =   780
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   150
         TabIndex        =   11
         Top             =   285
         Width           =   675
      End
   End
   Begin MSComctlLib.ProgressBar barra 
      Height          =   270
      Left            =   225
      TabIndex        =   8
      Top             =   4665
      Width           =   6945
      _ExtentX        =   12250
      _ExtentY        =   476
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "CadTabelaPreco.frx":2EAB
      Height          =   1845
      Left            =   150
      TabIndex        =   7
      Top             =   675
      Width           =   6930
      _ExtentX        =   12224
      _ExtentY        =   3254
      _Version        =   393216
      BackColor       =   15400445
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
         DataField       =   "Descricao"
         Caption         =   "Descricao"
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
            ColumnWidth     =   1244,976
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatPrimaryRs 
      Height          =   405
      Left            =   405
      Top             =   675
      Width           =   3120
      _ExtentX        =   5503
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
      RecordSource    =   "SELECT * from TABELADEPRECO WHERE CODIGO=NULL"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Opções"
      Height          =   1380
      Left            =   150
      TabIndex        =   4
      Top             =   3180
      Width           =   6975
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         DataField       =   "Margemdelucro"
         DataSource      =   "datPrimaryRS"
         Height          =   300
         Index           =   3
         Left            =   5010
         TabIndex        =   23
         Text            =   "0"
         Top             =   930
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         DataField       =   "Margemdelucro"
         DataSource      =   "datPrimaryRS"
         Height          =   300
         Index           =   2
         Left            =   2985
         TabIndex        =   21
         Text            =   "0"
         Top             =   555
         Width           =   975
      End
      Begin MSDataListLib.DataCombo dcTabelas 
         Bindings        =   "CadTabelaPreco.frx":2EC6
         DataField       =   "TabelaBase"
         DataSource      =   "DatPrimaryRs"
         Height          =   315
         Left            =   3000
         TabIndex        =   20
         Top             =   930
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "descricao"
         BoundColumn     =   "codigo"
         Text            =   ""
      End
      Begin VB.OptionButton Option3 
         BackColor       =   &H00DEEBEF&
         Caption         =   "Gerar Preços com Base na Tabela"
         Height          =   270
         Left            =   135
         TabIndex        =   19
         Top             =   960
         Width           =   3240
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DEEBEF&
         Caption         =   "Aplicar o % de margem de lucro"
         Height          =   270
         Left            =   135
         TabIndex        =   6
         Top             =   570
         Width           =   2730
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DEEBEF&
         Caption         =   "Somente com preço de aquisição"
         Height          =   270
         Left            =   135
         TabIndex        =   5
         Top             =   255
         Value           =   -1  'True
         Width           =   2730
      End
      Begin VB.Label Label6 
         BackColor       =   &H00DEEBEF&
         Caption         =   " ( + )"
         Height          =   285
         Left            =   4575
         TabIndex        =   25
         Top             =   960
         Width           =   825
      End
      Begin VB.Label Label5 
         BackColor       =   &H00DEEBEF&
         Caption         =   "% "
         Height          =   285
         Left            =   6030
         TabIndex        =   24
         Top             =   960
         Width           =   825
      End
      Begin VB.Label Label2 
         BackColor       =   &H00DEEBEF&
         Caption         =   "% "
         Height          =   285
         Left            =   4065
         TabIndex        =   22
         Top             =   555
         Width           =   1575
      End
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Descricao"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   1200
      TabIndex        =   3
      Top             =   2925
      Width           =   5010
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "datPrimaryrs"
      Height          =   285
      Index           =   0
      Left            =   1200
      TabIndex        =   1
      Top             =   2610
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   405
      Left            =   3780
      Top             =   1170
      Visible         =   0   'False
      Width           =   3120
      _ExtentX        =   5503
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
      RecordSource    =   "SELECT * from itensTABELAPRECO WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   405
      Left            =   3765
      Top             =   810
      Visible         =   0   'False
      Width           =   3120
      _ExtentX        =   5503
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
      RecordSource    =   "SELECT * from itensgradeproduto WHERE CODIGO=NULL"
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
      Height          =   405
      Left            =   3195
      Top             =   810
      Visible         =   0   'False
      Width           =   3120
      _ExtentX        =   5503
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
      RecordSource    =   "SELECT * from cadproduto WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc adoTabelas 
      Align           =   2  'Align Bottom
      Height          =   405
      Left            =   0
      Top             =   4605
      Visible         =   0   'False
      Width           =   8730
      _ExtentX        =   15399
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
      RecordSource    =   "SELECT codigo,descricao from tabeladepreco"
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
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   4815
      Left            =   7320
      TabIndex        =   14
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   1
      Left            =   210
      TabIndex        =   2
      Top             =   2962
      Width           =   780
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   225
      TabIndex        =   0
      Top             =   2647
      Width           =   540
   End
End
Attribute VB_Name = "cadtabpreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command1_Click()
            
            With data1.Recordset
                If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                      .Delete
                      .MoveNext
                Wend
                End If
            End With
            
End Sub

Private Sub Command2_Click()
            If data1.Recordset.AbsolutePosition + 1 > 0 Then
               data1.Recordset.Delete
               data1.Recordset.MoveNext
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

 
Private Sub datPrimaryRs_Reposition()
            DatPrimaryRs.Caption = "Registro " & DatPrimaryRs.Recordset.AbsolutePosition + 1
            data1.RecordSource = "Select * from Itenstabelapreco where codigo='" & txtFields(0) & "'"
            data1.Refresh
            If DatPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               If DatPrimaryRs.Recordset!opcoes = 0 Then
                  Option1 = True
                  Option2 = False
               Else
                  Option1 = False
                  Option2 = True
               End If
            End If
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_OnAddNew()
 data1.Recordset!codigo = txtFields(0)
End Sub

Private Sub codigo_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(codigo)) = 0 Then
      descricao.SetFocus
   Else
      DatPrimaryRs.RecordSource = "select * from tabeladepreco where codigo=" & Val(codigo) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      DatPrimaryRs.Refresh
   End If
End If


Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub






Private Sub dcTabelas_GotFocus()
On Error GoTo dksdkjs


adoTabelas.RecordSource = "select * from tabeladepreco where codigo <> " & txtFields(0) & " and loja=" & Form1.lojaAtual.Recordset!codigo
adoTabelas.Refresh

Exit Sub
dksdkjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub descricao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdjfk

If KeyCode >= 32 Then
   DatPrimaryRs.RecordSource = "Select * from tabeladepreco where descricao like '" & Trim(descricao) & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
   DatPrimaryRs.Refresh
  
End If



Exit Sub
dkjfdjfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
     nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

            data1.RecordSource = "Select * from Itenstabelapreco where codigo='" & txtFields(0) & "'"
            data1.Refresh
            cmdAdd.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

 

Private Sub cmdAdd_Click()
On Error GoTo AddErr
    cAtual = DatPrimaryRs.RecordSource
    DatPrimaryRs.RecordSource = "select max(codigo) as maiorcodigo from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
    DatPrimaryRs.Refresh
    
    nProximoCodigo = IIf(IsNull(DatPrimaryRs.Recordset!maiorCodigo), 0, DatPrimaryRs.Recordset!maiorCodigo) + 1
    DatPrimaryRs.RecordSource = "SELECT * FROM TABELADEPRECO WHERE CODIGO=" & nProximoCodigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
    DatPrimaryRs.Refresh
    With DatPrimaryRs.Recordset
        If .RecordCount = 0 Then
           cCodigo = 1
        Else
           .MoveLast
           cCodigo = !codigo + 1
        End If
        .AddNew
        !codigo = nProximoCodigo
        !Loja = Form1.lojaAtual.Recordset!codigo
        !margemdelucro = 0
        .Update
        txtFields(0).SetFocus
    End With
    
    Frame2.Enabled = False
    dbgrid2.Enabled = False
    
Exit Sub
AddErr:
MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr

If Frame2.Enabled = False And dbgrid2.Enabled = False Then
    Frame2.Enabled = True
    dbgrid2.Enabled = True
End If

With DatPrimaryRs.Recordset
     nRet = MsgBox("Confirma exclusão da TABELA DE PREÇO ?", vbYesNo, "EXCLUSÃO da Tabela de Preço")
     If nRet = 6 Then
       .Delete
     End If
End With
DatPrimaryRs.Refresh
 
Exit Sub
DeleteErr:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
    If Option3.Value Then
       If Not IsNumeric(txtFields(3)) Then
          MsgBox "Informe o percentual !!!", vbInformation
          Exit Sub
       End If
       If Not IsNumeric(dcTabelas.BoundText) Then
          MsgBox "Informe uma tabela de preço", vbInformation
          Exit Sub
       End If
    End If
    
    With DatPrimaryRs.Recordset
        If .AbsolutePosition > 0 Then
            
            DatPrimaryRs.Recordset.Update
            DatPrimaryRs.Recordset.MoveNext
        End If
        If Frame2.Enabled = False And dbgrid2.Enabled = False Then
            GerarTabela
            Frame2.Enabled = True
            dbgrid2.Enabled = True
        End If
    End With

Exit Sub
UpdateErr:
MsgBox Err.Description
End Sub
Private Sub GerarTabela()
On Error GoTo DKFJKSDJ

        If MsgBox("Deseja cria a tabela de Preço ?", vbYesNo, "Criar tabela de Preço") = vbNo Then
            DatPrimaryRs.Recordset.MoveLast
            DatPrimaryRs.Recordset.Delete
            Exit Sub
        End If
            
        DatPrimaryRs.Recordset.MoveLast
        DatPrimaryRs.Recordset.Update
        produtos.RecordSource = "select count(*)  as TotalRegistros from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo
        produtos.Refresh
        ntotalregistro = IIf(IsNull(produtos.Recordset!TotalRegistros), 0, produtos.Recordset!TotalRegistros)
        nAtual = 1
        If ntotalregistro > 1 Then
           barra.Max = ntotalregistro
           barra.Min = nAtual
        End If
            
            data1.Refresh
            produtos.RecordSource = "select chaveunica,margemdelucro,ULTIMOPRECO from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo
            produtos.Refresh
            If produtos.Recordset.RecordCount = 0 Then
                Exit Sub
            End If
            Dim nTotalDeGrades As Integer
            
            With data1.Recordset
                 If .RecordCount = 0 Then
                 While Not produtos.Recordset.EOF
                       cadtabpreco.Caption = "Tabela de Preço - Processando " & produtos.Recordset.AbsolutePosition & "/" & ntotalregistro
                    With produtos.Recordset
                          If Not Option3.Value Then
                                 nMargemLucro = IIf(IsNull(produtos.Recordset!margemdelucro), 0, produtos.Recordset!margemdelucro)
                                     If Option1 = True Then
                                        nPrecoCompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                     ElseIf Option2 = True Then
                                           If Val(txtFields(2)) = 0 Then
                                              If nMargemLucro = 0 Then
                                                 nPrecoVenda = 0
                                              Else
                                                 nPrecoCompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                                 nPrecoVenda = nPrecoCompra + (nPrecoCompra * Round((CCur(nMargemLucro) / 100), 2))
                                               End If
                                           Else
                                                 
                                               nMargemLucro = Val(txtFields(2))
                                               nPrecoCompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                               nPrecoVenda = nPrecoCompra + (nPrecoCompra * Round((CCur(nMargemLucro) / 100), 2))
                                           End If
                                            
                                     End If
                                     
                                     tabeladegrades.RecordSource = "select codigo,chaveunica from itensgradeproduto where codigo=" & produtos.Recordset!CHAVEUNICA
                                     tabeladegrades.Refresh
                               Else
                                     tabeladegrades.RecordSource = "select codigoproduto, precovenda from itenstabelapreco INNER JOIN TABELADEPRECO ON TABELADEPRECO.CHAVEUNICA=itenstabelapreco.CODIGO where TABELADEPRECO.CODIGO = " & dcTabelas.BoundText & "AND CODIGOPRODUTO in (select chaveunica from itensgradeproduto where codigo=" & produtos.Recordset!CHAVEUNICA & ")"
                                     tabeladegrades.Refresh
                               End If
                                   
                                     With tabeladegrades.Recordset
                                          If .RecordCount > 0 Then
                                             .MoveFirst
                                             While Not .EOF
                                                    DoEvents
                                                   data1.Recordset.AddNew
                                                   If Not Option3.Value Then
                                                      data1.Recordset!CodigoProduto = tabeladegrades.Recordset!CHAVEUNICA
                                                      data1.Recordset!precovenda = nPrecoVenda
                                                      
                                                   Else
                                                      data1.Recordset!CodigoProduto = tabeladegrades.Recordset!CodigoProduto
                                                      data1.Recordset!precovenda = !precovenda + Round(!precovenda * CCur(txtFields(3)) / 100, 2)
                                                   End If
                                                   data1.Recordset!codigo = DatPrimaryRs.Recordset!CHAVEUNICA
                                                   data1.Recordset!codigoitem = produtos.Recordset!CHAVEUNICA
                                                   data1.Recordset.Update
                                                   .MoveNext
                                             Wend
                                          End If
                                     
                                     End With
                                  
                            
                         
                         
                    End With
                        nInicioCodigo = nInicioCodigo + 1
                        nAtual = nAtual + 1
                        If ntotalregistro > 1 Then
                           
                        'If barra.Value <=  Then
                        
                        If produtos.Recordset.AbsolutePosition <= ntotalregistro Then
                           barra.Value = produtos.Recordset.AbsolutePosition
                        End If
                        End If
                        produtos.Recordset.MoveNext
                    Wend
                 End If
            End With
            Exit Sub
DKFJKSDJ:
            MsgBox Err.Description
            Resume Next
            
End Sub
Function VerSeTemGrade(nCodigoProduto As String) As Integer
            With tabeladegrades.Recordset
                 tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & nCodigoProduto & "'"
                 tabeladegrades.Refresh
      
         
                 If tabeladegrades.Recordset.RecordCount > 0 Then
                  
                    VerSeTemGrade = tabeladegrades.Recordset.RecordCount
                 Else
                    VerSeTemGrade = 0
                 End If
                 
            End With
             

End Function


Private Sub cmdClose_Click()
    If Frame2.Enabled = False And dbgrid2.Enabled = False Then
        If MsgBox("Foi iniciado o cadastro de uma nova Tabela de Preço." & vbCrLf & "Você deseja cancelar este processo?", vbYesNo + vbQuestion, "DinnamuS") = vbYes Then
            cmdDelete_Click
        Else
            Exit Sub
        End If
        Frame2.Enabled = True
        dbgrid2.Enabled = True
    End If
    Unload Me
End Sub

Private Sub Label3_Click()
 If dbgrid3.Top = 4020 Then
               dbgrid3.Top = 90
               dbgrid3.Height = 6120
            Else
               dbgrid3.Top = 4020
               dbgrid3.Height = 2175
            End If
            dbgrid3.ReBind
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(2).SetFocus
            End If
End Sub

Private Sub Option2_GotFocus()
            txtFields(2).Enabled = True
            
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               txtFields(2).SetFocus
            End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
                If Index = 0 Then
                   txtFields(1).SetFocus
                ElseIf Index = 1 Then
                        Option1.SetFocus
                ElseIf Index = 2 Then
                        cmdUpdate.SetFocus
                End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub
