VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form cadtabpreco 
   BackColor       =   &H00DEEBEF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Tabela de Preço"
   ClientHeight    =   5085
   ClientLeft      =   1095
   ClientTop       =   330
   ClientWidth     =   8730
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5085
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkVisivel 
      Caption         =   "Ocultar"
      DataField       =   "ocultar"
      DataSource      =   "DatPrimaryRs"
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
      Left            =   5850
      TabIndex        =   28
      Top             =   3150
      Width           =   1230
   End
   Begin VB.Frame frameProgresso 
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   720
      Left            =   4605
      TabIndex        =   25
      Top             =   4215
      Visible         =   0   'False
      Width           =   2700
      Begin MSComctlLib.ProgressBar barra 
         Height          =   375
         Left            =   60
         TabIndex        =   26
         Top             =   285
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         Scrolling       =   1
      End
      Begin VB.Label lblMensagemProgresso 
         Caption         =   "Em progresso....Aguarde"
         Height          =   255
         Left            =   75
         TabIndex        =   27
         Top             =   60
         Width           =   2475
      End
   End
   Begin MSDataListLib.DataCombo cbOpcoes 
      Height          =   315
      Left            =   1485
      TabIndex        =   2
      Top             =   3855
      Width           =   5670
      _ExtentX        =   10001
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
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
      TabIndex        =   5
      Top             =   360
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":0BBF
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1520
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":1633
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2680
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   7440
      Picture         =   "CadTabelaPreco.frx":22A9
      Style           =   1  'Graphical
      TabIndex        =   8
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
      TabIndex        =   13
      Top             =   0
      Width           =   6915
      Begin VB.TextBox descricao 
         Height          =   300
         Left            =   2415
         TabIndex        =   16
         Top             =   240
         Width           =   4395
      End
      Begin VB.TextBox codigo 
         Height          =   300
         Left            =   765
         TabIndex        =   14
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
         TabIndex        =   17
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
         TabIndex        =   15
         Top             =   285
         Width           =   675
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "CadTabelaPreco.frx":2EAB
      Height          =   2370
      Left            =   150
      TabIndex        =   12
      Top             =   675
      Width           =   6930
      _ExtentX        =   12224
      _ExtentY        =   4180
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   660
      Left            =   195
      TabIndex        =   11
      Top             =   4260
      Visible         =   0   'False
      Width           =   4410
      Begin VB.Frame frmOpcoes 
         BackColor       =   &H00DEEBEF&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   315
         Left            =   105
         TabIndex        =   21
         Top             =   270
         Width           =   3030
         Begin MSDataListLib.DataCombo dcTabelas 
            Bindings        =   "CadTabelaPreco.frx":2EC6
            DataField       =   "TabelaBase"
            DataSource      =   "DatPrimaryRs"
            Height          =   315
            Left            =   510
            TabIndex        =   3
            Top             =   0
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "descricao"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin VB.Label Label6 
            BackColor       =   &H00DEEBEF&
            Caption         =   " ( + )"
            Height          =   285
            Left            =   2610
            TabIndex        =   24
            Top             =   45
            Width           =   825
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Tabela"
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
            Index           =   3
            Left            =   0
            TabIndex        =   22
            Top             =   30
            Width           =   480
         End
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         DataField       =   "Margemdelucro"
         DataSource      =   "datPrimaryRS"
         Height          =   300
         Index           =   3
         Left            =   3285
         TabIndex        =   4
         Text            =   "0"
         Top             =   255
         Width           =   630
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Percentual de Margem de Lucro ....:"
         Height          =   315
         Left            =   105
         TabIndex        =   23
         Top             =   270
         Width           =   2775
      End
      Begin VB.Label Label2 
         BackColor       =   &H00DEEBEF&
         Caption         =   "% "
         Height          =   285
         Left            =   3990
         TabIndex        =   20
         Top             =   285
         Width           =   255
      End
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Descricao"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   1485
      TabIndex        =   1
      Top             =   3510
      Width           =   5625
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "datPrimaryrs"
      Height          =   285
      Index           =   0
      Left            =   1485
      TabIndex        =   0
      Top             =   3150
      Width           =   1245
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
      Connect         =   "FILE NAME=CNXDINNAMUS.CNX"
      OLEDBString     =   "FILE NAME=CNXDINNAMUS.CNX"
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
      Height          =   360
      Left            =   2670
      Top             =   2205
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   635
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
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Tabela"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   2
      Left            =   210
      TabIndex        =   19
      Top             =   3900
      Width           =   1200
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   4815
      Left            =   7320
      TabIndex        =   18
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   1
      Left            =   210
      TabIndex        =   10
      Top             =   3525
      Width           =   855
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   225
      TabIndex        =   9
      Top             =   3165
      Width           =   630
   End
End
Attribute VB_Name = "cadtabpreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cbOpcoes_Change()
On Error GoTo skdjskj
If IsNumeric(cbOpcoes.BoundText) Then
    If cbOpcoes.BoundText = 2 Then
       frmOpcoes.Visible = False
       Frame1.Visible = True
    ElseIf cbOpcoes.BoundText = 3 Then
           frmOpcoes.Visible = True
           Frame1.Visible = True
    Else
            Frame1.Visible = False
    End If
Else
    frmOpcoes.Visible = False
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cbOpcoes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cbOpcoes_LostFocus()
If cbOpcoes.BoundText = "1" Then cmdUpdate.SetFocus
End Sub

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
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            data1.RecordSource = "Select * from Itenstabelapreco where codigo='" & txtFields(0) & "'"
            data1.Refresh
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               If datPrimaryRs.Recordset!opcoes = 0 Then
                  Option1 = True
                  Option2 = False
               Else
                  Option1 = False
                  Option2 = True
               End If
            End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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
      datPrimaryRs.RecordSource = "select * from tabeladepreco where codigo=" & Val(codigo) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      datPrimaryRs.Refresh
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

If Len(Trim(txtFields(0))) > 0 Then
   adoTabelas.RecordSource = "select * from tabeladepreco where codigo <> " & txtFields(0) & " and loja=" & Form1.lojaAtual.Recordset!codigo
   adoTabelas.Refresh
End If

Exit Sub
dksdkjs:
MsgBox Err.Description
Resume Next
End Sub

 

Private Sub dcTabelas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub descricao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdjfk

If KeyCode >= 32 Then
   datPrimaryRs.RecordSource = "Select * from tabeladepreco where descricao like '" & Trim(descricao) & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
   datPrimaryRs.Refresh
  
End If



Exit Sub
dkjfdjfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskjk

nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If


cmdAdd.SetFocus

Exit Sub
skdjskjk:
MsgBox Err.Description

End Sub

Private Sub Form_Load()

Opcoes_Combo
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

 

Private Sub cmdAdd_Click()
On Error GoTo AddErr
    cAtual = datPrimaryRs.RecordSource
    datPrimaryRs.RecordSource = "select max(codigo) as maiorcodigo from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
    datPrimaryRs.Refresh
    
    nProximoCodigo = IIf(IsNull(datPrimaryRs.Recordset!maiorCodigo), 0, datPrimaryRs.Recordset!maiorCodigo) + 1
    datPrimaryRs.RecordSource = "SELECT * FROM TABELADEPRECO WHERE CODIGO=" & nProximoCodigo & " and loja=" & Form1.lojaAtual.Recordset!codigo
    datPrimaryRs.Refresh
    With datPrimaryRs.Recordset
        If .RecordCount = 0 Then
           cCodigo = 1
        Else
           .MoveLast
           cCodigo = !codigo + 1
        End If
        .AddNew
        !codigo = nProximoCodigo
        !loja = Form1.lojaAtual.Recordset!codigo
        !margemdelucro = 0
        .Update
        txtFields(0).SetFocus
    End With
    
    
    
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

With datPrimaryRs.Recordset
     nRet = MsgBox("Confirma exclusão da TABELA DE PREÇO ?", vbYesNo, "EXCLUSÃO da Tabela de Preço")
     If nRet = 6 Then
       .Delete
     End If
End With
datPrimaryRs.Refresh
 
Exit Sub
DeleteErr:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
If cbOpcoes.BoundText = "3" Then
   If Not IsNumeric(txtFields(3)) Then
      MsgBox "Informe o percentual !!!", vbInformation
      Exit Sub
   End If
   If Not IsNumeric(dcTabelas.BoundText) Then
      MsgBox "Informe uma tabela de preço", vbInformation
      Exit Sub
   End If
End If

datPrimaryRs.Recordset.Update
datPrimaryRs.Recordset.MoveLast
    
With datPrimaryRs.Recordset
     If .AbsolutePosition > 0 Then
        datPrimaryRs.Recordset.Update
     End If
     If IsNull(datPrimaryRs.Recordset!opcoes) Then
        If MsgBox("Deseja cria a tabela de Preço ?", vbYesNo + vbInformation, "Criar tabela de Preço") = vbNo Then
           
           Exit Sub
        End If
    
    
        Dim bRetorno As Boolean
        frameProgresso.Visible = True
        AbrirConexaoUniversal
                     
        bRetorno = GerarTabela()
        
        FechaConexaoUniversal bRetorno
        frameProgresso.Visible = False
        If Not bRetorno Then
           MsgBox "Não foi possível gerar a tabela de preço." & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
        Else
           MsgBox "Tabela de preço gerado com sucesso !!!", vbInformation, Me.Caption
           cbOpcoes.Locked = True
           Frame1.Enabled = False
           datPrimaryRs.Refresh
        End If
        
        Frame2.Enabled = True
        
        dbgrid2.Enabled = True
        
    End If
End With
    
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub
Function GerarTabela() As Boolean
On Error GoTo DKFJKSDJ


PRODUTOS.RecordSource = "select count(*)  as TotalRegistros from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo
PRODUTOS.Refresh
ntotalregistro = IIf(IsNull(PRODUTOS.Recordset!TotalRegistros), 0, PRODUTOS.Recordset!TotalRegistros)
nAtual = 1

If ntotalregistro > 1 Then
   
   barra.Max = ntotalregistro
   barra.Min = nAtual
End If

Dim nCodigoProduto  As Long
                                               
PRODUTOS.RecordSource = "select chaveunica,margemdelucro,precodecompra from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo
PRODUTOS.Refresh
            
'If PRODUTOS.Recordset.RecordCount = 0 Then
'    GerarTabela = True
'    Exit Function
'End If

Dim nTotalDeGrades As Long

While Not PRODUTOS.Recordset.EOF
      cadtabpreco.Caption = "Tabela de Preço - Processando " & PRODUTOS.Recordset.AbsolutePosition & "/" & ntotalregistro
      With PRODUTOS.Recordset
           If cbOpcoes.BoundText <> "3" Then
                   MargemLucro = IIf(IsNull(PRODUTOS.Recordset!margemdelucro), 0, PRODUTOS.Recordset!margemdelucro)
                   If cbOpcoes.BoundText = "1" Then
                      nPrecoCompra = IIf(IsNull(PRODUTOS.Recordset!precodecompra), 0, PRODUTOS.Recordset!precodecompra)
                      nPrecoVenda = nPrecoCompra
                   ElseIf cbOpcoes.BoundText = "2" Then
                          If Val(txtFields(3)) = 0 Then
                             If nMargemLucro = 0 Then
                                nPrecoVenda = 0
                             Else
                                nPrecoCompra = IIf(IsNull(PRODUTOS.Recordset!precodecompra), 0, PRODUTOS.Recordset!precodecompra)
                                nPrecoVenda = nPrecoCompra + (nPrecoCompra * Round((CCur(nMargemLucro) / 100), 2))
                             End If
                         Else
                             nMargemLucro = Val(txtFields(3))
                             nPrecoCompra = IIf(IsNull(PRODUTOS.Recordset!precodecompra), 0, PRODUTOS.Recordset!precodecompra)
                             nPrecoVenda = nPrecoCompra + (nPrecoCompra * Round((CCur(nMargemLucro) / 100), 2))
                         End If
                         
                   End If
                   tabeladegrades.RecordSource = "select codigo,chaveunica from itensgradeproduto where codigo=" & PRODUTOS.Recordset!CHAVEUNICA
                   tabeladegrades.Refresh
           Else
                tabeladegrades.RecordSource = "select codigoproduto, precovenda from itenstabelapreco WITH (NOLOCK) INNER JOIN TABELADEPRECO ON TABELADEPRECO.CHAVEUNICA=itenstabelapreco.CODIGO where TABELADEPRECO.CODIGO = " & dcTabelas.BoundText & "AND CODIGOPRODUTO in (select chaveunica from itensgradeproduto where codigo=" & PRODUTOS.Recordset!CHAVEUNICA & ")"
                tabeladegrades.Refresh
           End If
              With tabeladegrades.Recordset
                   If .RecordCount > 0 Then
                         .MoveFirst
                         While Not .EOF
                               DoEvents
                               If cbOpcoes.BoundText <> "3" Then
                                  nCodigoProduto = tabeladegrades.Recordset!CHAVEUNICA
                               Else
                                  nCodigoProduto = tabeladegrades.Recordset!CodigoProduto
                                  If IsNull(!precovenda) Then
                                    nPrecoVenda = 0
                                  Else
                                    nPrecoVenda = !precovenda + Round(!precovenda * CCur(txtFields(3)) / 100, 2)
                                  End If
                               End If
                               cnConexaoUniversal.Execute "insert into itenstabelapreco (codigo,codigoitem,codigoproduto,precovenda) values (" & datPrimaryRs.Recordset!CHAVEUNICA & "," & PRODUTOS.Recordset!CHAVEUNICA & "," & nCodigoProduto & "," & Replace(CStr(nPrecoVenda), ",", ".") & ") "
                               .MoveNext
                         Wend
                      End If
                End With
      End With
      nInicioCodigo = nInicioCodigo + 1
      nAtual = nAtual + 1
      If ntotalregistro > 1 Then
         If PRODUTOS.Recordset.AbsolutePosition <= ntotalregistro Then
            barra.Value = PRODUTOS.Recordset.AbsolutePosition
         End If
      End If
      PRODUTOS.Recordset.MoveNext
Wend

 
cnConexaoUniversal.Execute "update tabeladepreco set opcoes =" & cbOpcoes.BoundText & " where codigo=" & txtFields(0)


GerarTabela = True

Exit Function
DKFJKSDJ:

MsgBox Err.Description
Resume Next
            
            
            
End Function
Function VerSeTemGrade(nCodigoProduto As String) As Long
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
               cmdUpdate.SetFocus
            End If
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
               txtFields(2).SetFocus
            End If
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo kdjskdj

If Index = 0 Then
   If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
      If Not IsNull(datPrimaryRs.Recordset!opcoes) Then
         frmOpcoes.Visible = True
         cbOpcoes.BoundText = datPrimaryRs.Recordset!opcoes
         cbOpcoes.Locked = True
         Frame1.Enabled = False
         
      Else
         Frame1.Enabled = True
         cbOpcoes.Locked = False
         cbOpcoes.BoundText = 0
         frmOpcoes.Visible = False
      End If
   Else
      cbOpcoes.BoundText = 0
   End If
End If

Exit Sub
kdjskdj:
MsgBox Err.Description
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               SendKeys "{TAB}"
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
Sub Opcoes_Combo()
On Error GoTo skdjskdjk
Dim rst_Opcoes As New ADODB.Recordset

With rst_Opcoes
     .Fields.Append "Descricao", adVarChar, 100
     .Fields.Append "Codigo", adInteger, 8
End With

rst_Opcoes.Open , , adOpenStatic, adLockOptimistic

With rst_Opcoes
     .AddNew
     !codigo = 1
     !descricao = UCase("Preço de Venda = [Preço de Compra]")
     .AddNew
     !codigo = 2
     !descricao = UCase("Preço de Venda = [Preço de Compra] + [Margem de Lucro%] ")
     .AddNew
     !codigo = 3
     !descricao = UCase("Preço de Venda = [Tabela Base] + [Percentual Livre%]")
End With

Set cbOpcoes.RowSource = rst_Opcoes
cbOpcoes.ListField = "descricao"
cbOpcoes.BoundColumn = "codigo"
Set rst_Opcoes = Nothing

Exit Sub
skdjskdjk:
MsgBox Err.Description

End Sub
