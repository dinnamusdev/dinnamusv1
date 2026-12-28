VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form cadgrupos 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Grupos e Sub-Grupos"
   ClientHeight    =   7425
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   6195
   Icon            =   "CadGrupos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7425
   ScaleWidth      =   6195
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
      Left            =   240
      Picture         =   "CadGrupos.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6465
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   1695
      Picture         =   "CadGrupos.frx":2A19
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6465
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   3150
      Picture         =   "CadGrupos.frx":348D
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   6465
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   4605
      Picture         =   "CadGrupos.frx":4103
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   6465
      Width           =   1095
   End
   Begin VB.TextBox procurar 
      Height          =   285
      Left            =   1440
      TabIndex        =   7
      Top             =   165
      Width           =   3015
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadGrupos.frx":4D05
      Height          =   2160
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   5910
      _ExtentX        =   10425
      _ExtentY        =   3810
      _Version        =   393216
      BackColor       =   14680062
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
      Caption         =   "GRUPOS CADASTRADOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Código"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4380,095
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtgrupo 
      Height          =   330
      Left            =   120
      Top             =   1200
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   1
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
      RecordSource    =   "select * from grupo  where codigo=null"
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
   Begin VB.TextBox txtFields 
      DataField       =   "Descricao"
      DataSource      =   "dtgrupo"
      Height          =   285
      Index           =   1
      Left            =   3120
      TabIndex        =   3
      Top             =   3000
      Width           =   2925
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "dtgrupo"
      Height          =   285
      Index           =   0
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   3000
      Width           =   660
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "CadGrupos.frx":4D1B
      Height          =   2700
      Left            =   120
      TabIndex        =   5
      Top             =   3360
      Width           =   5910
      _ExtentX        =   10425
      _ExtentY        =   4763
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   14680062
      ColumnHeaders   =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      RowDividerStyle =   5
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "SUBGRUPOS CADASTRADOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Cód.Sub Grupo"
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
         Caption         =   "Descrição do Sub-Grupo"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4080,189
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtsubgrupo 
      Height          =   360
      Left            =   1575
      Top             =   4785
      Width           =   3180
      _ExtentX        =   5609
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
      EOFAction       =   2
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
      RecordSource    =   "select * from subgrupo where codigo=null"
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
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   10
      Top             =   6360
      Width           =   5925
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Procurar Grade"
      Height          =   195
      Index           =   2
      Left            =   240
      TabIndex        =   6
      Top             =   210
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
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
      Height          =   210
      Index           =   1
      Left            =   2280
      TabIndex        =   2
      Top             =   3045
      Width           =   735
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código do Grupo:"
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
      Left            =   120
      TabIndex        =   0
      Top             =   3045
      Width           =   1260
   End
   Begin VB.Label Label2 
      BackColor       =   &H00D8E1E7&
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   5925
   End
   Begin VB.Label Label3 
      BackColor       =   &H00D8E1E7&
      BorderStyle     =   1  'Fixed Single
      Height          =   3375
      Left            =   45
      TabIndex        =   9
      Top             =   2880
      Width           =   6090
   End
End
Attribute VB_Name = "cadgrupos"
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

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DFLDFKL

If KeyCode = 13 Then
    If DataGrid2.Col = 1 Then
        SendKeys "{DOWN}" + "{LEFT}"
    End If
    dtsubgrupo.Recordset!Loja = Form1.lojaAtual.Recordset!codigo

End If
Exit Sub
DFLDFKL:
MsgBox Err.Description
Resume Next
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

Private Sub DataGrid2_OnAddNew()
On Error GoTo asdjsakd

If dtgrupo.Recordset.EOF = False Then
    dtsubgrupo.Recordset!CODGRUPO = dtgrupo.Recordset!CHAVEUNICA
    dtsubgrupo.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
End If

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo asdjsakd
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    cmdAdd.SetFocus

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr

   dtgrupo.RecordSource = "select max(codigo) as nMax from grupo where loja=" & Form1.lojaAtual.Recordset!codigo
   dtgrupo.Refresh
   If IsNull(dtgrupo.Recordset!nMAx) Then
      nCodGRupo = 1
   Else
      nCodGRupo = dtgrupo.Recordset!nMAx + 1
   End If
   dtgrupo.RecordSource = "select * from grupo where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & nCodGRupo
   dtgrupo.Refresh
   With dtgrupo.Recordset
                 
                 .AddNew
                 !codigo = nCodGRupo
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 .Update
                 txtFields(1).SetFocus
                 
            End With
            dtsubgrupo.RecordSource = "Select * from subgrupo where codgrupo='" & dtgrupo.Recordset!CHAVEUNICA & "'"
            dtsubgrupo.Refresh
            dtsubgrupo.Recordset!CODGRUPO = dtgrupo.Recordset!CHAVEUNICA
            dtsubgrupo.Recordset.Update
            
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
    With dtgrupo.Recordset
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
    nRet = MsgBox("Confirma exclusão do grupo ?", vbYesNo, "Cadastro de Grupos e Sub-grupos")
       .Delete
       .MoveNext
       dtsubgrupo.Refresh
    End If
     
    End With
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
With dtgrupo.Recordset
          .Update
          .MoveLast
End With
dtsubgrupo.Recordset.Update
Exit Sub
UpdateErr:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
  DataGrid2.SetFocus
  SendKeys "{HOME}" + "{ESC}"
  SendKeys "{ESC}"
  SendKeys "{ESC}"
    If MsgBox("Você deseja sair da tela de Cadastro de Grupos e Subgrupos?", vbInformation + vbYesNo, "Automação - DinnamuS") = vbYes Then
        Unload Me
    End If
End Sub

Private Sub procurar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

    dtgrupo.RecordSource = "select * from grupo where descricao like '" & PROCURAR & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & "  order by descricao"
    dtgrupo.Refresh
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub txtFields_Change(Index As Integer)
On Error GoTo sksksdk
        
    If Index = 0 Then
            If dtgrupo.Recordset.AbsolutePosition > 0 Then
                dtsubgrupo.RecordSource = "Select * from subgrupo where codgrupo='" & dtgrupo.Recordset!CHAVEUNICA & "'"
                dtsubgrupo.Refresh
              End If
    End If

Exit Sub
sksksdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo DFJKDJKDF

            If KeyAscii = 13 Then
              If Index = 0 Then
                 txtFields(1).SetFocus
               ElseIf Index = 1 Then
                     dtsubgrupo.Refresh
                     If dtsubgrupo.Recordset.RecordCount > 0 Then
                        dtsubgrupo.Recordset.MoveFirst
                     End If
                     DataGrid2.SetFocus
               End If
            End If
Exit Sub
DFJKDJKDF:
MsgBox Err.Description
Resume Next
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
