VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form cadgrupos 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Grupos e Sub-Grupos"
   ClientHeight    =   8190
   ClientLeft      =   4680
   ClientTop       =   2100
   ClientWidth     =   6105
   Icon            =   "CadGrupos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8190
   ScaleWidth      =   6105
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frameSubGrupo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2925
      Left            =   15
      TabIndex        =   14
      Top             =   5220
      Width           =   6015
      Begin VB.CommandButton cmdEditarSubGrupo 
         Caption         =   "Editar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2535
         TabIndex        =   23
         Top             =   2535
         Width           =   1050
      End
      Begin VB.CommandButton cmdExcluirSubGrupo 
         Caption         =   "Apagar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4215
         TabIndex        =   22
         Top             =   2535
         Width           =   990
      End
      Begin VB.CommandButton cmdNovoSubGrupo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Novo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   750
         TabIndex        =   19
         Top             =   2535
         Width           =   1050
      End
      Begin VB.TextBox txtDescricaoSubGrupo 
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1425
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   2055
         Width           =   4470
      End
      Begin VB.TextBox txtCodigoSubgrupo 
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   1425
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   1755
         Width           =   810
      End
      Begin MSDataGridLib.DataGrid DataGrid2 
         Height          =   1425
         Left            =   60
         TabIndex        =   20
         Top             =   255
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   2514
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         BackColor       =   14680062
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   5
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
               Locked          =   -1  'True
               ColumnWidth     =   1214,929
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   4080,189
            EndProperty
         EndProperty
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   75
         TabIndex        =   24
         Top             =   2460
         Width           =   6015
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
         Index           =   4
         Left            =   105
         TabIndex        =   16
         Top             =   1785
         Width           =   1260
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
         Index           =   3
         Left            =   120
         TabIndex        =   15
         Top             =   2085
         Width           =   735
      End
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
      Left            =   390
      Picture         =   "CadGrupos.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3705
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   1845
      Picture         =   "CadGrupos.frx":2A19
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3705
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   3300
      Picture         =   "CadGrupos.frx":348D
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3705
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   4755
      Picture         =   "CadGrupos.frx":4103
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3705
      Width           =   1095
   End
   Begin VB.TextBox procurar 
      Height          =   285
      Left            =   1440
      TabIndex        =   7
      Top             =   165
      Width           =   4500
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadGrupos.frx":4D05
      Height          =   2160
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   5910
      _ExtentX        =   10425
      _ExtentY        =   3810
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      RecordSource    =   "select * from grupo  where chaveunica=null"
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
      TabIndex        =   4
      Top             =   3000
      Width           =   2925
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "dtgrupo"
      Height          =   285
      Index           =   0
      Left            =   1455
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   3000
      Width           =   660
   End
   Begin MSAdodcLib.Adodc dtsubgrupo 
      Height          =   360
      Left            =   1680
      Top             =   1905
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
      RecordSource    =   "select * from subgrupo where 1>2"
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
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Inclusão de Subgrupos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   15
      TabIndex        =   21
      Top             =   4890
      Width           =   6015
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   90
      TabIndex        =   10
      Top             =   3630
      Width           =   5925
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Procurar Grupo"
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
      TabIndex        =   3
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
      TabIndex        =   1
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
      Height          =   1845
      Left            =   15
      TabIndex        =   9
      Top             =   2895
      Width           =   6090
   End
End
Attribute VB_Name = "cadgrupos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ddaogrupo As New DAO_DinnamuS.conexao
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

Private Sub cmdEditarGrupo_Click()

End Sub

Private Sub cmdEditarSubGrupo_Click()
On Error GoTo skdjskj
If cmdEditarSubGrupo.Caption = "Gravar" Then
    Dim NomeNovoGrupo As String
    
    NomeNovoGrupo = txtDescricaoSubGrupo
    
    If Len(Trim(NomeNovoGrupo)) = 0 Then
       MsgBox "Informe um nome para o subgrupo", vbInformation, Me.Caption
       Exit Sub
    End If
    
    Dim rstTmpSubgrupo As New ADODB.Recordset
    
    Set rstTmpSubgrupo = DataGrid2.DataSource
    
    If Len(Trim(txtCodigoSubgrupo)) = 0 Then
        Dim NovoGrupo As Integer
        NovoGrupo = NovoCodigoSubGrupo(dtgrupo.Recordset.Fields("CHAVEUNICA").Value)
        With rstTmpSubgrupo
             .AddNew
             !CODGRUPO = dtgrupo.Recordset.Fields("CHAVEUNICA").Value
             !descricao = NomeNovoGrupo
             !codigo = NovoGrupo
             .Update
        End With
    Else
        With rstTmpSubgrupo
             !descricao = NomeNovoGrupo
             .Update
        End With
    End If
    

    ModoVisualizacao
    
    cmdNovoSubGrupo.SetFocus
Else
    If Len(Trim(txtCodigoSubgrupo)) > 0 Then
        ModoEdicao
    End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdExcluirSubGrupo_Click()
On Error GoTo SKJSKJD

If Len(Trim(txtCodigoSubgrupo)) > 0 Then
    If MsgBox("Confirma o exclusão do Subgrupo ?", vbQuestion + vbYesNo, "Excluir SubGrupo") = vbYes Then
        If VerificaSubGrupo(txtFields(0), txtCodigoSubgrupo) Then
            MsgBox "O subgrupo está sendo utilizado. Operação não autorizada", vbExclamation, "Excluir Subgrupo"
        Else
            Dim rstTmp As New ADODB.Recordset
            
            Set rstTmp = DataGrid2.DataSource
            If rstTmp.AbsolutePosition > 0 Then
               rstTmp.Delete
               rstTmp.MoveNext
            End If
        End If
    End If
End If



Exit Sub
SKJSKJD:
MsgBox Err.Description
End Sub

Private Sub cmdNovoSubGrupo_Click()
On Error GoTo skdjskj
If cmdNovoSubGrupo.Caption = "Novo" Then
    txtCodigoSubgrupo = ""
    txtDescricaoSubGrupo = ""
    ModoEdicao
Else
    
    ModoVisualizacao
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Private Sub ModoEdicao()
    txtDescricaoSubGrupo.BackColor = &HFFFFFF
    cmdExcluirSubGrupo.Enabled = False
    cmdNovoSubGrupo.Caption = "Cancelar"
    cmdEditarSubGrupo.Caption = "Gravar"
    txtDescricaoSubGrupo.Locked = False
    txtDescricaoSubGrupo.SetFocus
End Sub
Private Sub ModoVisualizacao()
    cmdEditarSubGrupo.Caption = "Editar"
    cmdNovoSubGrupo.Caption = "Novo"
    cmdExcluirSubGrupo.Enabled = True
    cmdEditarSubGrupo.Enabled = True
    
    If Len(Trim(txtCodigoSubgrupo)) = 0 Then
        txtDescricaoSubGrupo = ""
    End If
    txtDescricaoSubGrupo.BackColor = &HE0E0E0
    txtDescricaoSubGrupo.Locked = True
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

End Sub
Private Function NovoCodigoSubGrupo(CodigoGrupo As Integer) As Integer
On Error GoTo skdjskj
Dim ret As Integer
Dim rstTmp As New ADODB.Recordset

Set rstTmp = ddaogrupo.GerarResultSet("SELECT max(CODIGO)+1 CODIGO FROM SUBGRUPO WHERE CODGRUPO=" & CodigoGrupo)

If rstTmp.RecordCount > 0 Then
   ret = IIf(IsNull(rstTmp.Fields("codigo").Value), 1, rstTmp.Fields("codigo").Value)
End If


NovoCodigoSubGrupo = ret

Exit Function

skdjskj:
MsgBox Err.Description

End Function
Private Sub Command2_Click()

End Sub

Private Sub DataGrid2_GotFocus()
On Error GoTo kdjskdj


Exit Sub
kdjskdj:
MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DFLDFKL

If KeyCode = 13 Then
    If DataGrid2.Col = 1 Then
        SendKeys "{DOWN}" + "{LEFT}"
    End If
    If dtsubgrupo.Recordset.RecordCount = 0 Then
       
    End If

End If
Exit Sub
DFLDFKL:
MsgBox Err.Description
Resume Next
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

If dtgrupo.Recordset.AbsolutePosition > 0 Then
    dtsubgrupo.Recordset!CODGRUPO = dtgrupo.Recordset!CHAVEUNICA
    dtsubgrupo.Recordset!loja = Form1.lojaAtual.Recordset!codigo
End If

Exit Sub
asdjsakd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo kdskdjsk

If Not IsNull(LastRow) Then

    Dim tmp As New ADODB.Recordset
    
    Set tmp = DataGrid2.DataSource
    
    If tmp.AbsolutePosition > 0 Then
        txtCodigoSubgrupo = IIf(IsNull(tmp.Fields("codigo").Value), "", tmp.Fields("codigo").Value)
        txtDescricaoSubGrupo = IIf(IsNull(tmp.Fields("descricao").Value), "", tmp.Fields("descricao").Value)
    Else
        txtCodigoSubgrupo = ""
        txtDescricaoSubGrupo = ""
    End If
    
    ModoVisualizacao

End If
Exit Sub
kdskdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo asdjsakd
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    frameSubGrupo.Enabled = False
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
     !loja = Form1.lojaAtual.Recordset!codigo
     .Update
     txtFields(1).SetFocus
End With
dtsubgrupo.RecordSource = "Select * from subgrupo where codgrupo='" & dtgrupo.Recordset!CHAVEUNICA & "' ORDER BY CHAVEUNICA"
dtsubgrupo.Refresh
 
            
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
    With dtgrupo.Recordset
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
       If MsgBox("Confirma exclusão do grupo ?", vbYesNo + vbInformation, "Cadastro de Grupos e Sub-grupos") = vbYes Then
         If VerificaGrupo(dtgrupo.Recordset.Fields("codigo").Value) Then
            MsgBox "O GRUPO ESTÁ SENDO USADO POR PELO MENOS UM PRODUTO", vbExclamation, "EXCLUSÃO NÃO AUTORIZADA"
         Else
            .Update
            .MoveNext
            .MovePrevious
            .Delete
            dtgrupo.Refresh
            If dtsubgrupo.Recordset.AbsolutePosition > 0 Then
               .MoveLast
            End If
            txtFields_Change 0
          End If
       End If
    End If
     
    End With
Exit Sub
DeleteErr:
MsgBox Err.Description, vbExclamation
dtgrupo.Refresh
Resume Next
End Sub
Function VerificaGrupo(codigo As Long) As Boolean
On Error GoTo DeleteErr
Dim ret As Boolean

If ddaogrupo.GerarResultSet("select 1 from cadproduto where grupo =" & codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo).RecordCount > 0 Then
    VerificaGrupo = True
End If




Exit Function
DeleteErr:
MsgBox Err.Description, vbExclamation
dtgrupo.Refresh

End Function
Function VerificaSubGrupo(Grupo As Long, subgrupo As Long) As Boolean
On Error GoTo DeleteErr
Dim ret As Boolean

If ddaogrupo.GerarResultSet("select 1 from cadproduto where grupo =" & Grupo & " and subgrupo=" & subgrupo & " and loja=" & Form1.lojaAtual.Recordset!codigo).RecordCount > 0 Then
    VerificaSubGrupo = True
End If




Exit Function
DeleteErr:
MsgBox Err.Description, vbExclamation
dtgrupo.Refresh

End Function


Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
 
With dtgrupo.Recordset
    If .AbsolutePosition > 0 Then
        .Update
        .MoveLast
    End If
End With

Exit Sub
UpdateErr:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
  
  
    If MsgBox("Você deseja sair da tela de Cadastro de Grupos e Subgrupos?", vbInformation + vbYesNo, "Automação - DinnamuS") = vbYes Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
ddaogrupo.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
ddaogrupo.FechaConexaoUniversal False, True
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


Private Sub txtCodigoSubgrupo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub txtDescricaoSubGrupo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdEditarSubGrupo.SetFocus
End If
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sksksdk

If Index = 0 Then
    If Len(Trim(txtFields(0))) > 0 Then
        frameSubGrupo.Enabled = True
        If dtgrupo.Recordset.AbsolutePosition > 0 Then
            Set DataGrid2.DataSource = ddaogrupo.Gerar_ResultSet_Editaval("Select * from subgrupo where codgrupo='" & dtgrupo.Recordset!CHAVEUNICA & "' ORDER BY codigo", adOpenStatic, adLockOptimistic)
            txtCodigoSubgrupo = ""
            txtDescricaoSubGrupo = ""
            If cmdNovoSubGrupo.Caption = "Cancelar" Then
               cmdNovoSubGrupo.Caption = "Novo"
               cmdEditarSubGrupo.Caption = "Editar"
                
            End If
        End If
    Else
        frameSubGrupo.Enabled = False
    End If
End If

Exit Sub
sksksdk:
MsgBox Err.Description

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
                     cmdUpdate.SetFocus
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
