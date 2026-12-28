VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmConsultaGeralTempoReal 
   BorderStyle     =   0  'None
   Caption         =   "Consulta Geral de Caixa Aberto - Tempo Real"
   ClientHeight    =   6405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9810
   LinkTopic       =   "Form2"
   ScaleHeight     =   6405
   ScaleWidth      =   9810
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSegundos 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2415
      TabIndex        =   6
      Text            =   "5"
      Top             =   5835
      Width           =   810
   End
   Begin VB.CommandButton cmdAtualizar 
      Caption         =   "Atualizar Manual"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   6735
      TabIndex        =   4
      Top             =   5730
      Width           =   1560
   End
   Begin VB.CheckBox chkTempoReal 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Consultar Tempo Real"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   3
      Top             =   5850
      Value           =   1  'Checked
      Width           =   2475
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   5085
      Top             =   5775
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   8295
      TabIndex        =   2
      Top             =   5730
      Width           =   1305
   End
   Begin MSDataGridLib.DataGrid dbgConsultarCaixas 
      Height          =   4770
      Left            =   60
      TabIndex        =   0
      Top             =   780
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   8414
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         MarqueeStyle    =   2
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Segundos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3300
      TabIndex        =   7
      Top             =   5895
      Width           =   990
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00D7EBF0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CONSULTA DE CAIXA - TEMPO REAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   45
      TabIndex        =   5
      Top             =   45
      Width           =   9720
   End
   Begin VB.Label Label1 
      BackColor       =   &H00D7EBF0&
      BorderStyle     =   1  'Fixed Single
      Height          =   735
      Left            =   60
      TabIndex        =   1
      Top             =   5610
      Width           =   9690
   End
End
Attribute VB_Name = "frmConsultaGeralTempoReal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private rstDadosCaixas As New ADODB.Recordset
Private dDao As New DAO_DinnamuS.conexao

Private Sub chkTempoReal_Click()
If chkTempoReal.Value = 1 Then
    Timer1.Enabled = True
Else
     Timer1.Enabled = False
End If
End Sub

Private Sub cmdAtualizar_Click()
AtualizarGrid
End Sub

Private Sub cmdFechar_Click()
Timer1.Enabled = False
Unload Me
End Sub

 

Private Sub Form_Load()
dDao.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Timer1.Enabled = False
dDao.FechaConexaoUniversal , True
End Sub


Function AtualizarGrid() As Boolean
On Error GoTo sdjskk
Dim rstTmp As New ADODB.Recordset
Dim nLinha As Integer
Dim nCol As Integer
Dim cmd As New ADODB.Command
Set cmd.ActiveConnection = dDao.GetObjetoConexao
cmd.CommandType = adCmdStoredProc
cmd.CommandText = "CaixaTempoReal"
cmd.Parameters.Append cmd.CreateParameter("nometabela", adVarChar, adParamOutput, 100)
cmd.Execute

If Not dbgConsultarCaixas.DataSource Is Nothing Then
    Set rstTmp = dbgConsultarCaixas.DataSource
    nLinha = rstTmp.AbsolutePosition
    nCol = dbgConsultarCaixas.Col
End If

Set rstDadosCaixas = dDao.Gerar_ResultSet_Editaval("select * from " & cmd("nometabela"), adOpenStatic, adLockOptimistic)

Totalizar cmd("nometabela"), rstDadosCaixas

Set rstDadosCaixas = dDao.Gerar_ResultSet_Editaval("select * from " & cmd("nometabela"), adOpenStatic, adLockOptimistic)

If nLinha > 0 Then
    rstDadosCaixas.AbsolutePosition = nLinha
End If

Set dbgConsultarCaixas.DataSource = rstDadosCaixas

FormatarGrid

If nCol >= 0 Then
    dbgConsultarCaixas.Col = nCol
End If


dDao.ExecutaSQL "drop table " & cmd("nometabela")

AtualizarGrid = True

Exit Function
sdjskk:
MsgBox Err.Description
Resume Next

End Function

Private Sub Timer1_Timer()
AtualizarGrid
End Sub


Function FormatarGrid() As Boolean
On Error GoTo sdjskk

For i = 0 To dbgConsultarCaixas.Columns.Count - 1
    If rstDadosCaixas.Fields(dbgConsultarCaixas.Columns(i).DataField).Type = adCurrency Then
        dbgConsultarCaixas.Columns(i).Alignment = dbgRight
        dbgConsultarCaixas.Columns(i).NumberFormat = "##,###0.00 "
        dbgConsultarCaixas.Columns(i).Width = 1200
    End If
Next

FormatarGrid = True

Exit Function
sdjskk:
MsgBox Err.Description
End Function

Private Sub txtSegundos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dbgConsultarCaixas.SetFocus
End If
End Sub

Private Sub txtSegundos_LostFocus()
On Error GoTo sdjskk
If Not IsNumeric(txtSegundos) Then
    txtSegundos = "5"
End If

Timer1.Interval = CInt(txtSegundos) * 1000

Exit Sub
sdjskk:
MsgBox Err.Description

End Sub
Function Totalizar(cNomeTabela As String, rstTmp As ADODB.Recordset) As Boolean
On Error GoTo sdjskk

With rstTmp
    If .AbsolutePosition > 0 Then
        
        While Not .EOF
              For i = 0 To rstDadosCaixas.Fields.Count - 1
                  If rstDadosCaixas.Fields(i).Type = adCurrency Then
                     If dDao.GerarResultSet("select 1 from " & cNomeTabela & " where CAIXA='TOTAL'").RecordCount = 0 Then
                        dDao.ExecutaSQL "insert into " & cNomeTabela & "(CAIXA) VALUES ('TOTAL')"
                     End If
                     If Not IsNull(rstDadosCaixas.Fields(i).Value) Then
                        dDao.ExecutaSQL "update " & cNomeTabela & " set [" & rstDadosCaixas.Fields(i).Name & "]= isnull([" & rstDadosCaixas.Fields(i).Name & "],0) + " & Replace(CStr(rstDadosCaixas.Fields(i).Value), ",", ".") & " where caixa='TOTAL'"
                     End If
                  End If
              Next
              .MoveNext
        Wend
    End If
End With


Totalizar = True

Exit Function
sdjskk:
MsgBox Err.Description
 Resume Next
End Function
