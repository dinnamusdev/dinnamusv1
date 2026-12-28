VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCST 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Codigo de Situação Tributária"
   ClientHeight    =   3630
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6465
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   6465
   StartUpPosition =   2  'CenterScreen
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
      Height          =   465
      Left            =   4980
      TabIndex        =   5
      Top             =   3090
      Width           =   1380
   End
   Begin VB.CommandButton cmdOkTodos 
      Caption         =   "OK &Todos Itens"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   2550
      TabIndex        =   4
      Top             =   3090
      Width           =   1380
   End
   Begin VB.CommandButton cmdEscolher 
      Caption         =   "cmdOK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   90
      TabIndex        =   3
      Top             =   3090
      Width           =   1380
   End
   Begin MSDataListLib.DataCombo dcRegimeTributario 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Top             =   75
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin MSDataGridLib.DataGrid dbgSituacaoTributaria 
      Height          =   2520
      Left            =   30
      TabIndex        =   1
      Top             =   510
      Width           =   6360
      _ExtentX        =   11218
      _ExtentY        =   4445
      _Version        =   393216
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
         DataField       =   "Nome"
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
         BeginProperty Column00 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4875,024
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Regime Tributário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   90
      TabIndex        =   0
      Top             =   135
      Width           =   1800
   End
End
Attribute VB_Name = "frmCST"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dDao As New DAO_DinnamuS.conexao

Private Sub EscolherCST(cTipo As String)
On Error GoTo sdkjsk
 
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgSituacaoTributaria.DataSource
If rstTmp.AbsolutePosition > 0 Then
   PedidoRegistrar.dbgrid1.Columns(PedidoRegistrar.dbgrid1.Col).Value = rstTmp.Fields("codigo").Value
   If cTipo = "TODOS" Then
      PedidoRegistrar.CSTPadrao = rstTmp.Fields("codigo").Value
   End If
   Unload Me
End If

Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub cmdEscolher_Click()
EscolherCST ""
End Sub

Private Sub cmdFechar_Click()
Unload Me

End Sub


Function Iniciar_UI() As Boolean
On Error GoTo sdkjsk

Set dcRegimeTributario.RowSource = dDao.GerarResultSet("select * from NFE_PROD_RegimeTributacao")
dcRegimeTributario.BoundColumn = "Codigo"
dcRegimeTributario.ListField = "Nome"

Iniciar_UI = True

Exit Function
sdkjsk:
MsgBox Err.Description

 
End Function

Private Sub cmdOkTodos_Click()
EscolherCST "TODOS"
End Sub

Private Sub dcRegimeTributario_Click(Area As Integer)
On Error GoTo sdkjsk

If IsNumeric(dcRegimeTributario.BoundText) Then
    Set dbgSituacaoTributaria.DataSource = dDao.GerarResultSet("select * from NFE_PROD_SituacaoTributaria where CodigoRegimeTributario=" & dcRegimeTributario.BoundText)
End If


Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
If Not Iniciar_UI() Then Unload Me
dcRegimeTributario.SetFocus
SendKeys "{down}"


End Sub

