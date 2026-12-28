VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaGenerica 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Consulta"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6540
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   6540
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   765
      TabIndex        =   2
      Top             =   2475
      Width           =   1635
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4110
      TabIndex        =   1
      Top             =   2475
      Width           =   1635
   End
   Begin MSDataGridLib.DataGrid dbgGenerica 
      Height          =   2100
      Left            =   45
      TabIndex        =   0
      Top             =   345
      Width           =   6435
      _ExtentX        =   11351
      _ExtentY        =   3704
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   60
      TabIndex        =   3
      Top             =   75
      Width           =   6405
   End
End
Attribute VB_Name = "ConsultaGenerica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cStrigCnx As String
Public cTituloJanela As String
Public cSQLFonte As String
Public recRegistroSelecionado As New ADODB.Recordset
Public rstTabelaVisao As New ADODB.Recordset

 
 

Private Sub FlatScrollBar1_Change()

End Sub

Private Sub Form_Activate()

On Error GoTo dkfjdkfjd
Dim cStringAvaliarTamanhaMaximoColunas As String
Dim rstTMP As New ADODB.Recordset
Dim conn As New ADODB.Connection
Dim nTamanhoTotalGrid As Integer



conn.CursorLocation = adUseClient

lblTitulo = cTituloJanela
conn.Open cStrigCnx

Set rstTabelaVisao = conn.Execute(cSQLFonte)

Set dbgGenerica.DataSource = rstTabelaVisao

vrClausulaFrom = Split(UCase(cSQLFonte), "FROM")

If rstTabelaVisao.RecordCount = 0 Then
   MsgBox "Nenhum registro foi localizado !!!", vbInformation, "Busca"
End If
    
For i = 0 To rstTabelaVisao.Fields.Count - 1
    cStringAvaliarTamanhaMaximoColunas = cStringAvaliarTamanhaMaximoColunas & "max(len(" & rstTabelaVisao.Fields(i).Name & ")) " & rstTabelaVisao.Fields(i).Name & IIf(i + 1 <= rstTabelaVisao.Fields.Count - 1, ",", "")
Next

Set rstTMP = conn.Execute("select " & cStringAvaliarTamanhaMaximoColunas & " from " & vrClausulaFrom(1))
 
For i = 0 To rstTMP.Fields.Count - 1
    dbgGenerica.Columns(i).Width = 100 * IIf(Len(rstTMP(i).Name) > rstTMP(i), Len(rstTMP(i).Name), rstTMP(i))
    nTamanhoTotalGrid = nTamanhoTotalGrid + dbgGenerica.Columns(i).Width
Next
If nTamanhoTotalGrid < dbgGenerica.Width Then
   dbgGenerica.Columns(i - 1).Width = dbgGenerica.Columns(i - 1).Width + (dbgGenerica.Width - nTamanhoTotalGrid) - 200
End If

Exit Sub
dkfjdkfjd:
MsgBox Err.Description
 
End Sub

 
