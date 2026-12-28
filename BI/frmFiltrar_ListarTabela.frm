VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmFiltrarListarTabela 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Listagem"
   ClientHeight    =   4740
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   8085
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4740
   ScaleWidth      =   8085
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "LOCALIZAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   30
      TabIndex        =   4
      Top             =   15
      Width           =   7980
      Begin VB.TextBox txtLocalizar 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   90
         TabIndex        =   5
         Top             =   270
         Width           =   7815
      End
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   5010
      Picture         =   "frmFiltrar_ListarTabela.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3690
      Width           =   1755
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   1710
      Picture         =   "frmFiltrar_ListarTabela.frx":055C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3690
      Width           =   1755
   End
   Begin MSDataGridLib.DataGrid dbgTabela 
      Height          =   2505
      Left            =   30
      TabIndex        =   0
      Top             =   990
      Width           =   7980
      _ExtentX        =   14076
      _ExtentY        =   4419
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   24
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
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
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1170
      Left            =   30
      TabIndex        =   1
      Top             =   3510
      Width           =   7995
   End
End
Attribute VB_Name = "frmFiltrarListarTabela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Selecionado As String
Public nIDTemplate As Integer
Public bForm As Boolean
Public cNomeCampo As String
Public cNomeCampoQuery As String
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdOK_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgTabela.DataSource
If rstTmp.RecordCount > 0 Then
   Selecionado = rstTmp.Fields(0).Value
   Unload Me
End If



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not bForm Then
    If Not IniciarUI() Then Unload Me
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo sdjksk

Selecionado = ""

frmFiltrarListarTabela.Caption = "LISTANDO [ " & cNomeCampo & " ]"

BI_MontarResultset_ListarTabela cNomeCampoQuery, nIDTemplate
If dbgTabela.Columns.Count > 0 Then
    dbgTabela.Columns(0).Width = dbgTabela.Width - 50
End If

txtLocalizar.SetFocus

IniciarUI = True
Exit Function
sdjksk:
MsgBox Err.Description
End Function
Function BI_RetornaNomeTabelaCampo(cQueryPrincipal As String, cCampoQuery As String) As String
On Error GoTo sdjksk
Dim cRet As String

    Dim nPosTabela As String
    Dim cAliasTabela As String
    'Dim cCampo As String
    Dim vrDadosCampo As Variant
    Dim cTabelaProcurada As String
    vrDadosCampo = Split(cCampoQuery, ".")
    cAliasTabela = vrDadosCampo(0)
    cCampo = vrDadosCampo(1)
    cQueryPrincipal = TirarEspacosDesnecessario(Replace(Replace(cQueryPrincipal, vbCr, ""), vbLf, ""))
    'Procurar na LEFT OUTER JOIN
    
    cTabelaProcurada = LocalizarTexto_RegEx_S(cQueryPrincipal, "LEFT OUTER JOIN \w+ " & cAliasTabela & " ")
    If Len(Trim(cTabelaProcurada)) > 0 Then
        cTabelaProcurada = Trim(Replace(UCase(cTabelaProcurada), "LEFT OUTER JOIN", ""))
        cTabelaProcurada = Trim(Mid(cTabelaProcurada, 1, InStr(cTabelaProcurada, " ")))
    End If
    
    If Len(Trim(cTabelaProcurada)) = 0 Then
         'Procurar na INNER JOIN
         cTabelaProcurada = LocalizarTexto_RegEx_S(cQueryPrincipal, "INNER JOIN \w+ " & cAliasTabela & " ")
         cTabelaProcurada = Trim(Replace(UCase(cTabelaProcurada), "INNER JOIN", ""))
         cTabelaProcurada = Trim(Mid(cTabelaProcurada, 1, InStr(cTabelaProcurada, " ")))
    End If
    
    If Len(Trim(cTabelaProcurada)) = 0 Then
        'procurar no from
         cTabelaProcurada = LocalizarTexto_RegEx_S(cQueryPrincipal, "FROM \w+ " & cAliasTabela & " ")
         cTabelaProcurada = Trim(Replace(UCase(cTabelaProcurada), "FROM", ""))
         cTabelaProcurada = Trim(Mid(cTabelaProcurada, 1, InStr(cTabelaProcurada, " ")))
    End If
    
    
    cRet = cTabelaProcurada

    BI_RetornaNomeTabelaCampo = cRet

Exit Function
sdjksk:
MsgBox Err.Description
    
End Function
Function BI_MontarResultset_ListarTabela(cNomeCampoSelecionada As String, nIDTemplate As Integer) As Boolean
On Error GoTo sdjksk

Dim rstTmp As New ADODB.Recordset
Dim cQueryPrincipal As String
Set rstTmp = BI_ListarTemplate(nIDTemplate)
Dim cNomeTabela As String
Dim cQueryTabela As String
Dim cAliasTb As String
If rstTmp.RecordCount > 0 Then
    cQueryPrincipal = rstTmp.Fields("QueryPrincipal").Value
    cNomeTabela = BI_RetornaNomeTabelaCampo(cQueryPrincipal, cNomeCampoSelecionada)
    cAliasTb = Mid(cNomeCampoSelecionada, 1, InStr(cNomeCampoSelecionada, ".") - 1)
    cQueryTabela = "select distinct " & cNomeCampoSelecionada & " FROM " & cNomeTabela & " " & cAliasTb & " ORDER BY " & cNomeCampoSelecionada
    Set dbgTabela.DataSource = BI_getDAO.GerarResultSet(cQueryTabela)
End If



BI_MontarResultset_ListarTabela = True

Exit Function
sdjksk:
MsgBox Err.Description
End Function

Private Sub txtLocalizar_Change()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgTabela.DataSource

If rstTmp.RecordCount > 0 Then
   rstTmp.MoveFirst
   If txtLocalizar Like "*'*" Then
       MsgBox "INFORMAÇÃO DIGITADA INVÁLIDA", vbExclamation
   Else
        If Len(Trim(txtLocalizar)) > 0 Then
             rstTmp.Find rstTmp.Fields(0).Name & " LIKE '" & txtLocalizar & "*'"
             If rstTmp.EOF Then
                MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbInformation
             End If
        End If
   End If
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub txtLocalizar_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown Then
    Dim rst As New ADODB.Recordset
    
    
    Set rst = dbgTabela.DataSource
    
    If rst.AbsolutePosition > 0 Then
        dbgTabela.SetFocus
    End If
End If
End Sub

